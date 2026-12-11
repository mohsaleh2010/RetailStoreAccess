using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;

namespace RetailStore.Data.Services;

/// <summary>A product that can be a model (cboModel of frmProductVariants): not a variant itself; its variants and their stock.</summary>
public sealed record VariantModelRow(int ProductID, string ProductCode, string ProductName, bool HasVariants, bool IsActive,
                                     decimal SellingPrice, decimal CurrentQuantity, int Variants, decimal VariantStock);

/// <summary>A variant of VariantStockQuery.</summary>
public sealed record VariantRow(int ProductID, string ProductCode, string? Barcode, string ProductName, string? VariantSize,
                                string? VariantColor, decimal CurrentQuantity, decimal SellingPrice, bool IsActive);

/// <summary>Sizes and colours (modVariants, docs/120) on the web: the same checks, their order and their Arabic messages, the same
/// rows. A model gets one product per size x colour (or per size, or per colour), each a product of its own with the settings of
/// the model, named «model - size - colour» with the code of the model + -01, -02 ...; a pair the model has is skipped; the model
/// becomes HasVariants and inactive, so the sale, the POS and the devices are untouched. A product without variants stays as it is.</summary>
public sealed class VariantService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string VariantsForm = "frmProductVariants";

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, VariantsForm);

    private async Task<string> ScreenProblemAsync(int employeeId, ScreenAction action)
    {
        string msg = await permissions.OpenProblemAsync(employeeId, VariantsForm);
        if (msg.Length > 0)
        {
            return msg;
        }
        if ((await permissions.ActionProblemAsync(employeeId, VariantsForm, action)).Length > 0)
        {
            return action == ScreenAction.Edit
                ? "لا تملك صلاحية التعديل في شاشة المقاسات والألوان."
                : "لا تملك صلاحية الإضافة في شاشة المقاسات والألوان.";
        }
        return "";
    }

    // ------------------------------------------------------------------ the rules

    /// <summary>VariantValues: split on a comma, an Arabic comma or a line; trimmed; a repeat (without case) dropped.</summary>
    public static List<string> Values(string? text)
    {
        var parts = (text ?? "").Replace('\r', '\n').Replace('،', ',').Replace('\n', ',').Split(',');
        var outList = new List<string>();
        foreach (string part in parts)
        {
            string v = part.Replace('\t', ' ').Trim();
            if (v.Length > 0 && !outList.Contains(v, StringComparer.OrdinalIgnoreCase))
            {
                outList.Add(v);
            }
        }
        return outList;
    }

    /// <summary>Every size x colour, sizes first; one list alone gives its values with the other part empty.</summary>
    public static List<(string Size, string Color)> Pairs(IReadOnlyList<string> sizes, IReadOnlyList<string> colors)
    {
        if (sizes.Count > 0 && colors.Count > 0)
        {
            return sizes.SelectMany(s => colors.Select(c => (s, c))).ToList();
        }
        return sizes.Count > 0 ? sizes.Select(s => (s, "")).ToList() : colors.Select(c => ("", c)).ToList();
    }

    public static string Name(string modelName, string? size, string? color)
    {
        string name = modelName;
        if (!string.IsNullOrEmpty(size))
        {
            name += " - " + size;
        }
        if (!string.IsNullOrEmpty(color))
        {
            name += " - " + color;
        }
        return name.Length <= 150 ? name : name[..150];
    }

    public static string Code(string modelCode, int n)
    {
        string suffix = "-" + n.ToString("00", CultureInfo.InvariantCulture);
        int keep = Math.Min(modelCode.Length, 30 - suffix.Length);
        return modelCode[..keep] + suffix;
    }

    private static async Task<List<(string Size, string Color)>> NewPairsAsync(RetailDbContext db, int modelId, string? sizes,
                                                                              string? colors)
    {
        var have = (await db.Products.AsNoTracking().Where(p => p.ParentProductID == modelId)
                .Select(p => new { p.VariantSize, p.VariantColor }).ToListAsync())
            .Select(p => ((p.VariantSize ?? "").ToLowerInvariant(), (p.VariantColor ?? "").ToLowerInvariant())).ToHashSet();
        return Pairs(Values(sizes), Values(colors))
            .Where(p => !have.Contains((p.Size.ToLowerInvariant(), p.Color.ToLowerInvariant()))).ToList();
    }

    // ------------------------------------------------------------------ what the screen reads

    /// <summary>The products that can be a model (never a variant): the active ones and the models, the models first.</summary>
    public async Task<List<VariantModelRow>> ModelsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var variants = (await db.Products.AsNoTracking().Where(p => p.ParentProductID != null)
                .Select(p => new { p.ParentProductID, p.CurrentQuantity }).ToListAsync())
            .GroupBy(p => p.ParentProductID!.Value).ToDictionary(g => g.Key, g => (g.Count(), g.Sum(x => x.CurrentQuantity)));
        return (await db.Products.AsNoTracking().Where(p => p.ParentProductID == null && (p.IsActive || p.HasVariants)).ToListAsync())
            .Select(p =>
            {
                var v = variants.GetValueOrDefault(p.ProductID);
                return new VariantModelRow(p.ProductID, p.ProductCode, SalesService.Name(p.ProductName, p.ProductNameEn, english),
                                           p.HasVariants, p.IsActive, p.SellingPrice, p.CurrentQuantity, v.Item1, v.Item2);
            })
            .OrderByDescending(p => p.HasVariants).ThenBy(p => p.ProductName).ToList();
    }

    /// <summary>VariantsLoad: the product of the OpenArgs, or its model when it is a variant.</summary>
    public async Task<int> ModelOfAsync(int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var parent = await db.Products.AsNoTracking().Where(p => p.ProductID == productId).Select(p => p.ParentProductID)
            .FirstOrDefaultAsync();
        return parent ?? productId;
    }

    /// <summary>VariantStockQuery of a model: its variants by size then colour.</summary>
    public async Task<List<VariantRow>> VariantsAsync(int modelId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Products.AsNoTracking().Where(p => p.ParentProductID == modelId).ToListAsync())
            .Select(p => new VariantRow(p.ProductID, p.ProductCode, p.Barcode, SalesService.Name(p.ProductName, p.ProductNameEn, english),
                                        p.VariantSize, p.VariantColor, p.CurrentQuantity, p.SellingPrice, p.IsActive))
            .OrderBy(p => p.VariantSize ?? "", StringComparer.OrdinalIgnoreCase)
            .ThenBy(p => p.VariantColor ?? "", StringComparer.OrdinalIgnoreCase).ToList();
    }

    // ------------------------------------------------------------------ making the variants

    /// <summary>modVariants.GenerateVariantsProblem, in its order.</summary>
    public async Task<string> GenerateVariantsProblemAsync(ActingUser user, int modelId, string? sizesText, string? colorsText)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var model = await db.Products.AsNoTracking().FirstOrDefaultAsync(p => p.ProductID == modelId);
        if (model is null)
        {
            return "اختر الصنف.";
        }
        if (model.ParentProductID is not null)
        {
            return "هذا الصنف مقاس أو لون لموديل آخر: اختر الموديل نفسه.";
        }
        var sizes = Values(sizesText);
        var colors = Values(colorsText);
        if (sizes.Count == 0 && colors.Count == 0)
        {
            return "اكتب المقاسات أو الألوان: مفصولة بفاصلة أو سطر لكل منها.";
        }
        foreach (string s in sizes)
        {
            if (s.Length > 20)
            {
                return "المقاس أطول من 20 حرفًا: " + s;
            }
        }
        foreach (string c in colors)
        {
            if (c.Length > 30)
            {
                return "اللون أطول من 30 حرفًا: " + c;
            }
        }
        if (!model.HasVariants && model.CurrentQuantity != 0)
        {
            return "للصنف رصيد في المخزون: تُعمل المقاسات والألوان لصنف بلا رصيد، فالموديل لا يُباع.";
        }
        if ((await NewPairsAsync(db, modelId, sizesText, colorsText)).Count == 0)
        {
            return "كل هذه المقاسات والألوان موجودة للموديل.";
        }
        return "";
    }

    /// <summary>modVariants.GenerateVariants: the new variants and the model inactive in one transaction; Id = how many.</summary>
    public async Task<StockResult> GenerateAsync(ActingUser user, int modelId, string? sizesText, string? colorsText)
    {
        string msg = await GenerateVariantsProblemAsync(user, modelId, sizesText, colorsText);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var pairs = await NewPairsAsync(db, modelId, sizesText, colorsText);
        await using var tx = await db.Database.BeginTransactionAsync();
        var model = await db.Products.FirstAsync(p => p.ProductID == modelId);
        var taken = (await db.Products.AsNoTracking().Where(p => p.ProductCode.StartsWith(model.ProductCode.Length > 27
                ? model.ProductCode.Substring(0, 27) : model.ProductCode)).Select(p => p.ProductCode).ToListAsync())
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        int n = 0;
        foreach (var (size, color) in pairs)
        {
            string code;
            do
            {
                n++;
                code = Code(model.ProductCode, n);
            }
            while (taken.Contains(code));
            taken.Add(code);
            db.Products.Add(new Products
            {
                ProductCode = code,
                ProductName = Name(model.ProductName, size, color),
                ProductNameEn = string.IsNullOrEmpty(model.ProductNameEn) ? null : Name(model.ProductNameEn, size, color),
                CategoryID = model.CategoryID, UnitID = model.UnitID, PurchasePrice = model.PurchasePrice, AverageCost = 0,
                SellingPrice = model.SellingPrice, VATCategory = model.VATCategory, CurrentQuantity = 0, MinimumQuantity = 0,
                SupplierID = model.SupplierID, IsActive = true, TrackStock = model.TrackStock, HasSerial = model.HasSerial,
                WarrantyMonths = model.WarrantyMonths ?? 0, ParentProductID = modelId,
                VariantSize = size.Length > 0 ? size : null, VariantColor = color.Length > 0 ? color : null,
                CreatedAt = DateTime.Now,
            });
        }
        model.HasVariants = true;
        model.IsActive = false;
        model.UpdatedAt = DateTime.Now;
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "PRODUCT_VARIANTS", "Products", modelId.ToString(CultureInfo.InvariantCulture),
                        pairs.Count.ToString(CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", pairs.Count);
    }

    // ------------------------------------------------------------------ one price for every variant

    /// <summary>modVariants.VariantPriceProblem, in its order.</summary>
    public async Task<string> PriceProblemAsync(ActingUser user, int modelId, decimal price)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.Products.AnyAsync(p => p.ProductID == modelId))
        {
            return "اختر الصنف.";
        }
        if (!await db.Products.AnyAsync(p => p.ParentProductID == modelId))
        {
            return "الصنف ليس له مقاسات وألوان.";
        }
        if (price <= 0)
        {
            return "اكتب سعر البيع.";
        }
        return "";
    }

    /// <summary>modVariants.ApplyVariantPrice: the selling price of the model and of every variant.</summary>
    public async Task<StockResult> ApplyPriceAsync(ActingUser user, int modelId, decimal price)
    {
        string msg = await PriceProblemAsync(user, modelId, price);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.Products.Where(p => p.ProductID == modelId || p.ParentProductID == modelId).ToListAsync();
        foreach (var p in rows)
        {
            p.SellingPrice = price;
            p.UpdatedAt = DateTime.Now;
        }
        Audit.LogAction(db, user, "VARIANT_PRICE", "Products", modelId.ToString(CultureInfo.InvariantCulture),
                        price.ToString("0.00", CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", rows.Count);
    }
}
