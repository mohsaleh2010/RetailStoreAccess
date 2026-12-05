using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Printing;

namespace RetailStore.Data.Services;

/// <summary>A product on the print list of the labels (tmpLabelQueue): Code = LabelCode (the barcode when it can be encoded,
/// else the product code), Price = the selling price.</summary>
public sealed record LabelItem(int ProductID, string ProductCode, string ProductName, string Code, decimal Price);

/// <summary>What the label sheet needs: LabelSettings, the store line (ShortName, else the store name) and the sign of the
/// currency after a price (modCountry.CurrencySymbol).</summary>
public sealed record LabelSheetSettings(LabelSettings Settings, string StoreLine, string Symbol);

/// <summary>The barcode labels (modLabels, frmBarcodeLabels) on the web (plan 8, batch 8C-2, docs/93): the print list lives in
/// the page (Access keeps it in the local table tmpLabelQueue of the PC), the labels are drawn by the browser from LabelSettings
/// (LabelLayout = ApplyLabelLayout + DrawBarcode) and printed by it.</summary>
public sealed class LabelService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string LabelsForm = "frmBarcodeLabels";

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, LabelsForm);

    private static LabelItem Item(Products p, bool english) =>
        new(p.ProductID, p.ProductCode, SalesService.Name(p.ProductName, p.ProductNameEn, english), Barcode.LabelCode(p.Barcode, p.ProductCode),
            p.SellingPrice);

    /// <summary>AddLabelProduct: the product of a line («المنتج غير موجود.» when it is not there).</summary>
    public async Task<(LabelItem? Item, string Message)> ItemAsync(int productId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == productId);
        return p is null ? (null, "المنتج غير موجود.") : (Item(p, english), "");
    }

    /// <summary>LabelBarcodeKeyDown: the product of a barcode or a product code.</summary>
    public async Task<(LabelItem? Item, string Message)> FindAsync(string? code, bool english)
    {
        string c = (code ?? "").Trim();
        if (c.Length == 0)
        {
            return (null, "");
        }
        await using var db = await factory.CreateDbContextAsync();
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.Barcode == c || x.ProductCode == c);
        return p is null ? (null, "لا يوجد منتج بالباركود أو الكود: " + c) : (Item(p, english), "");
    }

    /// <summary>The products a label can be printed for (cboProduct of frmBarcodeLabels).</summary>
    public async Task<List<LabelItem>> ProductsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.Products.AsNoTracking().Where(p => p.IsActive).OrderBy(p => p.ProductName).Take(2000).ToListAsync();
        return rows.Select(p => Item(p, english)).ToList();
    }

    /// <summary>AddPurchaseLabels: one label per purchased unit of every product of a purchase invoice (UnitsToCopies).</summary>
    public async Task<List<(LabelItem Item, int Copies)>> PurchaseAsync(int purchaseInvoiceId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var units = await db.PurchaseInvoiceDetails.AsNoTracking().Where(d => d.PurchaseInvoiceID == purchaseInvoiceId)
            .GroupBy(d => d.ProductID).Select(g => new { ProductID = g.Key, Units = g.Sum(d => d.Quantity) }).ToListAsync();
        var ids = units.Select(u => u.ProductID).ToList();
        var products = await db.Products.AsNoTracking().Where(p => ids.Contains(p.ProductID)).ToDictionaryAsync(p => p.ProductID);
        return units.Where(u => products.ContainsKey(u.ProductID))
                    .Select(u => (Item(products[u.ProductID], english), Barcode.UnitsToCopies(u.Units))).ToList();
    }

    /// <summary>The settings of the sheet: LabelSettings (the seeded row when missing), LineSource("STORE") and CurrencySymbol.</summary>
    public async Task<LabelSheetSettings> SettingsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.LabelSettings.AsNoTracking().FirstOrDefaultAsync(x => x.LabelSettingID == 1) ?? new LabelSettings();
        var settings = await SettingsReader.ReadAsync(db);
        string store = string.IsNullOrWhiteSpace(s.ShortName) ? settings.StoreName ?? "" : s.ShortName;
        string code = string.IsNullOrWhiteSpace(settings.CurrencyCode) ? "SAR" : settings.CurrencyCode;
        string symbol = english ? code
                      : await db.Currencies.AsNoTracking().Where(c => c.CurrencyCode == code).Select(c => c.Symbol).FirstOrDefaultAsync() ?? "";
        if (symbol.Length == 0)
        {
            symbol = code == "EGP" ? "جنيه" : "ريال";               // CurrencyWord
        }
        return new LabelSheetSettings(s, store, symbol);
    }

    /// <summary>PrintLabelQueue: «أضف صنفًا واحدًا على الأقل إلى قائمة الطباعة.» for an empty list, else the audit line
    /// PRINT_LABELS before the browser prints.</summary>
    public async Task<string> PrintAsync(ActingUser user, int totalCopies)
    {
        string open = await OpenProblemAsync(user.EmployeeID);
        if (open.Length > 0)
        {
            return open;
        }
        if (totalCopies <= 0)
        {
            return "أضف صنفًا واحدًا على الأقل إلى قائمة الطباعة.";
        }
        await using var db = await factory.CreateDbContextAsync();
        Audit.LogAction(db, user, "PRINT_LABELS", "Products", "", "Labels=" + totalCopies);
        await db.SaveChangesAsync();
        return "";
    }
}
