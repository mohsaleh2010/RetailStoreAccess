using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;

namespace RetailStore.Data.Services;

/// <summary>A product of the screen (cboProduct of frmSerials): its two settings and how many serials it has.</summary>
public sealed record SerialProductRow(int ProductID, string ProductCode, string ProductName, bool HasSerial, int WarrantyMonths,
                                      int InStock, int Sold);

/// <summary>A serial of SerialListQuery. Warranty: "" in stock, NONE sold without a warranty, IN inside it, ENDED after it.</summary>
public sealed record SerialRow(int SerialID, int ProductID, string ProductName, string SerialNo, string Status, DateTime ReceivedDate,
                               string? PurchaseNumber, string? SaleNumber, int? SalesInvoiceID, string? CustomerName, DateTime? SoldDate,
                               DateTime? WarrantyUntil, string Warranty, string? Notes);

/// <summary>A repair request of SerialRepairQuery.</summary>
public sealed record SerialRepairRow(int RepairID, string RepairNumber, DateTime ReceivedDate, int SerialID, string SerialNo,
                                     string ProductName, string? CustomerName, string Problem, bool InWarranty, string Status,
                                     string? Result, decimal Cost, DateTime? DoneDate, DateTime? DeliveredDate);

/// <summary>Serial numbers, warranty and repairs (modSerials, docs/119) on the web: the same checks, their order and their Arabic
/// messages, the same rows. The serials of a product are received (one per line, all or nothing), linked to a sales invoice that has
/// the product (never more than its pieces = Quantity x UnitFactor): SOLD to its customer, the warranty = the invoice date +
/// WarrantyMonths (DateAdd "m"); a serial that comes back goes in stock again; repairs OPEN -> DONE -> DELIVERED. The sale posting
/// is untouched and there is no journal.</summary>
public sealed class SerialService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string SerialsForm = "frmSerials";

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, SerialsForm);

    /// <summary>The screen first, then CanScreenAction of the button with the message of the module.</summary>
    private async Task<string> ScreenProblemAsync(int employeeId, ScreenAction action)
    {
        string msg = await permissions.OpenProblemAsync(employeeId, SerialsForm);
        if (msg.Length > 0)
        {
            return msg;
        }
        if ((await permissions.ActionProblemAsync(employeeId, SerialsForm, action)).Length > 0)
        {
            return action switch
            {
                ScreenAction.Delete => "لا تملك صلاحية الحذف في شاشة الأرقام التسلسلية.",
                ScreenAction.Edit => "لا تملك صلاحية التعديل في شاشة الأرقام التسلسلية.",
                _ => "لا تملك صلاحية الإضافة في شاشة الأرقام التسلسلية.",
            };
        }
        return "";
    }

    // ------------------------------------------------------------------ the rules

    /// <summary>SerialList: one serial per line, spaces around it dropped, empty lines skipped.</summary>
    public static List<string> SerialList(string? text) =>
        (text ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n')
            .Select(s => s.Replace('\t', ' ').Trim()).Where(s => s.Length > 0).ToList();

    /// <summary>SerialDuplicate: the first serial typed twice (letters compared without case), else "".</summary>
    public static string Duplicate(IReadOnlyList<string> serials)
    {
        for (int i = 0; i < serials.Count; i++)
        {
            for (int j = i + 1; j < serials.Count; j++)
            {
                if (string.Equals(serials[i], serials[j], StringComparison.OrdinalIgnoreCase))
                {
                    return serials[i];
                }
            }
        }
        return "";
    }

    /// <summary>WarrantyEnd: the sale date + the months (DateAdd "m": the last day of a shorter month), null without a warranty.</summary>
    public static DateTime? WarrantyEnd(DateTime saleDate, int months) => months <= 0 ? null : saleDate.Date.AddMonths(months);

    public static bool InWarrantyOn(DateTime? until, DateTime onDate) => until is { } u && onDate.Date <= u.Date;

    /// <summary>The state of the warranty of a serial (WarrantyState of SerialListQuery).</summary>
    public static string WarrantyState(string status, DateTime? until, DateTime today) =>
        status != "SOLD" ? "" : until is null ? "NONE" : until.Value.Date >= today.Date ? "IN" : "ENDED";

    private static string Num(double v) => v.ToString("0.###", CultureInfo.InvariantCulture);

    /// <summary>SerialPiecesLeft: the pieces of the product on the invoice that have no serial yet.</summary>
    private static async Task<double> PiecesLeftAsync(RetailDbContext db, int invoiceId, int productId)
    {
        var lines = await db.SalesInvoiceDetails.AsNoTracking().Where(d => d.SalesInvoiceID == invoiceId && d.ProductID == productId)
            .ToListAsync();
        double pieces = (double)lines.Sum(d => d.Quantity * d.UnitFactor);
        int linked = await db.ProductSerials.CountAsync(s => s.SalesInvoiceID == invoiceId && s.ProductID == productId);
        return Math.Max(pieces - linked, 0);
    }

    public async Task<double> PiecesLeftAsync(int invoiceId, int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await PiecesLeftAsync(db, invoiceId, productId);
    }

    /// <summary>The serials of a product, by the serial without case (Access compares texts without case).</summary>
    private static async Task<Dictionary<string, ProductSerials>> SerialsOfAsync(RetailDbContext db, int productId) =>
        (await db.ProductSerials.Where(s => s.ProductID == productId).ToListAsync())
            .GroupBy(s => s.SerialNo, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);

    // ------------------------------------------------------------------ what the screen reads

    /// <summary>The stock products of the screen, the tracked ones last (as cboProduct).</summary>
    public async Task<List<SerialProductRow>> ProductsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var counts = await db.ProductSerials.AsNoTracking().GroupBy(s => new { s.ProductID, s.Status })
            .Select(g => new { g.Key.ProductID, g.Key.Status, N = g.Count() }).ToListAsync();
        return (await db.Products.AsNoTracking().Where(p => p.IsActive && p.TrackStock).ToListAsync())
            .Select(p => new SerialProductRow(p.ProductID, p.ProductCode, SalesService.Name(p.ProductName, p.ProductNameEn, english),
                p.HasSerial, p.WarrantyMonths ?? 0,
                counts.Where(c => c.ProductID == p.ProductID && c.Status == "IN_STOCK").Sum(c => c.N),
                counts.Where(c => c.ProductID == p.ProductID && c.Status == "SOLD").Sum(c => c.N)))
            .OrderBy(p => p.HasSerial).ThenBy(p => p.ProductName).ToList();
    }

    private static async Task<List<SerialRow>> RowsAsync(RetailDbContext db, IQueryable<ProductSerials> q, bool english)
    {
        var serials = await q.AsNoTracking().ToListAsync();
        var productIds = serials.Select(s => s.ProductID).Distinct().ToList();
        var saleIds = serials.Where(s => s.SalesInvoiceID != null).Select(s => s.SalesInvoiceID!.Value).Distinct().ToList();
        var buyIds = serials.Where(s => s.PurchaseInvoiceID != null).Select(s => s.PurchaseInvoiceID!.Value).Distinct().ToList();
        var custIds = serials.Where(s => s.CustomerID != null).Select(s => s.CustomerID!.Value).Distinct().ToList();
        var products = await db.Products.AsNoTracking().Where(p => productIds.Contains(p.ProductID))
            .ToDictionaryAsync(p => p.ProductID, p => SalesService.Name(p.ProductName, p.ProductNameEn, english));
        var sales = await db.SalesInvoices.AsNoTracking().Where(h => saleIds.Contains(h.SalesInvoiceID))
            .ToDictionaryAsync(h => h.SalesInvoiceID, h => h.InvoiceNumber);
        var buys = await db.PurchaseInvoices.AsNoTracking().Where(h => buyIds.Contains(h.PurchaseInvoiceID))
            .ToDictionaryAsync(h => h.PurchaseInvoiceID, h => h.InvoiceNumber);
        var customers = (await db.Customers.AsNoTracking().Where(c => custIds.Contains(c.CustomerID)).ToListAsync())
            .ToDictionary(c => c.CustomerID, c => SalesService.Name(c.CustomerName, c.CustomerNameEn, english));
        return serials.Select(s => new SerialRow(s.SerialID, s.ProductID, products.GetValueOrDefault(s.ProductID) ?? "", s.SerialNo,
                s.Status, s.ReceivedDate, s.PurchaseInvoiceID is { } b ? buys.GetValueOrDefault(b) : null,
                s.SalesInvoiceID is { } h ? sales.GetValueOrDefault(h) : null, s.SalesInvoiceID,
                s.CustomerID is { } c ? customers.GetValueOrDefault(c) : null, s.SoldDate, s.WarrantyUntil,
                WarrantyState(s.Status, s.WarrantyUntil, DateTime.Today), s.Notes))
            .OrderBy(r => r.Status).ThenBy(r => r.SerialNo, StringComparer.OrdinalIgnoreCase).ToList();
    }

    /// <summary>SerialsProductPicked: the serials of a product, in stock first.</summary>
    public async Task<List<SerialRow>> SerialsAsync(int productId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await RowsAsync(db, db.ProductSerials.Where(s => s.ProductID == productId), english);
    }

    /// <summary>SerialsFind: the serial typed, in any product (the newest when two products share it).</summary>
    public async Task<SerialRow?> FindAsync(string? serialNo, bool english)
    {
        string t = (serialNo ?? "").Trim();
        if (t.Length == 0)
        {
            return null;
        }
        await using var db = await factory.CreateDbContextAsync();
        var rows = await RowsAsync(db, db.ProductSerials.Where(s => s.SerialNo == t), english);
        if (rows.Count == 0)
        {
            string lower = t.ToLowerInvariant();
            rows = (await RowsAsync(db, db.ProductSerials.Where(s => s.SerialNo.ToLower() == lower), english));
        }
        return rows.OrderByDescending(r => r.SerialID).FirstOrDefault();
    }

    /// <summary>The sales invoices that have the product (cboInvoice), newest first.</summary>
    public async Task<List<(int Id, string Number)>> InvoicesAsync(int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var ids = db.SalesInvoiceDetails.Where(d => d.ProductID == productId).Select(d => d.SalesInvoiceID);
        return (await db.SalesInvoices.AsNoTracking().Where(h => ids.Contains(h.SalesInvoiceID))
                .OrderByDescending(h => h.SalesInvoiceID).Take(200).Select(h => new { h.SalesInvoiceID, h.InvoiceNumber }).ToListAsync())
            .Select(h => (h.SalesInvoiceID, h.InvoiceNumber)).ToList();
    }

    /// <summary>The purchase invoices that have the product (cboPurchase), newest first.</summary>
    public async Task<List<(int Id, string Number)>> PurchasesAsync(int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var ids = db.PurchaseInvoiceDetails.Where(d => d.ProductID == productId).Select(d => d.PurchaseInvoiceID);
        return (await db.PurchaseInvoices.AsNoTracking().Where(h => ids.Contains(h.PurchaseInvoiceID))
                .OrderByDescending(h => h.PurchaseInvoiceID).Take(200).Select(h => new { h.PurchaseInvoiceID, h.InvoiceNumber }).ToListAsync())
            .Select(h => (h.PurchaseInvoiceID, h.InvoiceNumber)).ToList();
    }

    /// <summary>SerialRepairQuery: the repairs of a serial, else of a product, else all; newest first.</summary>
    public async Task<List<SerialRepairRow>> RepairsAsync(int? productId, int? serialId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = db.SerialRepairs.AsNoTracking().AsQueryable();
        if (serialId is { } sid)
        {
            q = q.Where(r => r.SerialID == sid);
        }
        else if (productId is { } pid)
        {
            var ids = db.ProductSerials.Where(s => s.ProductID == pid).Select(s => s.SerialID);
            q = q.Where(r => ids.Contains(r.SerialID));
        }
        var repairs = await q.ToListAsync();
        var serialIds = repairs.Select(r => r.SerialID).Distinct().ToList();
        var serials = (await RowsAsync(db, db.ProductSerials.Where(s => serialIds.Contains(s.SerialID)), english))
            .ToDictionary(s => s.SerialID);
        return repairs.Select(r =>
        {
            var s = serials[r.SerialID];
            return new SerialRepairRow(r.RepairID, r.RepairNumber, r.ReceivedDate, r.SerialID, s.SerialNo, s.ProductName, s.CustomerName,
                                       r.Problem, r.InWarranty, r.Status, r.Result, r.Cost, r.DoneDate, r.DeliveredDate);
        }).OrderByDescending(r => r.ReceivedDate).ThenByDescending(r => r.RepairID).ToList();
    }

    // ------------------------------------------------------------------ the settings of a product

    /// <summary>modSerials.SerialSettingsProblem.</summary>
    public async Task<string> SettingsProblemAsync(ActingUser user, int productId, int warrantyMonths)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        if (productId <= 0)
        {
            return "اختر الصنف.";
        }
        if (warrantyMonths < 0)
        {
            return "مدة الضمان لا تكون سالبة";
        }
        return "";
    }

    /// <summary>modSerials.SaveSerialSettings: HasSerial and WarrantyMonths of the product, an EDIT audit line.</summary>
    public async Task<StockResult> SaveSettingsAsync(ActingUser user, int productId, bool hasSerial, int warrantyMonths)
    {
        string msg = await SettingsProblemAsync(user, productId, warrantyMonths);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var p = await db.Products.FirstOrDefaultAsync(x => x.ProductID == productId);
        if (p is null)
        {
            return StockResult.Refused("اختر الصنف.");
        }
        var before = Audit.Snapshot("Products", p);
        p.HasSerial = hasSerial;
        p.WarrantyMonths = (short)warrantyMonths;
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "EDIT", "Products", productId, before, p);
        return new StockResult(SaveStatus.Saved, "", productId);
    }

    // ------------------------------------------------------------------ receiving

    /// <summary>modSerials.ReceiveSerialsProblem, in its order.</summary>
    public async Task<string> ReceiveSerialsProblemAsync(ActingUser user, int productId, string? serialsText, int? purchaseInvoiceId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return msg;
        }
        if (productId <= 0)
        {
            return "اختر الصنف.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.Products.AnyAsync(p => p.ProductID == productId && p.HasSerial))
        {
            return "الصنف لا يُتتبع بالرقم التسلسلي: علّم «يُتتبع بالرقم التسلسلي» في شاشة الأرقام التسلسلية.";
        }
        var serials = SerialList(serialsText);
        if (serials.Count == 0)
        {
            return "اكتب الأرقام التسلسلية: رقم في كل سطر.";
        }
        foreach (string s in serials)
        {
            if (s.Length > 50)
            {
                return "الرقم التسلسلي أطول من 50 حرفًا: " + s;
            }
        }
        string dup = Duplicate(serials);
        if (dup.Length > 0)
        {
            return "الرقم مكرر في القائمة: " + dup;
        }
        var existing = await SerialsOfAsync(db, productId);
        foreach (string s in serials)
        {
            if (existing.ContainsKey(s))
            {
                return "الرقم مسجل من قبل لهذا الصنف: " + s;
            }
        }
        if (purchaseInvoiceId is > 0 &&
            !await db.PurchaseInvoiceDetails.AnyAsync(d => d.PurchaseInvoiceID == purchaseInvoiceId && d.ProductID == productId))
        {
            return "الصنف ليس في فاتورة الشراء المختارة.";
        }
        return "";
    }

    /// <summary>modSerials.ReceiveSerials: every serial in stock in one transaction; Id = how many.</summary>
    public async Task<StockResult> ReceiveAsync(ActingUser user, int productId, string? serialsText, int? purchaseInvoiceId)
    {
        string msg = await ReceiveSerialsProblemAsync(user, productId, serialsText, purchaseInvoiceId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        var serials = SerialList(serialsText);
        await using var db = await factory.CreateDbContextAsync();
        await using var tx = await db.Database.BeginTransactionAsync();
        foreach (string s in serials)
        {
            db.ProductSerials.Add(new ProductSerials
            {
                ProductID = productId, SerialNo = s, Status = "IN_STOCK", PurchaseInvoiceID = purchaseInvoiceId is > 0 ? purchaseInvoiceId : null,
                ReceivedDate = DateTime.Now, EmployeeID = user.EmployeeID,
            });
        }
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "SERIAL_RECEIVE", "ProductSerials", productId.ToString(CultureInfo.InvariantCulture),
                        serials.Count.ToString(CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", serials.Count);
    }

    // ------------------------------------------------------------------ linking to a sales invoice

    /// <summary>modSerials.SellSerialsProblem, in its order.</summary>
    public async Task<string> SellSerialsProblemAsync(ActingUser user, int invoiceId, int productId, string? serialsText)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        if (productId <= 0)
        {
            return "اختر الصنف.";
        }
        if (invoiceId <= 0)
        {
            return "اختر فاتورة البيع.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.SalesInvoiceDetails.AnyAsync(d => d.SalesInvoiceID == invoiceId && d.ProductID == productId))
        {
            return "الصنف ليس في فاتورة البيع المختارة.";
        }
        var serials = SerialList(serialsText);
        if (serials.Count == 0)
        {
            return "اكتب الأرقام التسلسلية: رقم في كل سطر.";
        }
        string dup = Duplicate(serials);
        if (dup.Length > 0)
        {
            return "الرقم مكرر في القائمة: " + dup;
        }
        var existing = await SerialsOfAsync(db, productId);
        foreach (string s in serials)
        {
            if (!existing.TryGetValue(s, out var row))
            {
                return "الرقم غير مسجل لهذا الصنف: " + s;
            }
            if (row.Status != "IN_STOCK")
            {
                return "الرقم مباع من قبل: " + s;
            }
        }
        double left = await PiecesLeftAsync(db, invoiceId, productId);
        if (serials.Count > left)
        {
            return "عدد الأرقام أكبر من قطع الصنف الباقية بلا أرقام في الفاتورة (" + Num(left) + ").";
        }
        return "";
    }

    /// <summary>modSerials.SellSerials: SOLD to the customer of the invoice on its date with the warranty of the product; Id = how many.</summary>
    public async Task<StockResult> SellAsync(ActingUser user, int invoiceId, int productId, string? serialsText)
    {
        string msg = await SellSerialsProblemAsync(user, invoiceId, productId, serialsText);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        var serials = SerialList(serialsText);
        await using var db = await factory.CreateDbContextAsync();
        var h = await db.SalesInvoices.AsNoTracking().FirstAsync(x => x.SalesInvoiceID == invoiceId);
        int months = await db.Products.Where(p => p.ProductID == productId).Select(p => p.WarrantyMonths).FirstAsync() ?? 0;
        DateTime saleDate = h.InvoiceDate.Date;
        DateTime? until = WarrantyEnd(saleDate, months);
        await using var tx = await db.Database.BeginTransactionAsync();
        var existing = await SerialsOfAsync(db, productId);
        foreach (string s in serials)
        {
            var row = existing[s];
            if (row.Status != "IN_STOCK")
            {
                return StockResult.Refused("تعذّر ربط الأرقام بالفاتورة: " + "الرقم مباع من قبل: " + s);
            }
            row.Status = "SOLD";
            row.SalesInvoiceID = invoiceId;
            row.SoldDate = saleDate;
            row.CustomerID = h.CustomerID;
            row.WarrantyUntil = until;
        }
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "SERIAL_SELL", "ProductSerials", invoiceId.ToString(CultureInfo.InvariantCulture),
                        productId.ToString(CultureInfo.InvariantCulture) + " x " + serials.Count.ToString(CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", serials.Count);
    }

    // ------------------------------------------------------------------ back in stock, delete

    private static Task<bool> OpenRepairOfAsync(RetailDbContext db, int serialId) =>
        db.SerialRepairs.AnyAsync(r => r.SerialID == serialId && r.Status != "DELIVERED");

    /// <summary>modSerials.ReturnSerialProblem.</summary>
    public async Task<string> ReturnProblemAsync(ActingUser user, int serialId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.ProductSerials.AsNoTracking().FirstOrDefaultAsync(x => x.SerialID == serialId);
        if (s is null)
        {
            return "اختر رقمًا تسلسليًا من القائمة.";
        }
        if (s.Status != "SOLD")
        {
            return "الرقم في المخزون من قبل.";
        }
        if (await OpenRepairOfAsync(db, serialId))
        {
            return "للرقم طلب صيانة لم يُسلَّم بعد.";
        }
        return "";
    }

    /// <summary>modSerials.ReturnSerial: in stock again, the invoice it left in the note (+ the reason).</summary>
    public async Task<StockResult> ReturnAsync(ActingUser user, int serialId, string? notes)
    {
        string msg = await ReturnProblemAsync(user, serialId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.ProductSerials.FirstAsync(x => x.SerialID == serialId);
        string number = s.SalesInvoiceID is { } h
            ? await db.SalesInvoices.Where(x => x.SalesInvoiceID == h).Select(x => x.InvoiceNumber).FirstOrDefaultAsync() ?? "" : "";
        string note = "أُرجع من الفاتورة " + number;
        string reason = (notes ?? "").Trim();
        if (reason.Length > 0)
        {
            note += ": " + reason;
        }
        var before = Audit.Snapshot("ProductSerials", s);
        s.Status = "IN_STOCK";
        s.SalesInvoiceID = null;
        s.SoldDate = null;
        s.CustomerID = null;
        s.WarrantyUntil = null;
        s.Notes = note[..Math.Min(255, note.Length)];
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "SERIAL_RETURN", "ProductSerials", serialId, before, s);
        return new StockResult(SaveStatus.Saved, "", serialId);
    }

    /// <summary>modSerials.DeleteSerialProblem.</summary>
    public async Task<string> DeleteProblemAsync(ActingUser user, int serialId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.ProductSerials.AsNoTracking().FirstOrDefaultAsync(x => x.SerialID == serialId);
        if (s is null)
        {
            return "اختر رقمًا تسلسليًا من القائمة.";
        }
        if (s.Status != "IN_STOCK")
        {
            return "لا يُحذف رقم مباع: أرجعه للمخزون أولًا.";
        }
        if (await db.SerialRepairs.AnyAsync(r => r.SerialID == serialId))
        {
            return "للرقم طلبات صيانة، فلا يُحذف.";
        }
        return "";
    }

    public async Task<StockResult> DeleteAsync(ActingUser user, int serialId)
    {
        string msg = await DeleteProblemAsync(user, serialId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.ProductSerials.FirstAsync(x => x.SerialID == serialId);
        var before = Audit.Snapshot("ProductSerials", s);
        db.ProductSerials.Remove(s);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "SERIAL_DELETE", "ProductSerials", serialId, before);
        return new StockResult(SaveStatus.Saved, "", serialId);
    }

    // ------------------------------------------------------------------ repairs

    /// <summary>modSerials.OpenRepairProblem.</summary>
    public async Task<string> OpenRepairProblemAsync(ActingUser user, int serialId, string? problem)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.ProductSerials.AnyAsync(x => x.SerialID == serialId))
        {
            return "اختر رقمًا تسلسليًا من القائمة.";
        }
        if ((problem ?? "").Trim().Length == 0)
        {
            return "اكتب العطل.";
        }
        if (await OpenRepairOfAsync(db, serialId))
        {
            return "للرقم طلب صيانة لم يُسلَّم بعد.";
        }
        return "";
    }

    /// <summary>modSerials.OpenRepair: RPR-, in the warranty when the serial was sold and its warranty has not ended today.</summary>
    public async Task<StockResult> OpenRepairAsync(ActingUser user, int serialId, string? problem)
    {
        string msg = await OpenRepairProblemAsync(user, serialId, problem);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.ProductSerials.AsNoTracking().FirstAsync(x => x.SerialID == serialId);
        bool inside = s.Status == "SOLD" && InWarrantyOn(s.WarrantyUntil, DateTime.Today);
        string text = problem!.Trim();
        await using var tx = await db.Database.BeginTransactionAsync();
        var r = new SerialRepairs
        {
            RepairNumber = await NumberSequences.NextNumberAsync(db, "SERIAL_REPAIR"), SerialID = serialId, ReceivedDate = DateTime.Now,
            Problem = text[..Math.Min(255, text.Length)], InWarranty = inside, Status = "OPEN", Cost = 0, EmployeeID = user.EmployeeID,
        };
        db.SerialRepairs.Add(r);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "SERIAL_REPAIR", "SerialRepairs", r.RepairNumber, inside ? "IN" : "OUT");
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", r.RepairID, r.RepairNumber);
    }

    private static async Task<string> RepairStatusAsync(RetailDbContext db, int repairId) =>
        await db.SerialRepairs.Where(r => r.RepairID == repairId).Select(r => r.Status).FirstOrDefaultAsync() ?? "";

    /// <summary>modSerials.FinishRepairProblem, in its order.</summary>
    public async Task<string> FinishRepairProblemAsync(ActingUser user, int repairId, string? result, decimal cost)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        string status = await RepairStatusAsync(db, repairId);
        if (status.Length == 0)
        {
            return "اختر طلب صيانة من القائمة.";
        }
        if (status != "OPEN")
        {
            return "الطلب ليس مفتوحًا.";
        }
        if ((result ?? "").Trim().Length == 0)
        {
            return "اكتب نتيجة الإصلاح.";
        }
        if (cost < 0)
        {
            return "التكلفة لا تكون سالبة.";
        }
        return "";
    }

    public async Task<StockResult> FinishRepairAsync(ActingUser user, int repairId, string? result, decimal cost)
    {
        string msg = await FinishRepairProblemAsync(user, repairId, result, cost);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var r = await db.SerialRepairs.FirstAsync(x => x.RepairID == repairId);
        var before = Audit.Snapshot("SerialRepairs", r);
        string text = result!.Trim();
        r.Status = "DONE";
        r.Result = text[..Math.Min(255, text.Length)];
        r.Cost = cost;
        r.DoneDate = DateTime.Now;
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "SERIAL_REPAIR_DONE", "SerialRepairs", repairId, before, r);
        return new StockResult(SaveStatus.Saved, "", repairId);
    }

    /// <summary>modSerials.DeliverRepairProblem.</summary>
    public async Task<string> DeliverRepairProblemAsync(ActingUser user, int repairId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        string status = await RepairStatusAsync(db, repairId);
        if (status.Length == 0)
        {
            return "اختر طلب صيانة من القائمة.";
        }
        if (status != "DONE")
        {
            return "سلِّم الطلب بعد إنهاء الإصلاح.";
        }
        return "";
    }

    public async Task<StockResult> DeliverRepairAsync(ActingUser user, int repairId)
    {
        string msg = await DeliverRepairProblemAsync(user, repairId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var r = await db.SerialRepairs.FirstAsync(x => x.RepairID == repairId);
        var before = Audit.Snapshot("SerialRepairs", r);
        r.Status = "DELIVERED";
        r.DeliveredDate = DateTime.Now;
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "SERIAL_REPAIR_DELIVER", "SerialRepairs", repairId, before, r);
        return new StockResult(SaveStatus.Saved, "", repairId);
    }

    /// <summary>modSerials.DeleteRepairProblem.</summary>
    public async Task<string> DeleteRepairProblemAsync(ActingUser user, int repairId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        string status = await RepairStatusAsync(db, repairId);
        if (status.Length == 0)
        {
            return "اختر طلب صيانة من القائمة.";
        }
        if (status != "OPEN")
        {
            return "لا يُحذف إلا طلب مفتوح.";
        }
        return "";
    }

    public async Task<StockResult> DeleteRepairAsync(ActingUser user, int repairId)
    {
        string msg = await DeleteRepairProblemAsync(user, repairId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var r = await db.SerialRepairs.FirstAsync(x => x.RepairID == repairId);
        var before = Audit.Snapshot("SerialRepairs", r);
        db.SerialRepairs.Remove(r);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "SERIAL_REPAIR_DELETE", "SerialRepairs", repairId, before);
        return new StockResult(SaveStatus.Saved, "", repairId);
    }
}
