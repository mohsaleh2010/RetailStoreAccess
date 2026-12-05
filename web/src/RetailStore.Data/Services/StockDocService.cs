using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Domain.Common;

namespace RetailStore.Data.Services;

public sealed record StockDocLineInput(int ProductID, decimal Quantity, decimal UnitCost);

/// <summary>A new draft voucher (modStockDocs.CreateStockDocument) with its lines.</summary>
public sealed record StockDocRequest(string DocType, int WarehouseID, int StockPartyID, string? Notes, IReadOnlyList<StockDocLineInput> Lines);

public sealed record StockDocLineView(int StockDocumentLineID, int ProductID, string ProductCode, string ProductName, string UnitName,
                                      decimal Quantity, decimal UnitCost, decimal Value, decimal Available);

public sealed record StockDocView(int StockDocumentID, string DocNumber, string DocType, DateTime DocDate, int WarehouseID, string WarehouseName,
                                  int StockPartyID, string PartyName, string Status, string EmployeeName, string? Notes, decimal DocValue,
                                  List<StockDocLineView> Lines);

public sealed record StockDocRow(int StockDocumentID, string DocNumber, string DocType, DateTime DocDate, string PartyName, string WarehouseName,
                                 string Status, int LineCount, decimal DocValue, string EmployeeName);

public sealed record StockCountLineView(int StockCountDetailID, int ProductID, string ProductCode, string? Barcode, string ProductName,
                                        decimal SystemQuantity, decimal? ActualQuantity, decimal Difference, decimal UnitCost,
                                        decimal DifferenceValue);

/// <summary>RefreshCountSummary of frmStockCount: the lines counted, the shortage (a negative value), the surplus.</summary>
public sealed record StockCountSummary(int Lines, int Counted, decimal Shortage, decimal Surplus)
{
    public decimal Net => Shortage + Surplus;
}

public sealed record StockCountView(int StockCountID, string CountNumber, DateTime CountDate, string? CategoryName, int WarehouseID,
                                    string WarehouseName, string Status, DateTime? PostedAt, string EmployeeName, string? PostedBy,
                                    string? Notes, StockCountSummary Summary, List<StockCountLineView> Lines);

public sealed record StockCountRow(int StockCountID, string CountNumber, DateTime CountDate, string WarehouseName, string? CategoryName,
                                   string Status, int Lines, int Counted, decimal NetValue);

/// <summary>A count line changed by hand or by a scan.</summary>
public sealed record StockCountEdit(int StockCountDetailID, decimal? ActualQuantity);

/// <summary>The stock issue and receipt vouchers (modStockDocs, docs/59) and the stock count (modPurchases CreateStockCount /
/// PostStockCount / CancelStockCount with frmStockCount of modPurchaseScreens) on the web (plan 8, batch 8C-1, docs/92): the same
/// checks, their order and their Arabic messages, the same rows; the journal of a voucher is left to SyncJournal.</summary>
public sealed class StockDocService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string DocForm = "frmStockDocument";
    public const string CountForm = "frmStockCount";
    public const int TtPartyIssue = 11;
    public const int TtPartyReceipt = 12;
    public const int TtAdjustment = 7;

    private SalesService Sales => new(factory, permissions);

    private static string Name(string arabic, string? english, bool inEnglish) => SalesService.Name(arabic, english, inEnglish);

    private async Task<string> SyncJournalAsync(ActingUser user) => journal is null ? "" : (await journal.SyncAsync(user)).Message;

    // ------------------------------------------------------------------ stock issue and receipt vouchers

    private const string NoDocPermission = "ليست لديك صلاحية سندات الصرف والاستلام المخزني.";

    private async Task<string> DocPermissionAsync(int employeeId)
    {
        string open = await permissions.OpenProblemAsync(employeeId, DocForm);
        if (open.Length > 0)
        {
            return open;
        }
        return await permissions.HasPermissionAsync(employeeId, "STOCK_DOCS") ? "" : NoDocPermission;
    }

    private static Task<bool> PartyIsActiveAsync(RetailDbContext db, int id) => db.StockParties.AnyAsync(p => p.IsActive && p.StockPartyID == id);

    /// <summary>modStockDocs.StockDocLineProblem.</summary>
    private static async Task<string> LineProblemAsync(RetailDbContext db, int productId, decimal qty, decimal unitCost)
    {
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == productId);
        if (p is null)
        {
            return "اختر الصنف.";
        }
        if (!p.TrackStock)
        {
            return "هذا الصنف لا يتابع المخزون، فلا يُصرف ولا يُستلم.";
        }
        if (qty <= 0)
        {
            return "الكمية أكبر من صفر.";
        }
        return unitCost < 0 ? "تكلفة الوحدة لا تكون سالبة." : "";
    }

    /// <summary>modStockDocs.ReceiptDefaultCost: the average cost, else the purchase price.</summary>
    public static decimal ReceiptDefaultCost(Products p) => p.AverageCost > 0 ? p.AverageCost : p.PurchasePrice;

    /// <summary>The cost a line is saved with (StockDocLineBeforeUpdate): an issue = the average cost; a receipt = the cost
    /// typed, 0 = ReceiptDefaultCost.</summary>
    private static async Task<decimal> LineCostAsync(RetailDbContext db, string docType, int productId, decimal typed)
    {
        var p = await db.Products.AsNoTracking().FirstAsync(x => x.ProductID == productId);
        if (docType == "ISSUE")
        {
            return p.AverageCost;
        }
        return typed == 0 ? ReceiptDefaultCost(p) : typed;
    }

    /// <summary>modStockDocs.CreateStockDocument, then its lines (frmStockDocumentLines checks each line with
    /// StockDocLineProblem and sets its cost).</summary>
    public async Task<StockResult> CreateDocumentAsync(ActingUser user, StockDocRequest req)
    {
        string msg = await DocPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        if (req.DocType != "ISSUE" && req.DocType != "RECEIPT")
        {
            msg = "اختر نوع السند: صرف أو استلام.";
        }
        else if (!await db.Warehouses.AnyAsync(w => w.IsActive && w.WarehouseID == req.WarehouseID))
        {
            msg = "اختر المخزن.";
        }
        else if (!await PartyIsActiveAsync(db, req.StockPartyID))
        {
            msg = "اختر الجهة.";
        }
        foreach (var l in req.Lines)
        {
            if (msg.Length == 0)
            {
                msg = await LineProblemAsync(db, l.ProductID, l.Quantity, l.UnitCost);
            }
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var d = new StockDocuments
        {
            DocNumber = await NumberSequences.NextNumberAsync(db, req.DocType == "ISSUE" ? "STOCK_ISSUE" : "STOCK_RECEIPT"),
            DocType = req.DocType, DocDate = DateTime.Now, WarehouseID = req.WarehouseID, StockPartyID = req.StockPartyID,
            Status = "DRAFT", EmployeeID = user.EmployeeID, Notes = SalesService.Clip(req.Notes, 255),
        };
        db.StockDocuments.Add(d);
        await db.SaveChangesAsync();
        foreach (var l in req.Lines)
        {
            db.StockDocumentLines.Add(new StockDocumentLines
            {
                StockDocumentID = d.StockDocumentID, ProductID = l.ProductID, Quantity = l.Quantity,
                UnitCost = await LineCostAsync(db, d.DocType, l.ProductID, l.UnitCost),
            });
        }
        Audit.LogAction(db, user, "STOCK_DOC_NEW", "StockDocuments", d.StockDocumentID.ToString());
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", d.StockDocumentID, d.DocNumber);
    }

    /// <summary>The lines of a draft are replaced (the lines grid of frmStockDocument: «تُعدَّل أسطر المسودة فقط», each line
    /// checked and costed).</summary>
    public async Task<StockResult> SaveDocumentLinesAsync(ActingUser user, int documentId, IReadOnlyList<StockDocLineInput> lines)
    {
        string msg = await DocPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.StockDocuments.FirstOrDefaultAsync(x => x.StockDocumentID == documentId);
        if (d is null || d.Status != "DRAFT")
        {
            return StockResult.Refused("تُعدَّل أسطر المسودة فقط.");
        }
        foreach (var l in lines)
        {
            msg = await LineProblemAsync(db, l.ProductID, l.Quantity, l.UnitCost);
            if (msg.Length > 0)
            {
                return StockResult.Refused(msg);
            }
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        db.StockDocumentLines.RemoveRange(await db.StockDocumentLines.Where(x => x.StockDocumentID == documentId).ToListAsync());
        foreach (var l in lines)
        {
            db.StockDocumentLines.Add(new StockDocumentLines
            {
                StockDocumentID = documentId, ProductID = l.ProductID, Quantity = l.Quantity,
                UnitCost = await LineCostAsync(db, d.DocType, l.ProductID, l.UnitCost),
            });
        }
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", documentId, d.DocNumber);
    }

    /// <summary>modStockDocs.PostStockDocument: an issue leaves the warehouse at the average cost; a receipt enters it at its
    /// typed cost (the average is recomputed). confirmStock = the user answered yes to the question on the stock.</summary>
    public async Task<StockResult> PostDocumentAsync(ActingUser user, int documentId, bool confirmStock = false)
    {
        string msg = await DocPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.StockDocuments.FirstOrDefaultAsync(x => x.StockDocumentID == documentId);
        if (d is null || d.Status != "DRAFT")
        {
            return StockResult.Refused("السند غير موجود أو تم ترحيله.");
        }
        var settings = await SettingsReader.ReadAsync(db);
        msg = await PurchaseService.WarehouseProblemAsync(db, d.WarehouseID);
        if (msg.Length == 0 && !await PartyIsActiveAsync(db, d.StockPartyID))
        {
            msg = "الجهة غير موجودة أو غير نشطة.";
        }
        if (msg.Length == 0)
        {
            msg = StockService.ClosedPeriodProblem(DateTime.Today, settings.ClosedThrough);
        }
        var lines = await db.StockDocumentLines.Where(x => x.StockDocumentID == documentId).OrderBy(x => x.StockDocumentLineID).ToListAsync();
        if (msg.Length == 0)
        {
            foreach (var l in lines)
            {
                if (msg.Length == 0)
                {
                    msg = await LineProblemAsync(db, l.ProductID, l.Quantity, l.UnitCost);
                }
            }
            if (msg.Length == 0 && lines.Count == 0)
            {
                msg = "أضف الأصناف وكمياتها أولًا.";
            }
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        string shortList = "", stockMessage = "";
        bool stockSaved = true;
        const string operation = "الصرف المخزني";
        if (d.DocType == "ISSUE")
        {
            var ids = lines.Select(l => l.ProductID).Distinct().ToList();
            var products = await db.Products.AsNoTracking().Where(p => ids.Contains(p.ProductID)).ToDictionaryAsync(p => p.ProductID);
            var stock = await Sales.CheckStockAsync(db, settings, user.EmployeeID, lines.Select(l => (products[l.ProductID], l.Quantity)).ToList(),
                                                    d.WarehouseID, operation);
            if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
            {
                return new StockResult(stock.Status, stock.Message);
            }
            shortList = stock.ShortList;
            stockMessage = stock.Message;
            stockSaved = stock.Status == SaveStatus.Saved;
        }
        string partyName = await db.StockParties.Where(p => p.StockPartyID == d.StockPartyID).Select(p => p.PartyName).FirstOrDefaultAsync() ?? "";

        await using var tx = await db.Database.BeginTransactionAsync();
        if (shortList.Length > 0)
        {
            Audit.LogAction(db, user, "NEGATIVE_STOCK", "Products", "",
                            stockSaved ? stockMessage : operation + " - approved by user:" + shortList);
        }
        foreach (var l in lines)
        {
            if (d.DocType == "ISSUE")
            {
                decimal cost = await db.Products.Where(p => p.ProductID == l.ProductID).Select(p => p.AverageCost).FirstOrDefaultAsync();
                l.UnitCost = cost;
                await db.SaveChangesAsync();
                await SalesService.ApplyStockMovementAsync(db, user, l.ProductID, -l.Quantity, TtPartyIssue, cost, "STOCK_DOC", documentId,
                                                           d.DocNumber, d.WarehouseID, notes: partyName);
            }
            else
            {
                await SalesService.ApplyStockMovementAsync(db, user, l.ProductID, l.Quantity, TtPartyReceipt, l.UnitCost, "STOCK_DOC", documentId,
                                                           d.DocNumber, d.WarehouseID, recalcAverage: true, notes: partyName);
            }
        }
        d.DocDate = DateTime.Now;
        d.Status = "POSTED";
        Audit.LogAction(db, user, "STOCK_DOC_POST", "StockDocuments", d.DocNumber,
                        d.DocType + " Warehouse=" + d.WarehouseID + " Party=" + d.StockPartyID);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), documentId, d.DocNumber);
    }

    /// <summary>modStockDocs.UnpostStockDocument: its moves are deleted (a receipt takes back the average cost it brought,
    /// WeightedAverage of the opposite quantity) and the voucher is a draft again.</summary>
    public async Task<StockResult> UnpostDocumentAsync(ActingUser user, int documentId, bool confirmStock = false)
    {
        string msg = await DocPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.StockDocuments.FirstOrDefaultAsync(x => x.StockDocumentID == documentId);
        if (d is null || d.Status != "POSTED")
        {
            return StockResult.Refused("السند ليس مُرحَّلًا.");
        }
        var settings = await SettingsReader.ReadAsync(db);
        msg = StockService.ClosedPeriodProblem(d.DocDate, settings.ClosedThrough);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        string shortList = "", stockMessage = "";
        bool stockSaved = true;
        const string operation = "إلغاء ترحيل سند الاستلام";
        if (d.DocType == "RECEIPT")                         // the received goods leave the warehouse again
        {
            var lines = await db.StockDocumentLines.AsNoTracking().Where(x => x.StockDocumentID == documentId).ToListAsync();
            if (lines.Count > 0)
            {
                var ids = lines.Select(l => l.ProductID).Distinct().ToList();
                var products = await db.Products.AsNoTracking().Where(p => ids.Contains(p.ProductID)).ToDictionaryAsync(p => p.ProductID);
                var stock = await Sales.CheckStockAsync(db, settings, user.EmployeeID,
                                                        lines.Select(l => (products[l.ProductID], l.Quantity)).ToList(), d.WarehouseID, operation);
                if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
                {
                    return new StockResult(stock.Status, stock.Message);
                }
                shortList = stock.ShortList;
                stockMessage = stock.Message;
                stockSaved = stock.Status == SaveStatus.Saved;
            }
        }
        var before = Audit.Snapshot("StockDocuments", d);
        await using var tx = await db.Database.BeginTransactionAsync();
        if (shortList.Length > 0)
        {
            Audit.LogAction(db, user, "NEGATIVE_STOCK", "Products", "",
                            stockSaved ? stockMessage : operation + " - approved by user:" + shortList);
        }
        var moves = await db.InventoryTransactions.Where(x => x.ReferenceType == "STOCK_DOC" && x.ReferenceID == documentId).ToListAsync();
        foreach (var m in moves)
        {
            var p = await db.Products.FirstAsync(x => x.ProductID == m.ProductID);
            if (d.DocType == "RECEIPT")
            {
                p.AverageCost = Domain.Sales.InvoiceCalculator.WeightedAverage(p.CurrentQuantity, p.AverageCost, -m.Quantity, m.UnitCost);
            }
            p.CurrentQuantity -= m.Quantity;
            p.UpdatedAt = DateTime.Now;
        }
        db.InventoryTransactions.RemoveRange(moves);
        d.Status = "DRAFT";
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        var after = Audit.Snapshot("StockDocuments", d);
        var changes = before.Zip(after).Where(x => !Audit.SameValue(x.First.Value, x.Second.Value))
                            .Select(x => new AuditChange(x.First.Field, x.First.Caption, Audit.ValueText(x.First.Value), Audit.ValueText(x.Second.Value)))
                            .ToList();
        await Audit.WriteAsync(db, user, "STOCK_DOC_UNPOST", "StockDocuments", documentId.ToString(),
                               Audit.Label(after.Select(s => (s.Field, s.Value))), changes);
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), documentId, d.DocNumber);
    }

    /// <summary>modStockDocs.DeleteStockDocument: a draft only; its lines go with it.</summary>
    public async Task<StockResult> DeleteDocumentAsync(ActingUser user, int documentId)
    {
        string msg = await DocPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.StockDocuments.FirstOrDefaultAsync(x => x.StockDocumentID == documentId);
        if (d is null || d.Status != "DRAFT")
        {
            return StockResult.Refused("تُحذف المسودة فقط. ألغِ ترحيل السند أولًا.");
        }
        var snapshot = Audit.Snapshot("StockDocuments", d);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.StockDocumentLines.RemoveRange(await db.StockDocumentLines.Where(x => x.StockDocumentID == documentId).ToListAsync());
        db.StockDocuments.Remove(d);
        await db.SaveChangesAsync();
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList();
        await Audit.WriteAsync(db, user, "STOCK_DOC_DELETE", "StockDocuments", documentId.ToString(),
                               Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", documentId, d.DocNumber);
    }

    /// <summary>modStockDocs.StockPartyRows: the active parties.</summary>
    public async Task<List<(int Id, string Name)>> PartiesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.StockParties.AsNoTracking().Where(p => p.IsActive).ToListAsync();
        return rows.Select(p => (p.StockPartyID, Name(p.PartyName, p.PartyNameEn, english))).OrderBy(p => p.Item2).ToList();
    }

    /// <summary>qryStockDocumentValue: Sum(CCur(Quantity * UnitCost)).</summary>
    private static decimal LineValue(decimal qty, decimal cost) => Math.Round(qty * cost, 4, MidpointRounding.ToEven);

    /// <summary>The vouchers, newest first (StockDocListRefresh): a type and a status (empty = all).</summary>
    public async Task<List<StockDocRow>> DocumentsAsync(string? docType, string? status, bool english, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = db.StockDocuments.AsNoTracking().AsQueryable();
        if (!string.IsNullOrWhiteSpace(docType))
        {
            q = q.Where(d => d.DocType == docType);
        }
        if (!string.IsNullOrWhiteSpace(status))
        {
            q = q.Where(d => d.Status == status);
        }
        var rows = await q.OrderByDescending(d => d.StockDocumentID).Take(take).ToListAsync();
        var ids = rows.Select(r => r.StockDocumentID).ToList();
        var lines = await db.StockDocumentLines.AsNoTracking().Where(l => ids.Contains(l.StockDocumentID)).ToListAsync();
        var parties = await db.StockParties.AsNoTracking().ToDictionaryAsync(p => p.StockPartyID);
        var warehouses = await db.Warehouses.AsNoTracking().ToDictionaryAsync(w => w.WarehouseID);
        var employees = await db.Employees.AsNoTracking().ToDictionaryAsync(e => e.EmployeeID, e => e.EmployeeName);
        return rows.Select(r =>
        {
            var mine = lines.Where(l => l.StockDocumentID == r.StockDocumentID).ToList();
            return new StockDocRow(r.StockDocumentID, r.DocNumber, r.DocType, r.DocDate,
                                   parties.TryGetValue(r.StockPartyID, out var p) ? Name(p.PartyName, p.PartyNameEn, english) : "",
                                   warehouses.TryGetValue(r.WarehouseID, out var w) ? Name(w.WarehouseName, w.WarehouseNameEn, english) : "",
                                   r.Status, mine.Count, mine.Sum(l => LineValue(l.Quantity, l.UnitCost)), employees.GetValueOrDefault(r.EmployeeID, ""));
        }).ToList();
    }

    /// <summary>One voucher with its lines (StockDocShow); Available = the free stock of its warehouse.</summary>
    public async Task<StockDocView?> DocumentAsync(int documentId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.StockDocuments.AsNoTracking().FirstOrDefaultAsync(x => x.StockDocumentID == documentId);
        if (d is null)
        {
            return null;
        }
        var units = await db.Units.AsNoTracking().ToDictionaryAsync(u => u.UnitID);
        var lines = await (from l in db.StockDocumentLines.AsNoTracking()
                           join p in db.Products on l.ProductID equals p.ProductID
                           where l.StockDocumentID == documentId
                           orderby l.StockDocumentLineID
                           select new { l, p }).ToListAsync();
        var views = new List<StockDocLineView>();
        foreach (var x in lines)
        {
            decimal available = await SalesService.AvailableQtyAsync(db, x.p.ProductID, d.WarehouseID)
                                - await SalesService.ReservedQtyAsync(db, x.p.ProductID, d.WarehouseID);
            views.Add(new StockDocLineView(x.l.StockDocumentLineID, x.p.ProductID, x.p.ProductCode, Name(x.p.ProductName, x.p.ProductNameEn, english),
                                           units.TryGetValue(x.p.UnitID, out var u) ? Name(u.UnitName, u.UnitNameEn, english) : "",
                                           x.l.Quantity, x.l.UnitCost, LineValue(x.l.Quantity, x.l.UnitCost), available));
        }
        var party = await db.StockParties.AsNoTracking().FirstOrDefaultAsync(p => p.StockPartyID == d.StockPartyID);
        var wh = await db.Warehouses.AsNoTracking().FirstOrDefaultAsync(w => w.WarehouseID == d.WarehouseID);
        string employee = await db.Employees.Where(e => e.EmployeeID == d.EmployeeID).Select(e => e.EmployeeName).FirstOrDefaultAsync() ?? "";
        return new StockDocView(d.StockDocumentID, d.DocNumber, d.DocType, d.DocDate, d.WarehouseID,
                                wh is null ? "" : Name(wh.WarehouseName, wh.WarehouseNameEn, english), d.StockPartyID,
                                party is null ? "" : Name(party.PartyName, party.PartyNameEn, english), d.Status, employee, d.Notes,
                                views.Sum(v => v.Value), views);
    }

    /// <summary>The cost a new line starts with on the page: an issue = the average cost (fixed), a receipt =
    /// ReceiptDefaultCost (the user may change it).</summary>
    public async Task<decimal> StartCostAsync(string docType, int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == productId);
        return p is null ? 0 : docType == "ISSUE" ? p.AverageCost : ReceiptDefaultCost(p);
    }

    // ------------------------------------------------------------------ the stock count

    private const string NoCountPermission = "لا تملك صلاحية الجرد.";

    private async Task<string> CountPermissionAsync(int employeeId)
    {
        string open = await permissions.OpenProblemAsync(employeeId, CountForm);
        if (open.Length > 0)
        {
            return open;
        }
        return await permissions.HasPermissionAsync(employeeId, "STOCK_COUNT") ? "" : NoCountPermission;
    }

    /// <summary>modPurchases.CreateStockCount: the count of one warehouse (0 = the user's), its lines from the stock of that
    /// warehouse; one open count per warehouse.</summary>
    public async Task<StockResult> CreateCountAsync(ActingUser user, int? categoryId, string? notes, int warehouseId = 0)
    {
        string msg = await CountPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        if (warehouseId == 0)
        {
            warehouseId = user.RepDay?.WarehouseID ?? await RepService.UserWarehouseAsync(db, user.EmployeeID);
        }
        msg = await PurchaseService.WarehouseProblemAsync(db, warehouseId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        string? openNo = await db.StockCounts.Where(c => c.Status == "OPEN" && c.WarehouseID == warehouseId).Select(c => c.CountNumber).FirstOrDefaultAsync();
        if (openNo is not null)
        {
            return StockResult.Refused("يوجد جرد مفتوح لهذا المخزن (" + openNo + "). رحّله أو ألغه قبل بدء جرد جديد له.");
        }
        var scope = db.Products.AsNoTracking().Where(p => p.IsActive && p.TrackStock);
        if (categoryId is { } cat)
        {
            scope = scope.Where(p => p.CategoryID == cat);
        }
        var products = await scope.OrderBy(p => p.ProductID).ToListAsync();
        if (products.Count == 0)
        {
            return StockResult.Refused("لا توجد منتجات نشطة للجرد في هذا الاختيار.");
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var c = new StockCounts
        {
            CountNumber = await NumberSequences.NextNumberAsync(db, "STOCK_COUNT"), CountDate = DateTime.Now, CategoryID = categoryId,
            WarehouseID = warehouseId, Status = "OPEN", EmployeeID = user.EmployeeID, Notes = SalesService.Clip(notes, 255),
        };
        db.StockCounts.Add(c);
        await db.SaveChangesAsync();
        foreach (var p in products)
        {
            db.StockCountDetails.Add(new StockCountDetails
            {
                StockCountID = c.StockCountID, ProductID = p.ProductID,
                SystemQuantity = await SalesService.AvailableQtyAsync(db, p.ProductID, warehouseId),
                ActualQuantity = null, Difference = 0, UnitCost = p.AverageCost, DifferenceValue = 0,
            });
        }
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "STOCK_COUNT_OPEN", "StockCounts", c.CountNumber);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", c.StockCountID, c.CountNumber);
    }

    /// <summary>CountLineChanged of frmStockCountLines: the counted quantity (empty = not counted) and its difference.</summary>
    public async Task<StockResult> SetCountedAsync(ActingUser user, int countId, IReadOnlyList<StockCountEdit> edits)
    {
        string msg = await CountPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.StockCounts.AsNoTracking().FirstOrDefaultAsync(x => x.StockCountID == countId);
        if (c is null || c.Status != "OPEN")
        {
            return StockResult.Refused("اختر جردًا مفتوحًا أولًا.");
        }
        if (edits.Any(e => e.ActualQuantity < 0))
        {
            return StockResult.Refused("الكمية الفعلية لا يمكن أن تكون سالبة.");
        }
        var ids = edits.Select(e => e.StockCountDetailID).ToList();
        var rows = await db.StockCountDetails.Where(d => d.StockCountID == countId && ids.Contains(d.StockCountDetailID)).ToDictionaryAsync(d => d.StockCountDetailID);
        foreach (var e in edits)
        {
            if (rows.TryGetValue(e.StockCountDetailID, out var d))
            {
                d.ActualQuantity = e.ActualQuantity;
                d.Difference = e.ActualQuantity is { } a ? a - d.SystemQuantity : 0;
                d.DifferenceValue = MoneyMath.RoundMoney(d.Difference * d.UnitCost);
            }
        }
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", countId, c.CountNumber);
    }

    /// <summary>CountScanCode: each scan adds 1 (or n with "n*code") to the counted quantity of the product of that barcode or
    /// code. Id = the line scanned.</summary>
    public async Task<StockResult> ScanCountAsync(ActingUser user, int countId, string code)
    {
        string msg = await CountPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.StockCounts.AsNoTracking().FirstOrDefaultAsync(x => x.StockCountID == countId);
        if (c is null || c.Status != "OPEN")
        {
            return StockResult.Refused("اختر جردًا مفتوحًا أولًا.");
        }
        (decimal qty, string text) = SplitQtyPrefix((code ?? "").Trim());
        var line = await (from d in db.StockCountDetails
                          join p in db.Products on d.ProductID equals p.ProductID
                          where d.StockCountID == countId && (p.Barcode == text || p.ProductCode == text)
                          select d).FirstOrDefaultAsync();
        if (line is null)
        {
            bool exists = await db.Products.AnyAsync(p => p.Barcode == text || p.ProductCode == text);
            return StockResult.Refused(exists ? "المنتج موجود لكنه ليس ضمن هذا الجرد (تصنيف آخر أو غير نشط)."
                                              : "لم يتم العثور على منتج بالباركود أو الكود: " + text);
        }
        line.ActualQuantity = (line.ActualQuantity ?? 0) + qty;
        line.Difference = line.ActualQuantity.Value - line.SystemQuantity;
        line.DifferenceValue = MoneyMath.RoundMoney(line.Difference * line.UnitCost);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", line.StockCountDetailID, c.CountNumber);
    }

    /// <summary>modPOS.SplitQtyPrefix: "3*628..." = 3 of the code.</summary>
    public static (decimal Qty, string Code) SplitQtyPrefix(string code)
    {
        int star = code.IndexOf('*');
        if (star > 0 && decimal.TryParse(code[..star].Trim(), System.Globalization.NumberStyles.Number,
                                          System.Globalization.CultureInfo.InvariantCulture, out decimal q) && q > 0)
        {
            return (q, code[(star + 1)..].Trim());
        }
        return (1, code);
    }

    /// <summary>CountRefreshSystem: the recorded quantities and costs again from the stock of the counted warehouse now (sales
    /// made while counting), and the differences. Posting does the same.</summary>
    public async Task<StockResult> RefreshCountAsync(ActingUser user, int countId)
    {
        string msg = await CountPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.StockCounts.AsNoTracking().FirstOrDefaultAsync(x => x.StockCountID == countId);
        if (c is null || c.Status != "OPEN")
        {
            return StockResult.Refused("اختر جردًا مفتوحًا أولًا.");
        }
        var rows = await db.StockCountDetails.Where(d => d.StockCountID == countId).ToListAsync();
        var costs = await db.Products.AsNoTracking().Where(p => rows.Select(r => r.ProductID).Contains(p.ProductID))
                                     .ToDictionaryAsync(p => p.ProductID, p => p.AverageCost);
        foreach (var d in rows)
        {
            decimal sys = await SalesService.AvailableQtyAsync(db, d.ProductID, c.WarehouseID);
            d.SystemQuantity = sys;
            d.UnitCost = costs.GetValueOrDefault(d.ProductID);
            d.Difference = d.ActualQuantity is { } a ? a - sys : 0;
            d.DifferenceValue = MoneyMath.RoundMoney(d.Difference * d.UnitCost);
        }
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", countId, c.CountNumber);
    }

    /// <summary>modPurchases.PostStockCount: the differences against the stock of the warehouse at posting time become
    /// adjustment moves at the average cost; uncounted lines stay unless uncountedAsZero. Message = the lines adjusted and
    /// their net value, as PostCountScreen shows them.</summary>
    public async Task<StockResult> PostCountAsync(ActingUser user, int countId, bool uncountedAsZero = false)
    {
        string msg = await CountPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.StockCounts.FirstOrDefaultAsync(x => x.StockCountID == countId);
        if (c is null || c.Status != "OPEN")
        {
            return StockResult.Refused("الجرد غير موجود أو تم ترحيله أو إلغاؤه.");
        }
        int adjusted = 0;
        decimal net = 0;
        await using var tx = await db.Database.BeginTransactionAsync();
        foreach (var d in await db.StockCountDetails.Where(x => x.StockCountID == countId).OrderBy(x => x.StockCountDetailID).ToListAsync())
        {
            decimal cost = await db.Products.Where(p => p.ProductID == d.ProductID).Select(p => p.AverageCost).FirstAsync();
            decimal sys = await SalesService.AvailableQtyAsync(db, d.ProductID, c.WarehouseID);
            decimal actual = d.ActualQuantity is null && !uncountedAsZero ? sys : d.ActualQuantity ?? 0;
            decimal diff = actual - sys;
            d.SystemQuantity = sys;
            if (d.ActualQuantity is not null || uncountedAsZero)
            {
                d.ActualQuantity = actual;
            }
            d.Difference = diff;
            d.UnitCost = cost;
            d.DifferenceValue = MoneyMath.RoundMoney(diff * cost);
            await db.SaveChangesAsync();
            if (diff != 0)
            {
                await SalesService.ApplyStockMovementAsync(db, user, d.ProductID, diff, TtAdjustment, cost, "STOCK_COUNT", countId,
                                                           c.CountNumber, c.WarehouseID);
                adjusted++;
                net += MoneyMath.RoundMoney(diff * cost);
            }
        }
        c.Status = "POSTED";
        c.PostedAt = DateTime.Now;
        c.PostedByID = user.EmployeeID;
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "STOCK_COUNT_POST", "StockCounts", c.CountNumber,
                        "Lines=" + adjusted + " Value=" + net.ToString(System.Globalization.CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, adjusted + "|" + net.ToString(System.Globalization.CultureInfo.InvariantCulture), countId, c.CountNumber);
    }

    /// <summary>modPurchases.CancelStockCount: an open count only; no stock changes.</summary>
    public async Task<StockResult> CancelCountAsync(ActingUser user, int countId)
    {
        string msg = await CountPermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.StockCounts.FirstOrDefaultAsync(x => x.StockCountID == countId);
        if (c is null || c.Status != "OPEN")
        {
            return StockResult.Refused("لا يمكن إلغاء جرد مُرحّل أو ملغى.");
        }
        c.Status = "CANCELLED";
        Audit.LogAction(db, user, "STOCK_COUNT_CANCEL", "StockCounts", countId.ToString());
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", countId, c.CountNumber);
    }

    /// <summary>The counts, newest first (cboCount of frmStockCount): a status (empty = all).</summary>
    public async Task<List<StockCountRow>> CountsAsync(string? status, bool english, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = db.StockCounts.AsNoTracking().AsQueryable();
        if (!string.IsNullOrWhiteSpace(status))
        {
            q = q.Where(c => c.Status == status);
        }
        var rows = await q.OrderByDescending(c => c.StockCountID).Take(take).ToListAsync();
        var ids = rows.Select(r => r.StockCountID).ToList();
        var sums = await db.StockCountDetails.AsNoTracking().Where(d => ids.Contains(d.StockCountID)).GroupBy(d => d.StockCountID)
            .Select(g => new { g.Key, N = g.Count(), C = g.Count(d => d.ActualQuantity != null), V = g.Sum(d => d.DifferenceValue) })
            .ToDictionaryAsync(x => x.Key);
        var warehouses = await db.Warehouses.AsNoTracking().ToDictionaryAsync(w => w.WarehouseID);
        var categories = await db.Categories.AsNoTracking().ToDictionaryAsync(g => g.CategoryID);
        return rows.Select(r => new StockCountRow(r.StockCountID, r.CountNumber, r.CountDate,
                                                  warehouses.TryGetValue(r.WarehouseID, out var w) ? Name(w.WarehouseName, w.WarehouseNameEn, english) : "",
                                                  r.CategoryID is { } g && categories.TryGetValue(g, out var cat) ? Name(cat.CategoryName, cat.CategoryNameEn, english) : null,
                                                  r.Status, sums.TryGetValue(r.StockCountID, out var s) ? s.N : 0, s?.C ?? 0, s?.V ?? 0)).ToList();
    }

    /// <summary>One count with its lines (ShowStockCount, by product name; differencesOnly = chkDiffOnly) and its summary
    /// (RefreshCountSummary).</summary>
    public async Task<StockCountView?> CountAsync(int countId, bool english, bool differencesOnly = false)
    {
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.StockCounts.AsNoTracking().FirstOrDefaultAsync(x => x.StockCountID == countId);
        if (c is null)
        {
            return null;
        }
        var all = await (from d in db.StockCountDetails.AsNoTracking()
                         join p in db.Products on d.ProductID equals p.ProductID
                         where d.StockCountID == countId
                         select new { d, p }).ToListAsync();
        var summary = new StockCountSummary(all.Count, all.Count(x => x.d.ActualQuantity != null),
                                            all.Where(x => x.d.DifferenceValue < 0).Sum(x => x.d.DifferenceValue),
                                            all.Where(x => x.d.DifferenceValue > 0).Sum(x => x.d.DifferenceValue));
        var lines = all.Where(x => !differencesOnly || (x.d.ActualQuantity != null && x.d.Difference != 0))
                       .Select(x => new StockCountLineView(x.d.StockCountDetailID, x.p.ProductID, x.p.ProductCode, x.p.Barcode,
                                                           Name(x.p.ProductName, x.p.ProductNameEn, english), x.d.SystemQuantity, x.d.ActualQuantity,
                                                           x.d.Difference, x.d.UnitCost, x.d.DifferenceValue))
                       .OrderBy(l => l.ProductName, StringComparer.Ordinal).ToList();
        var wh = await db.Warehouses.AsNoTracking().FirstOrDefaultAsync(w => w.WarehouseID == c.WarehouseID);
        var cat = c.CategoryID is { } g ? await db.Categories.AsNoTracking().FirstOrDefaultAsync(x => x.CategoryID == g) : null;
        var employees = await db.Employees.AsNoTracking().ToDictionaryAsync(e => e.EmployeeID, e => e.EmployeeName);
        return new StockCountView(c.StockCountID, c.CountNumber, c.CountDate, cat is null ? null : Name(cat.CategoryName, cat.CategoryNameEn, english),
                                  c.WarehouseID, wh is null ? "" : Name(wh.WarehouseName, wh.WarehouseNameEn, english), c.Status, c.PostedAt,
                                  employees.GetValueOrDefault(c.EmployeeID, ""),
                                  c.PostedByID is { } pb ? employees.GetValueOrDefault(pb) : null, c.Notes, summary, lines);
    }

    /// <summary>The count StockCountLoad opens: the open count of the user's warehouse, else the last open one, else the last.</summary>
    public async Task<int?> StartCountAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        int wh = await RepService.UserWarehouseAsync(db, employeeId);
        int? id = await db.StockCounts.Where(c => c.Status == "OPEN" && c.WarehouseID == wh).Select(c => (int?)c.StockCountID).FirstOrDefaultAsync();
        id ??= await db.StockCounts.Where(c => c.Status == "OPEN").MaxAsync(c => (int?)c.StockCountID);
        return id ?? await db.StockCounts.MaxAsync(c => (int?)c.StockCountID);
    }

    /// <summary>The active categories (cboCategory of frmStockCount).</summary>
    public async Task<List<(int Id, string Name)>> CategoriesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.Categories.AsNoTracking().Where(c => c.IsActive).ToListAsync();
        return rows.Select(c => (c.CategoryID, Name(c.CategoryName, c.CategoryNameEn, english))).OrderBy(c => c.Item2).ToList();
    }
}
