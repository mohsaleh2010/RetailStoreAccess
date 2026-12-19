using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Common;
using RetailStore.Domain.Sales;

namespace RetailStore.Data.Services;

/// <summary>A line of a stock voucher or note as the page sends it: the product, its quantity in pieces, its price (a note) or
/// cost (a receipt voucher; 0 = the default) and, on a note made from an order, the order line it delivers or receives.</summary>
public sealed record StockLineInput(int ProductID, decimal Quantity, decimal Price = 0, int? OrderLineID = null);

/// <summary>A new stock voucher (ISSUE / RECEIPT, docs/59) or note (DELIVERY / RECEIPT, docs/61): its type, warehouse, party
/// (a stock party, a customer or a supplier), notes and lines.</summary>
public sealed record StockVoucherRequest(string Type, int WarehouseID, int PartyID, string? Notes, IReadOnlyList<StockLineInput> Lines);

/// <summary>A line of a voucher or note on its edit page.</summary>
public sealed record StockLineView(int LineID, int ProductID, string ProductCode, string ProductName, decimal Quantity, decimal Price,
                                   decimal Available, int? OrderLineID);

/// <summary>A voucher or note as its edit page shows it.</summary>
public sealed record StockVoucherView(int Id, string Number, string Type, string Status, int WarehouseID, string Warehouse, int PartyID,
                                      string Party, string? Notes, string? OrderNumber, List<StockLineView> Lines);

/// <summary>A line of a stock count: the product, the quantity recorded, the quantity counted (null = not counted yet), the
/// difference and its value.</summary>
public sealed record CountLineView(int DetailID, int ProductID, string ProductCode, string? Barcode, string ProductName, decimal SystemQuantity,
                                   decimal? ActualQuantity, decimal Difference, decimal UnitCost, decimal DifferenceValue);

/// <summary>A stock count with its lines and summary (frmStockCount: lblCountInfo, lblCountSummary).</summary>
public sealed record CountView(int Id, string Number, DateTime Date, string Status, int WarehouseID, string Warehouse, string? Category,
                               DateTime? PostedAt, string? Notes, List<CountLineView> Lines, int Counted, decimal Shortage, decimal Overage);

/// <summary>The stock documents of plan 2 on the web (docs/97, plan 8F-2): the stock count (modPurchases.CreateStockCount /
/// PostStockCount / CancelStockCount and the screen procedures of modPurchaseScreens), the issue and receipt vouchers of a stock
/// party (modStockDocs), the delivery and receipt notes (modStockNotes, with the order checks of modSalesOrders /
/// modPurchaseOrders) and the manual stock moves (modPurchases.PostManualStock). Each keeps the checks of Access, their order
/// and their messages, writes the same rows and leaves the journal to SyncJournal. The invoice of a note stays in Access.</summary>
public sealed class StockDocsService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string CountForm = "frmStockCount", DocumentForm = "frmStockDocument", NoteForm = "frmStockNote", InventoryForm = "frmInventory";
    public const int TtStockIn = 5, TtStockOut = 6, TtAdjustment = 7, TtOpening = 8;
    public const int TtPartyIssue = 11, TtPartyReceipt = 12, TtDeliveryNote = 13, TtReceiptNote = 14;

    private SalesService Sales => new(factory, permissions);

    private static string N(string arabic, string? english, bool en) => SalesService.Name(arabic, english, en);

    private async Task<string> FormProblemAsync(int employeeId, string form, ScreenAction? action, string permission, string noPermission)
    {
        string msg = await permissions.OpenProblemAsync(employeeId, form);
        if (msg.Length == 0 && action is { } a)
        {
            msg = await permissions.ActionProblemAsync(employeeId, form, a);
        }
        if (msg.Length == 0 && !await permissions.HasPermissionAsync(employeeId, permission))
        {
            msg = noPermission;
        }
        return msg;
    }

    private static Task<bool> ActiveWarehouseAsync(RetailDbContext db, int id) => db.Warehouses.AnyAsync(w => w.IsActive && w.WarehouseID == id);

    /// <summary>The stock check of an operation (modSales.CheckStockAvailable): Saved, a question or a refusal.</summary>
    private async Task<(SaveStatus Status, string Message, string ShortList)> CheckStockAsync(RetailDbContext db, Settings settings, ActingUser user,
        IEnumerable<(int ProductID, decimal Qty)> lines, int warehouseId, string operation, int exceptOrder = 0)
    {
        var all = lines.ToList();
        var ids = all.Select(l => l.ProductID).Distinct().ToList();
        var products = await db.Products.AsNoTracking().Where(p => ids.Contains(p.ProductID)).ToDictionaryAsync(p => p.ProductID);
        return await Sales.CheckStockAsync(db, settings, user.EmployeeID, all.Select(l => (products[l.ProductID], l.Qty)).ToList(), warehouseId,
                                           operation, exceptOrder);
    }

    private static void LogNegative(RetailDbContext db, ActingUser user, (SaveStatus Status, string Message, string ShortList) stock, string operation)
    {
        if (stock.ShortList.Length > 0)
        {
            Audit.LogAction(db, user, "NEGATIVE_STOCK", "Products", "",
                            stock.Status == SaveStatus.Saved ? stock.Message : operation + " - approved by user:" + stock.ShortList);
        }
    }

    /// <summary>modAudit.AuditDeleted: every field that had a value.</summary>
    private static Task AuditDeletedAsync(RetailDbContext db, ActingUser user, string action, string table, int id,
                                          List<(string Field, string Caption, object? Value)> snapshot)
    {
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList();
        return Audit.WriteAsync(db, user, action, table, id.ToString(), Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
    }

    /// <summary>modAudit.AuditEdited: the fields whose value changed.</summary>
    private static async Task AuditEditedAsync(RetailDbContext db, ActingUser user, string action, string table, int id, object entity,
                                               List<(string Field, string Caption, object? Value)> before)
    {
        var after = Audit.Snapshot(table, entity);
        var changes = before.Zip(after).Where(x => !Audit.SameValue(x.First.Value, x.Second.Value))
                            .Select(x => new AuditChange(x.First.Field, x.First.Caption, Audit.ValueText(x.First.Value), Audit.ValueText(x.Second.Value)))
                            .ToList();
        if (changes.Count > 0 || action != "EDIT")
        {
            await Audit.WriteAsync(db, user, action, table, id.ToString(), Audit.Label(after.Select(s => (s.Field, s.Value))), changes);
        }
    }

    /// <summary>modAudit for a new line of a bound grid (AuditFormBefore / AuditFormAfter): ADD with every field that has a value.</summary>
    private static Task AuditAddedAsync(RetailDbContext db, ActingUser user, string table, int id, object entity)
    {
        var snapshot = Audit.Snapshot(table, entity);
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, "", Audit.ValueText(s.Value))).ToList();
        return Audit.WriteAsync(db, user, "ADD", table, id.ToString(), Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
    }

    // ================================================================== stock issue and receipt vouchers (modStockDocs, docs/59)

    private const string NoDocsPermission = "ليست لديك صلاحية سندات الصرف والاستلام المخزني.";

    /// <summary>modStockDocs.StockDocLineProblem.</summary>
    public static string DocLineProblem(Products? p, decimal qty, decimal cost)
    {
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
        return cost < 0 ? "تكلفة الوحدة لا تكون سالبة." : "";
    }

    /// <summary>modStockDocs.ReceiptDefaultCost: the average cost, else the purchase price.</summary>
    public static decimal ReceiptDefaultCost(Products p) => p.AverageCost > 0 ? p.AverageCost : p.PurchasePrice;

    /// <summary>The cost a line keeps (StockDocLineBeforeUpdate): an issue = the average cost; a receipt = its typed cost, else the default.</summary>
    private static decimal DocLineCost(string docType, Products p, decimal typed) =>
        docType == "ISSUE" ? p.AverageCost : typed == 0 ? ReceiptDefaultCost(p) : typed;

    private async Task<string> DocLinesProblemAsync(RetailDbContext db, IReadOnlyList<StockLineInput> lines)
    {
        foreach (var l in lines)
        {
            var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == l.ProductID);
            string msg = DocLineProblem(p, l.Quantity, l.Price);
            if (msg.Length > 0)
            {
                return msg;
            }
        }
        return "";
    }

    /// <summary>modStockDocs.CreateStockDocument, then its lines (frmStockDocumentLines checks each line).</summary>
    public async Task<StockResult> CreateDocumentAsync(ActingUser user, StockVoucherRequest req)
    {
        string msg = await FormProblemAsync(user.EmployeeID, DocumentForm, ScreenAction.Add, "STOCK_DOCS", NoDocsPermission);
        await using var db = await factory.CreateDbContextAsync();
        if (msg.Length == 0)
        {
            if (req.Type != "ISSUE" && req.Type != "RECEIPT")
            {
                msg = "اختر نوع السند: صرف أو استلام.";
            }
            else if (!await ActiveWarehouseAsync(db, req.WarehouseID))
            {
                msg = "اختر المخزن.";
            }
            else if (!await db.StockParties.AnyAsync(p => p.IsActive && p.StockPartyID == req.PartyID))
            {
                msg = "اختر الجهة.";
            }
        }
        if (msg.Length == 0)
        {
            msg = await DocLinesProblemAsync(db, req.Lines);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var d = new StockDocuments
        {
            DocNumber = await NumberSequences.NextNumberAsync(db, req.Type == "ISSUE" ? "STOCK_ISSUE" : "STOCK_RECEIPT"), DocType = req.Type,
            DocDate = DateTime.Now, WarehouseID = req.WarehouseID, StockPartyID = req.PartyID, Status = "DRAFT", EmployeeID = user.EmployeeID,
            Notes = SalesService.Clip(req.Notes, 255),
        };
        db.StockDocuments.Add(d);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "STOCK_DOC_NEW", "StockDocuments", d.StockDocumentID.ToString());
        await db.SaveChangesAsync();
        await ReplaceDocLinesAsync(db, user, d, req.Lines);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", d.StockDocumentID, d.DocNumber);
    }

    /// <summary>The lines of a draft voucher, as the lines grid saves them one by one: a changed line = EDIT, a new one = ADD, a
    /// removed one = STOCK_DOC_LINE_DELETE (StockDocRemoveLine), each audited.</summary>
    private static async Task ReplaceDocLinesAsync(RetailDbContext db, ActingUser user, StockDocuments d, IReadOnlyList<StockLineInput> lines)
    {
        var old = await db.StockDocumentLines.Where(x => x.StockDocumentID == d.StockDocumentID).OrderBy(x => x.StockDocumentLineID).ToListAsync();
        for (int i = 0; i < lines.Count; i++)
        {
            var l = lines[i];
            var p = await db.Products.AsNoTracking().FirstAsync(x => x.ProductID == l.ProductID);
            decimal cost = DocLineCost(d.DocType, p, l.Price);
            if (i < old.Count)
            {
                var before = Audit.Snapshot("StockDocumentLines", old[i]);
                old[i].ProductID = l.ProductID;
                old[i].Quantity = l.Quantity;
                old[i].UnitCost = cost;
                await db.SaveChangesAsync();
                await AuditEditedAsync(db, user, "EDIT", "StockDocumentLines", old[i].StockDocumentLineID, old[i], before);
            }
            else
            {
                var n = new StockDocumentLines { StockDocumentID = d.StockDocumentID, ProductID = l.ProductID, Quantity = l.Quantity, UnitCost = cost };
                db.StockDocumentLines.Add(n);
                await db.SaveChangesAsync();
                await AuditAddedAsync(db, user, "StockDocumentLines", n.StockDocumentLineID, n);
            }
        }
        foreach (var x in old.Skip(lines.Count))
        {
            var snapshot = Audit.Snapshot("StockDocumentLines", x);
            db.StockDocumentLines.Remove(x);
            await db.SaveChangesAsync();
            await AuditDeletedAsync(db, user, "STOCK_DOC_LINE_DELETE", "StockDocumentLines", x.StockDocumentLineID, snapshot);
        }
    }

    /// <summary>The lines and notes of a draft voucher (its edit page): "تُعدَّل أسطر المسودة فقط." once posted.</summary>
    public async Task<StockResult> SaveDocumentAsync(ActingUser user, int id, string? notes, IReadOnlyList<StockLineInput> lines)
    {
        string msg = await FormProblemAsync(user.EmployeeID, DocumentForm, ScreenAction.Edit, "STOCK_DOCS", NoDocsPermission);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.StockDocuments.FirstOrDefaultAsync(x => x.StockDocumentID == id);
        if (d is null || d.Status != "DRAFT")
        {
            return StockResult.Refused("تُعدَّل أسطر المسودة فقط.");
        }
        msg = await DocLinesProblemAsync(db, lines);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var before = Audit.Snapshot("StockDocuments", d);
        d.Notes = SalesService.Clip(notes, 255);
        await db.SaveChangesAsync();
        await AuditEditedAsync(db, user, "EDIT", "StockDocuments", id, d, before);
        await ReplaceDocLinesAsync(db, user, d, lines);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", id, d.DocNumber);
    }

    /// <summary>modStockDocs.PostStockDocument: an issue leaves the warehouse at the average cost; a receipt enters it at its typed
    /// cost, which updates the average. confirmStock = the user answered yes to the question on the stock.</summary>
    public async Task<StockResult> PostDocumentAsync(ActingUser user, int id, bool confirmStock = false)
    {
        string msg = await FormProblemAsync(user.EmployeeID, DocumentForm, ScreenAction.Edit, "STOCK_DOCS", NoDocsPermission);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.StockDocuments.FirstOrDefaultAsync(x => x.StockDocumentID == id);
        if (d is null || d.Status != "DRAFT")
        {
            return StockResult.Refused("السند غير موجود أو تم ترحيله.");
        }
        var settings = await SettingsReader.ReadAsync(db);
        msg = await PurchaseService.WarehouseProblemAsync(db, d.WarehouseID);
        if (msg.Length == 0 && !await db.StockParties.AnyAsync(p => p.IsActive && p.StockPartyID == d.StockPartyID))
        {
            msg = "الجهة غير موجودة أو غير نشطة.";
        }
        if (msg.Length == 0)
        {
            msg = StockService.ClosedPeriodProblem(DateTime.Today, settings.ClosedThrough);
        }
        var lines = await db.StockDocumentLines.Where(x => x.StockDocumentID == id).OrderBy(x => x.StockDocumentLineID).ToListAsync();
        if (msg.Length == 0)
        {
            foreach (var l in lines)
            {
                if (msg.Length == 0)
                {
                    msg = DocLineProblem(await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == l.ProductID), l.Quantity, l.UnitCost);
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
        const string operation = "الصرف المخزني";
        (SaveStatus Status, string Message, string ShortList) stock = (SaveStatus.Saved, "", "");
        if (d.DocType == "ISSUE")
        {
            stock = await CheckStockAsync(db, settings, user, lines.Select(l => (l.ProductID, l.Quantity)), d.WarehouseID, operation);
            if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
            {
                return new StockResult(stock.Status, stock.Message);
            }
        }
        string party = await db.StockParties.Where(p => p.StockPartyID == d.StockPartyID).Select(p => p.PartyName).FirstOrDefaultAsync() ?? "";
        await using var tx = await db.Database.BeginTransactionAsync();
        LogNegative(db, user, stock, operation);
        foreach (var l in lines)
        {
            if (d.DocType == "ISSUE")
            {
                decimal cost = await db.Products.Where(p => p.ProductID == l.ProductID).Select(p => p.AverageCost).FirstOrDefaultAsync();
                l.UnitCost = cost;
                await db.SaveChangesAsync();
                await SalesService.ApplyStockMovementAsync(db, user, l.ProductID, -l.Quantity, TtPartyIssue, cost, "STOCK_DOC", id, d.DocNumber,
                                                           d.WarehouseID, notes: party);
            }
            else
            {
                await SalesService.ApplyStockMovementAsync(db, user, l.ProductID, l.Quantity, TtPartyReceipt, l.UnitCost, "STOCK_DOC", id, d.DocNumber,
                                                           d.WarehouseID, recalcAverage: true, notes: party);
            }
        }
        d.DocDate = DateTime.Now;
        d.Status = "POSTED";
        Audit.LogAction(db, user, "STOCK_DOC_POST", "StockDocuments", d.DocNumber, d.DocType + " Warehouse=" + d.WarehouseID + " Party=" + d.StockPartyID);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", id, d.DocNumber);
    }

    /// <summary>Takes back the moves of a posted voucher or note (UnpostStockDocument / UnpostStockNote): the stock of each move
    /// is given back, and a receipt takes back the average cost it brought (WeightedAverage of the opposite quantity).</summary>
    private static async Task TakeBackMovesAsync(RetailDbContext db, string refType, int id, bool receipt)
    {
        var moves = await db.InventoryTransactions.Where(x => x.ReferenceType == refType && x.ReferenceID == id).ToListAsync();
        foreach (var m in moves)
        {
            var p = await db.Products.FirstAsync(x => x.ProductID == m.ProductID);
            decimal newAvg = p.AverageCost;
            if (receipt)
            {
                newAvg = InvoiceCalculator.WeightedAverage(p.CurrentQuantity, p.AverageCost, -m.Quantity, m.UnitCost);
            }
            p.AverageCost = newAvg;
            p.CurrentQuantity -= m.Quantity;
            p.UpdatedAt = DateTime.Now;
        }
        db.InventoryTransactions.RemoveRange(moves);
        await db.SaveChangesAsync();
    }

    /// <summary>modStockDocs.UnpostStockDocument: the voucher is a draft again.</summary>
    public async Task<StockResult> UnpostDocumentAsync(ActingUser user, int id, bool confirmStock = false)
    {
        string msg = await FormProblemAsync(user.EmployeeID, DocumentForm, ScreenAction.Edit, "STOCK_DOCS", NoDocsPermission);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.StockDocuments.FirstOrDefaultAsync(x => x.StockDocumentID == id);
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
        const string operation = "إلغاء ترحيل سند الاستلام";
        (SaveStatus Status, string Message, string ShortList) stock = (SaveStatus.Saved, "", "");
        if (d.DocType == "RECEIPT")
        {
            var lines = await db.StockDocumentLines.AsNoTracking().Where(x => x.StockDocumentID == id).Select(x => new { x.ProductID, x.Quantity }).ToListAsync();
            if (lines.Count > 0)
            {
                stock = await CheckStockAsync(db, settings, user, lines.Select(l => (l.ProductID, l.Quantity)), d.WarehouseID, operation);
                if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
                {
                    return new StockResult(stock.Status, stock.Message);
                }
            }
        }
        var before = Audit.Snapshot("StockDocuments", d);
        await using var tx = await db.Database.BeginTransactionAsync();
        LogNegative(db, user, stock, operation);
        await TakeBackMovesAsync(db, "STOCK_DOC", id, d.DocType == "RECEIPT");
        d.Status = "DRAFT";
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        await AuditEditedAsync(db, user, "STOCK_DOC_UNPOST", "StockDocuments", id, d, before);
        return new StockResult(SaveStatus.Saved, "", id, d.DocNumber);
    }

    /// <summary>modStockDocs.DeleteStockDocument: a draft only; its lines go with it.</summary>
    public async Task<StockResult> DeleteDocumentAsync(ActingUser user, int id)
    {
        string msg = await FormProblemAsync(user.EmployeeID, DocumentForm, ScreenAction.Delete, "STOCK_DOCS", NoDocsPermission);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.StockDocuments.FirstOrDefaultAsync(x => x.StockDocumentID == id);
        if (d is null || d.Status != "DRAFT")
        {
            return StockResult.Refused("تُحذف المسودة فقط. ألغِ ترحيل السند أولًا.");
        }
        var snapshot = Audit.Snapshot("StockDocuments", d);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.StockDocumentLines.RemoveRange(await db.StockDocumentLines.Where(x => x.StockDocumentID == id).ToListAsync());
        db.StockDocuments.Remove(d);
        await db.SaveChangesAsync();
        await AuditDeletedAsync(db, user, "STOCK_DOC_DELETE", "StockDocuments", id, snapshot);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", id, d.DocNumber);
    }

    // ================================================================== delivery and receipt notes (modStockNotes, docs/61)

    private const string NoNotesPermission = "ليست لديك صلاحية أذونات التسليم والاستلام.";

    /// <summary>modStockNotes.StockNoteLineProblem.</summary>
    public static string NoteLineProblem(Products? p, decimal qty, decimal price)
    {
        if (p is null)
        {
            return "اختر الصنف.";
        }
        if (!p.TrackStock)
        {
            return "هذا الصنف لا يتابع المخزون، فلا يُسلَّم ولا يُستلم بإذن.";
        }
        if (qty <= 0)
        {
            return "الكمية أكبر من صفر.";
        }
        return price < 0 ? "السعر لا يكون سالبًا." : "";
    }

    private static Task<bool> NotePartyIsActiveAsync(RetailDbContext db, string type, int partyId) =>
        type == "RECEIPT" ? db.Suppliers.AnyAsync(s => s.IsActive && s.SupplierID == partyId)
                          : db.Customers.AnyAsync(c => c.IsActive && c.CustomerID == partyId);

    /// <summary>The price a note line starts with (StockNoteLineBeforeUpdate, a price left at 0): a receipt = the purchase price, else
    /// the average cost; a delivery = the selling price through the customer's price list (modPriceLists.CustomerPrice).</summary>
    public static async Task<decimal> NoteDefaultPriceAsync(RetailDbContext db, string type, Products p, int partyId)
    {
        if (type == "RECEIPT")
        {
            return p.PurchasePrice > 0 ? p.PurchasePrice : p.AverageCost;
        }
        return await SalesService.CustomerPriceAsync(db, partyId, p, null, p.SellingPrice);
    }

    /// <summary>The default price of a new line on the page (the same rule as the lines grid).</summary>
    public async Task<decimal> NoteLinePriceAsync(string type, int partyId, int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == productId);
        return p is null ? 0 : await NoteDefaultPriceAsync(db, type, p, partyId);
    }

    private async Task<string> NoteLinesProblemAsync(RetailDbContext db, IReadOnlyList<StockLineInput> lines)
    {
        foreach (var l in lines)
        {
            string msg = NoteLineProblem(await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == l.ProductID), l.Quantity, l.Price);
            if (msg.Length > 0)
            {
                return msg;
            }
        }
        return "";
    }

    /// <summary>modStockNotes.CreateStockNote, then its lines (frmStockNoteLines checks each line).</summary>
    public async Task<StockResult> CreateNoteAsync(ActingUser user, StockVoucherRequest req)
    {
        string msg = await FormProblemAsync(user.EmployeeID, NoteForm, ScreenAction.Add, "STOCK_NOTES", NoNotesPermission);
        await using var db = await factory.CreateDbContextAsync();
        if (msg.Length == 0)
        {
            if (req.Type != "DELIVERY" && req.Type != "RECEIPT")
            {
                msg = "اختر نوع الإذن: تسليم لعميل أو استلام من مورد.";
            }
            else if (!await ActiveWarehouseAsync(db, req.WarehouseID))
            {
                msg = "اختر المخزن.";
            }
            else if (!await NotePartyIsActiveAsync(db, req.Type, req.PartyID))
            {
                msg = req.Type == "RECEIPT" ? "اختر المورد." : "اختر العميل.";
            }
        }
        if (msg.Length == 0)
        {
            msg = await NoteLinesProblemAsync(db, req.Lines);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var n = new StockNotes
        {
            NoteNumber = await NumberSequences.NextNumberAsync(db, req.Type == "DELIVERY" ? "DELIVERY_NOTE" : "RECEIPT_NOTE"), NoteType = req.Type,
            NoteDate = DateTime.Now, WarehouseID = req.WarehouseID, CustomerID = req.Type == "DELIVERY" ? req.PartyID : null,
            SupplierID = req.Type == "RECEIPT" ? req.PartyID : null, Status = "DRAFT", EmployeeID = user.EmployeeID,
            Notes = SalesService.Clip(req.Notes, 255),
        };
        db.StockNotes.Add(n);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "STOCK_NOTE_NEW", "StockNotes", n.StockNoteID.ToString());
        await db.SaveChangesAsync();
        await ReplaceNoteLinesAsync(db, user, n, req.Lines);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", n.StockNoteID, n.NoteNumber);
    }

    /// <summary>The lines of a draft note (the lines grid): a price left at 0 takes the default price; a line keeps the order line
    /// it delivers or receives.</summary>
    private static async Task ReplaceNoteLinesAsync(RetailDbContext db, ActingUser user, StockNotes n, IReadOnlyList<StockLineInput> lines)
    {
        var old = await db.StockNoteLines.Where(x => x.StockNoteID == n.StockNoteID).OrderBy(x => x.StockNoteLineID).ToListAsync();
        int party = (n.NoteType == "DELIVERY" ? n.CustomerID : n.SupplierID) ?? 0;
        for (int i = 0; i < lines.Count; i++)
        {
            var l = lines[i];
            var p = await db.Products.AsNoTracking().FirstAsync(x => x.ProductID == l.ProductID);
            decimal price = l.Price == 0 ? await NoteDefaultPriceAsync(db, n.NoteType, p, party) : l.Price;
            int? orderLine = l.OrderLineID is > 0 ? l.OrderLineID : null;
            if (i < old.Count)
            {
                var before = Audit.Snapshot("StockNoteLines", old[i]);
                old[i].ProductID = l.ProductID;
                old[i].Quantity = l.Quantity;
                old[i].UnitPrice = price;
                if (n.SalesOrderID is not null)
                {
                    old[i].SalesOrderLineID = orderLine;
                }
                if (n.PurchaseOrderID is not null)
                {
                    old[i].PurchaseOrderLineID = orderLine;
                }
                await db.SaveChangesAsync();
                await AuditEditedAsync(db, user, "EDIT", "StockNoteLines", old[i].StockNoteLineID, old[i], before);
            }
            else
            {
                var x = new StockNoteLines
                {
                    StockNoteID = n.StockNoteID, ProductID = l.ProductID, Quantity = l.Quantity, UnitPrice = price, UnitCost = 0,
                    SalesOrderLineID = n.SalesOrderID is not null ? orderLine : null, PurchaseOrderLineID = n.PurchaseOrderID is not null ? orderLine : null,
                };
                db.StockNoteLines.Add(x);
                await db.SaveChangesAsync();
                await AuditAddedAsync(db, user, "StockNoteLines", x.StockNoteLineID, x);
            }
        }
        foreach (var x in old.Skip(lines.Count))
        {
            var snapshot = Audit.Snapshot("StockNoteLines", x);
            db.StockNoteLines.Remove(x);
            await db.SaveChangesAsync();
            await AuditDeletedAsync(db, user, "STOCK_NOTE_LINE_DELETE", "StockNoteLines", x.StockNoteLineID, snapshot);
        }
    }

    /// <summary>The lines and notes of a draft note (its edit page).</summary>
    public async Task<StockResult> SaveNoteAsync(ActingUser user, int id, string? notes, IReadOnlyList<StockLineInput> lines)
    {
        string msg = await FormProblemAsync(user.EmployeeID, NoteForm, ScreenAction.Edit, "STOCK_NOTES", NoNotesPermission);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var n = await db.StockNotes.FirstOrDefaultAsync(x => x.StockNoteID == id);
        if (n is null || n.Status != "DRAFT")
        {
            return StockResult.Refused("تُعدَّل أسطر المسودة فقط.");
        }
        msg = await NoteLinesProblemAsync(db, lines);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var before = Audit.Snapshot("StockNotes", n);
        n.Notes = SalesService.Clip(notes, 255);
        await db.SaveChangesAsync();
        await AuditEditedAsync(db, user, "EDIT", "StockNotes", id, n, before);
        await ReplaceNoteLinesAsync(db, user, n, lines);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", id, n.NoteNumber);
    }

    private static readonly string[] OpenSalesOrder = ["APPROVED", "PREPARING", "PARTIAL"];
    private static readonly string[] OpenPurchaseOrder = ["APPROVED", "PARTIAL"];

    /// <summary>qryOrderLineNotes / qryPurchaseOrderLineNotes: what posted notes delivered (or received) and invoiced of each
    /// order line.</summary>
    private static async Task<Dictionary<int, (decimal Note, decimal Invoiced)>> OrderLineNotesAsync(RetailDbContext db, bool purchase, List<int> lineIds)
    {
        var posted = db.StockNoteLines.Join(db.StockNotes.Where(n => n.Status != "DRAFT"), nl => nl.StockNoteID, n => n.StockNoteID,
                                            (nl, n) => new { nl.SalesOrderLineID, nl.PurchaseOrderLineID, nl.Quantity, n.Status });
        var rows = purchase
            ? await posted.Where(x => x.PurchaseOrderLineID != null && lineIds.Contains(x.PurchaseOrderLineID.Value))
                          .Select(x => new { Line = x.PurchaseOrderLineID!.Value, x.Quantity, x.Status }).ToListAsync()
            : await posted.Where(x => x.SalesOrderLineID != null && lineIds.Contains(x.SalesOrderLineID.Value))
                          .Select(x => new { Line = x.SalesOrderLineID!.Value, x.Quantity, x.Status }).ToListAsync();
        return rows.GroupBy(r => r.Line).ToDictionary(g => g.Key, g => (g.Sum(r => r.Quantity), g.Where(r => r.Status == "INVOICED").Sum(r => r.Quantity)));
    }

    /// <summary>modSalesOrders.OrderNoteProblem / modPurchaseOrders.PurchaseOrderNoteProblem: before a note of an order is posted,
    /// the order is open, the note is for its party and warehouse, each line is the product of its order line and not more than
    /// what is left of it.</summary>
    private static async Task<string> OrderNoteProblemAsync(RetailDbContext db, StockNotes n, bool purchase)
    {
        int orderId = (purchase ? n.PurchaseOrderID : n.SalesOrderID) ?? 0;
        if (orderId == 0)
        {
            return "";
        }
        int party, warehouse;
        if (purchase)
        {
            var o = await db.PurchaseOrders.AsNoTracking().FirstOrDefaultAsync(x => x.PurchaseOrderID == orderId);
            if (o is null || !OpenPurchaseOrder.Contains(o.Status))
            {
                return "أمر الشراء لهذا الإذن ليس مفتوحًا للاستلام (مستلم أو ملغى).";
            }
            (party, warehouse) = (o.SupplierID, o.WarehouseID);
            if ((n.SupplierID ?? 0) != party || n.WarehouseID != warehouse)
            {
                return "الإذن ليس لمورد أمر الشراء ومخزنه.";
            }
        }
        else
        {
            var o = await db.SalesOrders.AsNoTracking().FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
            if (o is null || !OpenSalesOrder.Contains(o.Status))
            {
                return "طلبية هذا الإذن ليست مفتوحة للتسليم (مُسلَّمة أو ملغاة).";
            }
            (party, warehouse) = (o.CustomerID, o.WarehouseID);
            if ((n.CustomerID ?? 0) != party || n.WarehouseID != warehouse)
            {
                return "الإذن ليس لعميل الطلبية ومخزنها.";
            }
        }
        var noteLines = (await db.StockNoteLines.AsNoTracking().Where(x => x.StockNoteID == n.StockNoteID).ToListAsync())
            .Select(x => new { Line = purchase ? x.PurchaseOrderLineID : x.SalesOrderLineID, x.ProductID, x.Quantity })
            .Where(x => x.Line is not null).GroupBy(x => (x.Line!.Value, x.ProductID))
            .OrderBy(g => g.Key.Value).ThenBy(g => g.Key.ProductID).ToList();
        var lineIds = noteLines.Select(g => g.Key.Value).Distinct().ToList();
        var done = await OrderLineNotesAsync(db, purchase, lineIds);
        foreach (var g in noteLines)
        {
            int lineId = g.Key.Value;
            (int Order, int Product, decimal Qty)? ln = null;
            if (purchase)
            {
                var x = await db.PurchaseOrderLines.AsNoTracking().FirstOrDefaultAsync(x => x.PurchaseOrderLineID == lineId);
                ln = x is null ? null : (x.PurchaseOrderID, x.ProductID, x.Quantity);
            }
            else
            {
                var x = await db.SalesOrderLines.AsNoTracking().FirstOrDefaultAsync(x => x.SalesOrderLineID == lineId);
                ln = x is null ? null : (x.SalesOrderID, x.ProductID, x.Quantity);
            }
            if (ln is null)
            {
                return purchase ? "سطر في الإذن لا يطابق سطرًا في أمر الشراء." : "سطر في الإذن لا يطابق سطرًا في الطلبية.";
            }
            if (ln.Value.Order != orderId || ln.Value.Product != g.Key.ProductID)
            {
                return purchase ? "سطر في الإذن لا يطابق صنف سطره في أمر الشراء." : "سطر في الإذن لا يطابق صنف سطره في الطلبية.";
            }
            decimal delivered = done.TryGetValue(lineId, out var d) ? d.Note : 0;
            decimal remaining = ln.Value.Qty > delivered ? ln.Value.Qty - delivered : 0;
            decimal lineQty = g.Sum(x => x.Quantity);
            if (lineQty > remaining)
            {
                string name = await db.Products.Where(p => p.ProductID == g.Key.ProductID).Select(p => p.ProductName).FirstOrDefaultAsync() ?? "";
                return (purchase ? "الكمية في الإذن أكبر من الباقي في أمر الشراء: " : "الكمية في الإذن أكبر من الباقي في الطلبية: ") + name + ": الباقي " + InvoiceCalculator.Plain(remaining);
            }
        }
        return "";
    }

    /// <summary>modPurchaseOrders.PurchaseOrderStatusFor (and the same decision of SyncSalesOrder once something was delivered).</summary>
    public static string PurchaseOrderStatusFor(decimal received, decimal invoiced, decimal remaining) =>
        received == 0 ? "APPROVED" : remaining > 0 ? "PARTIAL" : invoiced >= received ? "INVOICED" : "RECEIVED";

    /// <summary>modSalesOrders.SyncSalesOrder / modPurchaseOrders.SyncPurchaseOrder, inside the transaction that posted or unposted a
    /// note of the order: its status follows its notes. A draft, cancelled or closed order keeps its status.</summary>
    private static async Task SyncOrderAsync(RetailDbContext db, StockNotes n)
    {
        if (n.SalesOrderID is { } so)
        {
            var o = await db.SalesOrders.FirstOrDefaultAsync(x => x.SalesOrderID == so);
            if (o is not null && (OpenSalesOrder.Contains(o.Status) || o.Status == "DELIVERED" || o.Status == "INVOICED"))
            {
                var lines = await db.SalesOrderLines.AsNoTracking().Where(x => x.SalesOrderID == so).ToListAsync();
                var done = await OrderLineNotesAsync(db, false, lines.Select(l => l.SalesOrderLineID).ToList());
                decimal delivered = done.Values.Sum(v => v.Note), invoiced = done.Values.Sum(v => v.Invoiced);
                decimal remaining = lines.Sum(l => Math.Max(0, l.Quantity - (done.TryGetValue(l.SalesOrderLineID, out var d) ? d.Note : 0)));
                string status = delivered == 0 ? (o.PreparedAt is not null ? "PREPARING" : "APPROVED")
                              : remaining > 0 ? "PARTIAL" : invoiced >= delivered ? "INVOICED" : "DELIVERED";
                if (status != o.Status)
                {
                    o.Status = status;
                    await db.SaveChangesAsync();
                }
            }
        }
        if (n.PurchaseOrderID is { } po)
        {
            var o = await db.PurchaseOrders.FirstOrDefaultAsync(x => x.PurchaseOrderID == po);
            if (o is not null && (OpenPurchaseOrder.Contains(o.Status) || o.Status == "RECEIVED" || o.Status == "INVOICED"))
            {
                var lines = await db.PurchaseOrderLines.AsNoTracking().Where(x => x.PurchaseOrderID == po).ToListAsync();
                var done = await OrderLineNotesAsync(db, true, lines.Select(l => l.PurchaseOrderLineID).ToList());
                decimal received = done.Values.Sum(v => v.Note), invoiced = done.Values.Sum(v => v.Invoiced);
                decimal remaining = lines.Sum(l => Math.Max(0, l.Quantity - (done.TryGetValue(l.PurchaseOrderLineID, out var d) ? d.Note : 0)));
                string status = PurchaseOrderStatusFor(received, invoiced, remaining);
                if (status != o.Status)
                {
                    o.Status = status;
                    await db.SaveChangesAsync();
                }
            }
        }
    }

    /// <summary>modStockNotes.PostStockNote: a delivery leaves the warehouse at the average cost; a receipt enters it at its purchase
    /// price (without VAT), which updates the average cost; the order of the note follows.</summary>
    public async Task<StockResult> PostNoteAsync(ActingUser user, int id, bool confirmStock = false)
    {
        string msg = await FormProblemAsync(user.EmployeeID, NoteForm, ScreenAction.Edit, "STOCK_NOTES", NoNotesPermission);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var n = await db.StockNotes.FirstOrDefaultAsync(x => x.StockNoteID == id);
        if (n is null || n.Status != "DRAFT")
        {
            return StockResult.Refused("الإذن غير موجود أو تم ترحيله.");
        }
        var settings = await SettingsReader.ReadAsync(db);
        int party = (n.NoteType == "DELIVERY" ? n.CustomerID : n.SupplierID) ?? 0;
        int orderId = n.SalesOrderID ?? 0;
        msg = await PurchaseService.WarehouseProblemAsync(db, n.WarehouseID);
        if (msg.Length == 0 && !await NotePartyIsActiveAsync(db, n.NoteType, party))
        {
            msg = n.NoteType == "RECEIPT" ? "المورد غير موجود أو غير نشط." : "العميل غير موجود أو غير نشط.";
        }
        if (msg.Length == 0)
        {
            msg = StockService.ClosedPeriodProblem(DateTime.Today, settings.ClosedThrough);
        }
        var lines = await db.StockNoteLines.Where(x => x.StockNoteID == id).OrderBy(x => x.StockNoteLineID).ToListAsync();
        if (msg.Length == 0)
        {
            foreach (var l in lines)
            {
                if (msg.Length == 0)
                {
                    msg = NoteLineProblem(await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == l.ProductID), l.Quantity, l.UnitPrice);
                }
            }
            if (msg.Length == 0 && lines.Count == 0)
            {
                msg = "أضف الأصناف وكمياتها أولًا.";
            }
        }
        if (msg.Length == 0 && orderId > 0)
        {
            msg = await OrderNoteProblemAsync(db, n, false);
        }
        if (msg.Length == 0)
        {
            msg = await OrderNoteProblemAsync(db, n, true);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        const string operation = "إذن التسليم";
        (SaveStatus Status, string Message, string ShortList) stock = (SaveStatus.Saved, "", "");
        if (n.NoteType == "DELIVERY")
        {
            stock = await CheckStockAsync(db, settings, user, lines.Select(l => (l.ProductID, l.Quantity)), n.WarehouseID, operation, orderId);
            if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
            {
                return new StockResult(stock.Status, stock.Message);
            }
        }
        string partyName = n.NoteType == "RECEIPT"
            ? await db.Suppliers.Where(s => s.SupplierID == party).Select(s => s.SupplierName).FirstOrDefaultAsync() ?? ""
            : await db.Customers.Where(c => c.CustomerID == party).Select(c => c.CustomerName).FirstOrDefaultAsync() ?? "";
        await using var tx = await db.Database.BeginTransactionAsync();
        LogNegative(db, user, stock, operation);
        foreach (var l in lines)
        {
            decimal cost = n.NoteType == "DELIVERY"
                ? await db.Products.Where(p => p.ProductID == l.ProductID).Select(p => p.AverageCost).FirstOrDefaultAsync()
                : l.UnitPrice;
            l.UnitCost = cost;
            await db.SaveChangesAsync();
            if (n.NoteType == "DELIVERY")
            {
                await SalesService.ApplyStockMovementAsync(db, user, l.ProductID, -l.Quantity, TtDeliveryNote, cost, "STOCK_NOTE", id, n.NoteNumber,
                                                           n.WarehouseID, notes: partyName);
            }
            else
            {
                await SalesService.ApplyStockMovementAsync(db, user, l.ProductID, l.Quantity, TtReceiptNote, cost, "STOCK_NOTE", id, n.NoteNumber,
                                                           n.WarehouseID, recalcAverage: true, notes: partyName);
            }
        }
        n.NoteDate = DateTime.Now;
        n.Status = "POSTED";
        await db.SaveChangesAsync();
        await SyncOrderAsync(db, n);
        Audit.LogAction(db, user, "STOCK_NOTE_POST", "StockNotes", n.NoteNumber, n.NoteType + " Warehouse=" + n.WarehouseID);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", id, n.NoteNumber);
    }

    /// <summary>modStockNotes.UnpostStockNote: only before its invoice; the note is a draft again and its order follows.</summary>
    public async Task<StockResult> UnpostNoteAsync(ActingUser user, int id, bool confirmStock = false)
    {
        string msg = await FormProblemAsync(user.EmployeeID, NoteForm, ScreenAction.Edit, "STOCK_NOTES", NoNotesPermission);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var n = await db.StockNotes.FirstOrDefaultAsync(x => x.StockNoteID == id);
        if (n?.Status == "INVOICED")
        {
            return StockResult.Refused("صدرت فاتورة هذا الإذن، فلا يُلغى ترحيله. اعمل مرتجعًا للفاتورة.");
        }
        if (n is null || n.Status != "POSTED")
        {
            return StockResult.Refused("الإذن ليس مُرحَّلًا.");
        }
        var settings = await SettingsReader.ReadAsync(db);
        msg = StockService.ClosedPeriodProblem(n.NoteDate, settings.ClosedThrough);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        const string operation = "إلغاء ترحيل إذن الاستلام";
        (SaveStatus Status, string Message, string ShortList) stock = (SaveStatus.Saved, "", "");
        if (n.NoteType == "RECEIPT")
        {
            var lines = await db.StockNoteLines.AsNoTracking().Where(x => x.StockNoteID == id).Select(x => new { x.ProductID, x.Quantity }).ToListAsync();
            if (lines.Count > 0)
            {
                stock = await CheckStockAsync(db, settings, user, lines.Select(l => (l.ProductID, l.Quantity)), n.WarehouseID, operation);
                if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
                {
                    return new StockResult(stock.Status, stock.Message);
                }
            }
        }
        var before = Audit.Snapshot("StockNotes", n);
        await using var tx = await db.Database.BeginTransactionAsync();
        LogNegative(db, user, stock, operation);
        await TakeBackMovesAsync(db, "STOCK_NOTE", id, n.NoteType == "RECEIPT");
        n.Status = "DRAFT";
        await db.SaveChangesAsync();
        await SyncOrderAsync(db, n);
        await tx.CommitAsync();
        await AuditEditedAsync(db, user, "STOCK_NOTE_UNPOST", "StockNotes", id, n, before);
        return new StockResult(SaveStatus.Saved, "", id, n.NoteNumber);
    }

    /// <summary>modStockNotes.DeleteStockNote: a draft only; its lines go with it.</summary>
    public async Task<StockResult> DeleteNoteAsync(ActingUser user, int id)
    {
        string msg = await FormProblemAsync(user.EmployeeID, NoteForm, ScreenAction.Delete, "STOCK_NOTES", NoNotesPermission);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var n = await db.StockNotes.FirstOrDefaultAsync(x => x.StockNoteID == id);
        if (n is null || n.Status != "DRAFT")
        {
            return StockResult.Refused("تُحذف المسودة فقط. ألغِ ترحيل الإذن أولًا.");
        }
        var snapshot = Audit.Snapshot("StockNotes", n);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.StockNoteLines.RemoveRange(await db.StockNoteLines.Where(x => x.StockNoteID == id).ToListAsync());
        db.StockNotes.Remove(n);
        await db.SaveChangesAsync();
        await AuditDeletedAsync(db, user, "STOCK_NOTE_DELETE", "StockNotes", id, snapshot);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", id, n.NoteNumber);
    }

    // ================================================================== the edit page of a voucher or note

    /// <summary>The parties a voucher or note may name: the active stock parties of a voucher, the active customers of a delivery
    /// note, the active suppliers of a receipt note (StockPartyRows / NotePartyRows).</summary>
    public async Task<List<(int Id, string Name)>> PartiesAsync(string kind, string type, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (kind == "doc")
        {
            return (await db.StockParties.AsNoTracking().Where(p => p.IsActive).ToListAsync())
                .Select(p => (p.StockPartyID, N(p.PartyName, p.PartyNameEn, english))).OrderBy(x => x.Item2).ToList();
        }
        if (type == "RECEIPT")
        {
            return (await db.Suppliers.AsNoTracking().Where(p => p.IsActive).ToListAsync())
                .Select(p => (p.SupplierID, N(p.SupplierName, p.SupplierNameEn, english))).OrderBy(x => x.Item2).ToList();
        }
        return (await db.Customers.AsNoTracking().Where(p => p.IsActive).ToListAsync())
            .Select(p => (p.CustomerID, N(p.CustomerName, p.CustomerNameEn, english))).OrderBy(x => x.Item2).ToList();
    }

    /// <summary>A voucher (kind "doc") or note ("note") with its lines, for its edit page; null = none.</summary>
    public async Task<StockVoucherView?> VoucherAsync(string kind, int id, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        List<(int LineID, int ProductID, decimal Qty, decimal Price, int? OrderLine)> lines;
        int warehouse, party;
        string number, type, status, partyName;
        string? notes, order = null;
        if (kind == "doc")
        {
            var d = await db.StockDocuments.AsNoTracking().FirstOrDefaultAsync(x => x.StockDocumentID == id);
            if (d is null)
            {
                return null;
            }
            (number, type, status, warehouse, party, notes) = (d.DocNumber, d.DocType, d.Status, d.WarehouseID, d.StockPartyID, d.Notes);
            var p = await db.StockParties.AsNoTracking().FirstOrDefaultAsync(x => x.StockPartyID == party);
            partyName = p is null ? "" : N(p.PartyName, p.PartyNameEn, english);
            lines = (await db.StockDocumentLines.AsNoTracking().Where(x => x.StockDocumentID == id).OrderBy(x => x.StockDocumentLineID).ToListAsync())
                .Select(x => (x.StockDocumentLineID, x.ProductID, x.Quantity, x.UnitCost, (int?)null)).ToList();
        }
        else
        {
            var n = await db.StockNotes.AsNoTracking().FirstOrDefaultAsync(x => x.StockNoteID == id);
            if (n is null)
            {
                return null;
            }
            (number, type, status, warehouse, notes) = (n.NoteNumber, n.NoteType, n.Status, n.WarehouseID, n.Notes);
            party = (n.NoteType == "DELIVERY" ? n.CustomerID : n.SupplierID) ?? 0;
            if (n.NoteType == "DELIVERY")
            {
                var c = await db.Customers.AsNoTracking().FirstOrDefaultAsync(x => x.CustomerID == party);
                partyName = c is null ? "" : N(c.CustomerName, c.CustomerNameEn, english);
            }
            else
            {
                var s = await db.Suppliers.AsNoTracking().FirstOrDefaultAsync(x => x.SupplierID == party);
                partyName = s is null ? "" : N(s.SupplierName, s.SupplierNameEn, english);
            }
            if (n.SalesOrderID is { } so)
            {
                order = await db.SalesOrders.Where(o => o.SalesOrderID == so).Select(o => o.OrderNumber).FirstOrDefaultAsync();
            }
            else if (n.PurchaseOrderID is { } po)
            {
                order = await db.PurchaseOrders.Where(o => o.PurchaseOrderID == po).Select(o => o.OrderNumber).FirstOrDefaultAsync();
            }
            lines = (await db.StockNoteLines.AsNoTracking().Where(x => x.StockNoteID == id).OrderBy(x => x.StockNoteLineID).ToListAsync())
                .Select(x => (x.StockNoteLineID, x.ProductID, x.Quantity, x.UnitPrice, x.SalesOrderLineID ?? x.PurchaseOrderLineID)).ToList();
        }
        var w = await db.Warehouses.AsNoTracking().FirstOrDefaultAsync(x => x.WarehouseID == warehouse);
        var ids = lines.Select(l => l.ProductID).Distinct().ToList();
        var products = await db.Products.AsNoTracking().Where(p => ids.Contains(p.ProductID)).ToDictionaryAsync(p => p.ProductID);
        var views = new List<StockLineView>();
        foreach (var l in lines)
        {
            var p = products.GetValueOrDefault(l.ProductID);
            views.Add(new StockLineView(l.LineID, l.ProductID, p?.ProductCode ?? "", p is null ? "" : N(p.ProductName, p.ProductNameEn, english),
                                        l.Qty, l.Price, await SalesService.AvailableQtyAsync(db, l.ProductID, warehouse), l.OrderLine));
        }
        return new StockVoucherView(id, number, type, status, warehouse, w is null ? "" : N(w.WarehouseName, w.WarehouseNameEn, english), party,
                                    partyName, notes, order, views);
    }

    // ================================================================== the stock count (modPurchases, modPurchaseScreens)

    private const string NoCountPermission = "لا تملك صلاحية الجرد.";

    /// <summary>modPurchases.CreateStockCount: the count of one warehouse (0 = the user's), its lines from the stock of that
    /// warehouse; one open count per warehouse. NewStockCount checks the ADD action of the screen first.</summary>
    public async Task<StockResult> CreateCountAsync(ActingUser user, int warehouseId, int? categoryId, string? notes)
    {
        string msg = await FormProblemAsync(user.EmployeeID, CountForm, ScreenAction.Add, "STOCK_COUNT", NoCountPermission);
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
        string? open = await db.StockCounts.Where(c => c.Status == "OPEN" && c.WarehouseID == warehouseId).Select(c => c.CountNumber).FirstOrDefaultAsync();
        if (open is not null)
        {
            return StockResult.Refused("يوجد جرد مفتوح لهذا المخزن (" + open + "). رحّله أو ألغه قبل بدء جرد جديد له.");
        }
        var scope = db.Products.AsNoTracking().Where(p => p.IsActive && p.TrackStock && (categoryId == null || p.CategoryID == categoryId));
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
                StockCountID = c.StockCountID, ProductID = p.ProductID, SystemQuantity = await SalesService.AvailableQtyAsync(db, p.ProductID, warehouseId),
                ActualQuantity = null, Difference = 0, UnitCost = p.AverageCost, DifferenceValue = 0,
            });
        }
        Audit.LogAction(db, user, "STOCK_COUNT_OPEN", "StockCounts", c.CountNumber);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", c.StockCountID, c.CountNumber);
    }

    /// <summary>A count with its lines (ordered by product name, ShowStockCount), only the differences when asked.</summary>
    public async Task<CountView?> CountAsync(int id, bool english, bool differencesOnly = false)
    {
        await using var db = await factory.CreateDbContextAsync();
        var c = await db.StockCounts.AsNoTracking().FirstOrDefaultAsync(x => x.StockCountID == id);
        if (c is null)
        {
            return null;
        }
        var w = await db.Warehouses.AsNoTracking().FirstOrDefaultAsync(x => x.WarehouseID == c.WarehouseID);
        var g = c.CategoryID is { } cat ? await db.Categories.AsNoTracking().FirstOrDefaultAsync(x => x.CategoryID == cat) : null;
        var rows = await (from d in db.StockCountDetails.AsNoTracking()
                          join p in db.Products on d.ProductID equals p.ProductID
                          where d.StockCountID == id
                          select new { d, p.ProductCode, p.Barcode, p.ProductName, p.ProductNameEn }).ToListAsync();
        var all = rows.Select(r => new CountLineView(r.d.StockCountDetailID, r.d.ProductID, r.ProductCode, r.Barcode, N(r.ProductName, r.ProductNameEn, english),
                                                     r.d.SystemQuantity, r.d.ActualQuantity, r.d.Difference, r.d.UnitCost, r.d.DifferenceValue))
                      .OrderBy(l => l.ProductName, StringComparer.Ordinal).ToList();
        var shown = differencesOnly ? all.Where(l => l.ActualQuantity is not null && l.Difference != 0).ToList() : all;
        return new CountView(id, c.CountNumber, c.CountDate, c.Status, c.WarehouseID, w is null ? "" : N(w.WarehouseName, w.WarehouseNameEn, english),
                             g is null ? null : N(g.CategoryName, g.CategoryNameEn, english), c.PostedAt, c.Notes, shown,
                             all.Count(l => l.ActualQuantity is not null), -all.Where(l => l.DifferenceValue < 0).Sum(l => l.DifferenceValue),
                             all.Where(l => l.DifferenceValue > 0).Sum(l => l.DifferenceValue));
    }

    private async Task<(StockCounts? Count, string Problem)> OpenCountAsync(RetailDbContext db, ActingUser user, int countId)
    {
        string msg = await FormProblemAsync(user.EmployeeID, CountForm, null, "STOCK_COUNT", NoCountPermission);
        if (msg.Length > 0)
        {
            return (null, msg);
        }
        var c = await db.StockCounts.FirstOrDefaultAsync(x => x.StockCountID == countId);
        return c is null || c.Status != "OPEN" ? (null, "اختر جردًا مفتوحًا أولًا.") : (c, "");
    }

    private static void SetDifference(StockCountDetails d)
    {
        decimal diff = d.ActualQuantity is { } a ? a - d.SystemQuantity : 0;
        d.Difference = diff;
        d.DifferenceValue = MoneyMath.RoundMoney(diff * d.UnitCost);
    }

    /// <summary>modPurchaseScreens.CountLineChanged: the counted quantity of a line (null = not counted).</summary>
    public async Task<StockResult> SetActualAsync(ActingUser user, int detailId, decimal? actual)
    {
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.StockCountDetails.FirstOrDefaultAsync(x => x.StockCountDetailID == detailId);
        var (c, msg) = await OpenCountAsync(db, user, d?.StockCountID ?? 0);
        if (c is null || d is null)
        {
            return StockResult.Refused(msg);
        }
        if (actual < 0)
        {
            return StockResult.Refused("الكمية الفعلية لا يمكن أن تكون سالبة.");
        }
        d.ActualQuantity = actual;
        SetDifference(d);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", c.StockCountID, c.CountNumber);
    }

    /// <summary>modPurchaseScreens.SplitQtyPrefix: "3*6281234567890" = 3 of that code; a quantity of 0 or less is 1.</summary>
    public static (string Code, decimal Qty) SplitQtyPrefix(string code)
    {
        decimal qty = 1;
        int p = code.IndexOf('*');
        if (p > 0)
        {
            if (decimal.TryParse(code[..p], System.Globalization.NumberStyles.Number, System.Globalization.CultureInfo.InvariantCulture, out var n))
            {
                qty = n;
            }
            code = code[(p + 1)..];
        }
        return (code, qty <= 0 ? 1 : qty);
    }

    /// <summary>modPurchaseScreens.CountScanCode: each scan adds 1 (or n with "n*code") to the counted quantity of the product of
    /// that barcode or code. The id of the line is returned in Id.</summary>
    public async Task<StockResult> ScanAsync(ActingUser user, int countId, string text)
    {
        await using var db = await factory.CreateDbContextAsync();
        var (c, msg) = await OpenCountAsync(db, user, countId);
        if (c is null)
        {
            return StockResult.Refused(msg);
        }
        var (code, qty) = SplitQtyPrefix((text ?? "").Trim());
        var d = await (from x in db.StockCountDetails
                       join p in db.Products on x.ProductID equals p.ProductID
                       where x.StockCountID == countId && (p.Barcode == code || p.ProductCode == code)
                       orderby x.StockCountDetailID
                       select x).FirstOrDefaultAsync();
        if (d is null)
        {
            return StockResult.Refused(await db.Products.AnyAsync(p => p.Barcode == code || p.ProductCode == code)
                ? "المنتج موجود لكنه ليس ضمن هذا الجرد (تصنيف آخر أو غير نشط)."
                : "لم يتم العثور على منتج بالباركود أو الكود: " + code);
        }
        d.ActualQuantity = (d.ActualQuantity ?? 0) + qty;
        SetDifference(d);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", d.StockCountDetailID, c.CountNumber);
    }

    /// <summary>modPurchaseScreens.CountRefreshSystem: the recorded quantities and costs become the stock of the counted warehouse
    /// now (sales made while counting), and the differences are computed again. Posting does the same.</summary>
    public async Task<StockResult> RefreshCountAsync(ActingUser user, int countId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var (c, msg) = await OpenCountAsync(db, user, countId);
        if (c is null)
        {
            return StockResult.Refused(msg);
        }
        foreach (var d in await db.StockCountDetails.Where(x => x.StockCountID == countId).ToListAsync())
        {
            d.SystemQuantity = await SalesService.AvailableQtyAsync(db, d.ProductID, c.WarehouseID);
            d.UnitCost = await db.Products.Where(p => p.ProductID == d.ProductID).Select(p => p.AverageCost).FirstAsync();
            SetDifference(d);
        }
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", countId, c.CountNumber);
    }

    /// <summary>modPurchases.PostStockCount (PostCountScreen checks the ADD action first): the differences against the stock of the
    /// counted warehouse at posting time become adjustment moves (type 7) at the average cost; an uncounted line stays as it is
    /// unless uncountedAsZero. The message is that of PostCountScreen (the adjustments and the net value).</summary>
    public async Task<StockResult> PostCountAsync(ActingUser user, int countId, bool uncountedAsZero = false)
    {
        string msg = await FormProblemAsync(user.EmployeeID, CountForm, ScreenAction.Add, "STOCK_COUNT", NoCountPermission);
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
            decimal system = await SalesService.AvailableQtyAsync(db, d.ProductID, c.WarehouseID);
            decimal actual = d.ActualQuantity is null && !uncountedAsZero ? system : d.ActualQuantity ?? 0;
            decimal diff = actual - system;
            d.SystemQuantity = system;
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
                await SalesService.ApplyStockMovementAsync(db, user, d.ProductID, diff, TtAdjustment, cost, "STOCK_COUNT", countId, c.CountNumber,
                                                           c.WarehouseID);
                adjusted++;
                net += MoneyMath.RoundMoney(diff * cost);
            }
        }
        c.Status = "POSTED";
        c.PostedAt = DateTime.Now;
        c.PostedByID = user.EmployeeID;
        Audit.LogAction(db, user, "STOCK_COUNT_POST", "StockCounts", c.CountNumber,
                        "Lines=" + adjusted + " Value=" + net.ToString("0.####", System.Globalization.CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "تم ترحيل الجرد: " + adjusted + " تسوية، صافي قيمة الفروقات " +
                                                 net.ToString("#,##0.00", System.Globalization.CultureInfo.InvariantCulture), countId, c.CountNumber);
    }

    /// <summary>modPurchases.CancelStockCount: no quantity changes.</summary>
    public async Task<StockResult> CancelCountAsync(ActingUser user, int countId)
    {
        string msg = await FormProblemAsync(user.EmployeeID, CountForm, null, "STOCK_COUNT", NoCountPermission);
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

    /// <summary>The categories a count may be limited to.</summary>
    public async Task<List<(int Id, string Name)>> CategoriesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Categories.AsNoTracking().Where(c => c.IsActive).ToListAsync())
            .Select(c => (c.CategoryID, N(c.CategoryName, c.CategoryNameEn, english))).OrderBy(x => x.Item2).ToList();
    }

    // ================================================================== manual stock moves (modPurchases.PostManualStock)

    /// <summary>modPurchases.PostManualStock: an opening balance (8, once before any move of the product in the warehouse), a stock in
    /// (5, at the typed cost, which updates the average) or a stock out (6, at the average cost) with its reason; warehouse 0 = the
    /// user's. The number of the move (ADJ-) is returned.</summary>
    public async Task<StockResult> PostManualStockAsync(ActingUser user, int productId, int typeId, decimal qty, decimal? unitCost, string? notes,
                                                        int warehouseId = 0, bool confirmStock = false)
    {
        string msg = await permissions.OpenProblemAsync(user.EmployeeID, InventoryForm);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "INVENTORY_ADJUST"))
        {
            return StockResult.Refused("لا تملك صلاحية تعديل المخزون يدويًا.");
        }
        await using var db = await factory.CreateDbContextAsync();
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == productId);
        if (p is null)
        {
            return StockResult.Refused("اختر المنتج.");
        }
        if (!p.TrackStock)
        {
            return StockResult.Refused("هذا الصنف لا يتابع المخزون (يُحضَّر عند الطلب)، فلا تُسجَّل له حركات مخزون.");
        }
        if (qty <= 0)
        {
            return StockResult.Refused("الكمية يجب أن تكون أكبر من صفر.");
        }
        if (warehouseId == 0)
        {
            warehouseId = user.RepDay?.WarehouseID ?? await RepService.UserWarehouseAsync(db, user.EmployeeID);
        }
        msg = await PurchaseService.WarehouseProblemAsync(db, warehouseId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        decimal cost = unitCost ?? p.AverageCost;
        if (cost < 0)
        {
            return StockResult.Refused("التكلفة لا يمكن أن تكون سالبة.");
        }
        var settings = await SettingsReader.ReadAsync(db);
        (SaveStatus Status, string Message, string ShortList) stock = (SaveStatus.Saved, "", "");
        const string operation = "خصم المخزون";
        switch (typeId)
        {
            case TtOpening:
                if (await db.InventoryTransactions.AnyAsync(t => t.ProductID == productId && t.WarehouseID == warehouseId))
                {
                    msg = "الرصيد الافتتاحي يُسجَّل مرة واحدة قبل أي حركة على المنتج في المخزن.\n" +
                          "لتصحيح الكمية الآن استخدم الجرد أو الإضافة/الخصم.";
                }
                break;
            case TtStockIn or TtStockOut:
                if (string.IsNullOrWhiteSpace(notes))
                {
                    msg = "اكتب سبب الحركة في الملاحظات (مثال: تالف، هدية من المورد).";
                }
                if (msg.Length == 0 && typeId == TtStockOut)
                {
                    cost = p.AverageCost;                                     // goods leave at the average cost
                    stock = await CheckStockAsync(db, settings, user, [(productId, qty)], warehouseId, operation);
                    if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
                    {
                        return new StockResult(stock.Status, stock.Message);
                    }
                }
                break;
            default:
                msg = "نوع الحركة غير متاح للإدخال اليدوي.";
                break;
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        LogNegative(db, user, stock, operation);
        string number = await NumberSequences.NextNumberAsync(db, "STOCK_ADJUST");
        string? reason = SalesService.Clip(notes, 255);
        if (typeId == TtStockOut)
        {
            await SalesService.ApplyStockMovementAsync(db, user, productId, -qty, TtStockOut, cost, "MANUAL", 0, number, warehouseId, notes: reason);
        }
        else
        {
            await SalesService.ApplyStockMovementAsync(db, user, productId, qty, typeId, cost, "MANUAL", 0, number, warehouseId, recalcAverage: true,
                                                       notes: reason);
        }
        Audit.LogAction(db, user, "STOCK_MANUAL", "InventoryTransactions", number,
                        "Product=" + productId + " Type=" + typeId + " Qty=" + InvoiceCalculator.Plain(qty) + " Cost=" + InvoiceCalculator.Plain(cost));
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", 0, number);
    }
}
