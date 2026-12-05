using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Domain.Sales;

namespace RetailStore.Data.Services;

/// <summary>A line of a note: StockNoteLineID = an existing line (it keeps its order line), null = a new one; UnitPrice 0 =
/// the price it starts with (NoteDefaultPrice, the customer's price list for a delivery).</summary>
public sealed record StockNoteLineInput(int? StockNoteLineID, int ProductID, decimal Quantity, decimal UnitPrice);

/// <summary>A new draft note (modStockNotes.CreateStockNote): DELIVERY to a customer or RECEIPT from a supplier.</summary>
public sealed record StockNoteRequest(string NoteType, int WarehouseID, int PartyID, string? Notes, IReadOnlyList<StockNoteLineInput> Lines);

/// <summary>How the invoice of a note is paid (frmStockNote: cboPayType, txtSupplierRef and chkVat of a receipt note).</summary>
public sealed record NoteInvoiceRequest(string PaymentType, string? SupplierInvoiceNo, bool ChargeVat = true);

public sealed record StockNoteLineView(int StockNoteLineID, int ProductID, string ProductCode, string ProductName, string UnitName,
                                       decimal Quantity, decimal UnitPrice, decimal UnitCost, decimal Value, decimal Available,
                                       bool FromOrder);

public sealed record StockNoteView(int StockNoteID, string NoteNumber, string NoteType, DateTime NoteDate, int WarehouseID, string WarehouseName,
                                   int PartyID, string PartyName, string Status, string EmployeeName, string? Notes, decimal NoteValue,
                                   string? OrderNumber, string? PurchaseOrderNumber, int? InvoiceID, string? InvoiceNumber,
                                   List<StockNoteLineView> Lines, int? SalesOrderID = null, int? PurchaseOrderID = null);

public sealed record StockNoteRow(int StockNoteID, string NoteNumber, string NoteType, DateTime NoteDate, string PartyName, string WarehouseName,
                                  string Status, int LineCount, decimal NoteValue, string? InvoiceNumber);

/// <summary>The delivery and receipt notes (modStockNotes, docs/61) on the web (plan 8, batch 8C-2, docs/93): the same checks,
/// their order and their Arabic messages, the same rows. A note made from a customer order or a purchase order (docs/62, docs/74)
/// is checked against its order (OrderNoteProblem / PurchaseOrderNoteProblem) and the order follows its notes
/// (SyncSalesOrder / SyncPurchaseOrder). The invoice of a note goes through SalesService.PostSaleAsync /
/// PurchaseService.PostPurchaseAsync with its StockNoteID, as InvoiceStockNote calls PostSaleFromCart / PostPurchaseFromCart.
/// The journal is left to SyncJournal.</summary>
public sealed class StockNoteService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string NoteForm = "frmStockNote";
    public const int TtDeliveryNote = 13;
    public const int TtReceiptNote = 14;

    private SalesService Sales => new(factory, permissions);
    private PurchaseService Purchases => new(factory, permissions);

    private static string Name(string arabic, string? english, bool inEnglish) => SalesService.Name(arabic, english, inEnglish);

    private async Task<string> SyncJournalAsync(ActingUser user) => journal is null ? "" : (await journal.SyncAsync(user)).Message;

    private const string NoPermission = "ليست لديك صلاحية أذونات التسليم والاستلام.";

    private async Task<string> PermissionAsync(int employeeId)
    {
        string open = await permissions.OpenProblemAsync(employeeId, NoteForm);
        if (open.Length > 0)
        {
            return open;
        }
        return await permissions.HasPermissionAsync(employeeId, "STOCK_NOTES") ? "" : NoPermission;
    }

    /// <summary>modStockNotes.NotePartyIsActive: an active supplier of a receipt note, an active customer of a delivery.</summary>
    internal static Task<bool> PartyIsActiveAsync(RetailDbContext db, string noteType, int partyId) =>
        noteType == "RECEIPT" ? db.Suppliers.AnyAsync(s => s.IsActive && s.SupplierID == partyId)
                              : db.Customers.AnyAsync(c => c.IsActive && c.CustomerID == partyId);

    private static int PartyOf(StockNotes n) => (n.NoteType == "DELIVERY" ? n.CustomerID : n.SupplierID) ?? 0;

    private static async Task<string> PartyNameAsync(RetailDbContext db, StockNotes n, bool english)
    {
        int id = PartyOf(n);
        if (n.NoteType == "RECEIPT")
        {
            var s = await db.Suppliers.AsNoTracking().FirstOrDefaultAsync(x => x.SupplierID == id);
            return s is null ? "" : Name(s.SupplierName, s.SupplierNameEn, english);
        }
        var c = await db.Customers.AsNoTracking().FirstOrDefaultAsync(x => x.CustomerID == id);
        return c is null ? "" : Name(c.CustomerName, c.CustomerNameEn, english);
    }

    /// <summary>modStockNotes.StockNoteLineProblem.</summary>
    private static async Task<string> LineProblemAsync(RetailDbContext db, int productId, decimal qty, decimal unitPrice)
    {
        var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == productId);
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
        return unitPrice < 0 ? "السعر لا يكون سالبًا." : "";
    }

    /// <summary>modStockNotes.NoteDefaultPrice, then (StockNoteLineBeforeUpdate) the customer's price list of a delivery.</summary>
    internal static async Task<decimal> StartPriceAsync(RetailDbContext db, string noteType, int partyId, int productId)
    {
        var p = await db.Products.AsNoTracking().FirstAsync(x => x.ProductID == productId);
        if (noteType == "RECEIPT")
        {
            return p.PurchasePrice > 0 ? p.PurchasePrice : p.AverageCost;
        }
        return await SalesService.CustomerPriceAsync(db, partyId, p, null, p.SellingPrice);
    }

    /// <summary>The price a new line starts with on the page.</summary>
    public async Task<decimal> StartPriceAsync(string noteType, int partyId, int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.Products.AnyAsync(p => p.ProductID == productId) ? await StartPriceAsync(db, noteType, partyId, productId) : 0;
    }

    /// <summary>modStockNotes.CreateStockNote, then its lines (frmStockNoteLines checks each line with StockNoteLineProblem and
    /// gives a price of 0 its starting price).</summary>
    public async Task<StockResult> CreateNoteAsync(ActingUser user, StockNoteRequest req)
    {
        string msg = await PermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        if (req.NoteType != "DELIVERY" && req.NoteType != "RECEIPT")
        {
            msg = "اختر نوع الإذن: تسليم لعميل أو استلام من مورد.";
        }
        else if (!await db.Warehouses.AnyAsync(w => w.IsActive && w.WarehouseID == req.WarehouseID))
        {
            msg = "اختر المخزن.";
        }
        else if (!await PartyIsActiveAsync(db, req.NoteType, req.PartyID))
        {
            msg = req.NoteType == "RECEIPT" ? "اختر المورد." : "اختر العميل.";
        }
        foreach (var l in req.Lines)
        {
            if (msg.Length == 0)
            {
                msg = await LineProblemAsync(db, l.ProductID, l.Quantity, l.UnitPrice);
            }
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var n = new StockNotes
        {
            NoteNumber = await NumberSequences.NextNumberAsync(db, req.NoteType == "DELIVERY" ? "DELIVERY_NOTE" : "RECEIPT_NOTE"),
            NoteType = req.NoteType, NoteDate = DateTime.Now, WarehouseID = req.WarehouseID,
            CustomerID = req.NoteType == "DELIVERY" ? req.PartyID : null, SupplierID = req.NoteType == "RECEIPT" ? req.PartyID : null,
            Status = "DRAFT", EmployeeID = user.EmployeeID, Notes = SalesService.Clip(req.Notes, 255),
        };
        db.StockNotes.Add(n);
        await db.SaveChangesAsync();
        foreach (var l in req.Lines)
        {
            db.StockNoteLines.Add(new StockNoteLines
            {
                StockNoteID = n.StockNoteID, ProductID = l.ProductID, Quantity = l.Quantity,
                UnitPrice = l.UnitPrice == 0 ? await StartPriceAsync(db, n.NoteType, req.PartyID, l.ProductID) : l.UnitPrice,
            });
        }
        Audit.LogAction(db, user, "STOCK_NOTE_NEW", "StockNotes", n.StockNoteID.ToString());
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", n.StockNoteID, n.NoteNumber);
    }

    /// <summary>The lines of a draft (the lines grid of frmStockNote: «تُعدَّل أسطر المسودة فقط», each line checked): a line
    /// kept by its id keeps its order line; a line left out is removed.</summary>
    public async Task<StockResult> SaveNoteLinesAsync(ActingUser user, int noteId, IReadOnlyList<StockNoteLineInput> lines)
    {
        string msg = await PermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var n = await db.StockNotes.FirstOrDefaultAsync(x => x.StockNoteID == noteId);
        if (n is null || n.Status != "DRAFT")
        {
            return StockResult.Refused("تُعدَّل أسطر المسودة فقط.");
        }
        foreach (var l in lines)
        {
            msg = await LineProblemAsync(db, l.ProductID, l.Quantity, l.UnitPrice);
            if (msg.Length > 0)
            {
                return StockResult.Refused(msg);
            }
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var current = await db.StockNoteLines.Where(x => x.StockNoteID == noteId).ToListAsync();
        var kept = lines.Where(l => l.StockNoteLineID is not null).Select(l => l.StockNoteLineID!.Value).ToHashSet();
        db.StockNoteLines.RemoveRange(current.Where(c => !kept.Contains(c.StockNoteLineID)));
        foreach (var l in lines)
        {
            decimal price = l.UnitPrice == 0 ? await StartPriceAsync(db, n.NoteType, PartyOf(n), l.ProductID) : l.UnitPrice;
            var row = current.FirstOrDefault(c => c.StockNoteLineID == l.StockNoteLineID);
            if (row is null)
            {
                db.StockNoteLines.Add(new StockNoteLines { StockNoteID = noteId, ProductID = l.ProductID, Quantity = l.Quantity, UnitPrice = price });
            }
            else
            {
                row.ProductID = l.ProductID;
                row.Quantity = l.Quantity;
                row.UnitPrice = price;
            }
        }
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", noteId, n.NoteNumber);
    }

    /// <summary>modStockNotes.PostStockNote: a delivery leaves the warehouse at the average cost; a receipt enters it at its
    /// purchase price, which updates the average cost. confirmStock = the user answered yes to the question on the stock.</summary>
    public async Task<StockResult> PostNoteAsync(ActingUser user, int noteId, bool confirmStock = false)
    {
        string msg = await PermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var n = await db.StockNotes.FirstOrDefaultAsync(x => x.StockNoteID == noteId);
        if (n is null || n.Status != "DRAFT")
        {
            return StockResult.Refused("الإذن غير موجود أو تم ترحيله.");
        }
        var settings = await SettingsReader.ReadAsync(db);
        int orderId = n.SalesOrderID ?? 0;
        msg = await PurchaseService.WarehouseProblemAsync(db, n.WarehouseID);
        if (msg.Length == 0 && !await PartyIsActiveAsync(db, n.NoteType, PartyOf(n)))
        {
            msg = n.NoteType == "RECEIPT" ? "المورد غير موجود أو غير نشط." : "العميل غير موجود أو غير نشط.";
        }
        if (msg.Length == 0)
        {
            msg = StockService.ClosedPeriodProblem(DateTime.Today, settings.ClosedThrough);
        }
        var lines = await db.StockNoteLines.Where(x => x.StockNoteID == noteId).OrderBy(x => x.StockNoteLineID).ToListAsync();
        if (msg.Length == 0)
        {
            foreach (var l in lines)
            {
                if (msg.Length == 0)
                {
                    msg = await LineProblemAsync(db, l.ProductID, l.Quantity, l.UnitPrice);
                }
            }
            if (msg.Length == 0 && lines.Count == 0)
            {
                msg = "أضف الأصناف وكمياتها أولًا.";
            }
        }
        if (msg.Length == 0 && orderId > 0)
        {
            msg = await OrderNoteProblemAsync(db, n);
        }
        if (msg.Length == 0)
        {
            msg = await PurchaseOrderNoteProblemAsync(db, n);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        string shortList = "", stockMessage = "";
        bool stockSaved = true;
        const string operation = "إذن التسليم";
        if (n.NoteType == "DELIVERY")
        {
            var ids = lines.Select(l => l.ProductID).Distinct().ToList();
            var products = await db.Products.AsNoTracking().Where(p => ids.Contains(p.ProductID)).ToDictionaryAsync(p => p.ProductID);
            var stock = await Sales.CheckStockAsync(db, settings, user.EmployeeID, lines.Select(l => (products[l.ProductID], l.Quantity)).ToList(),
                                                    n.WarehouseID, operation, orderId);
            if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
            {
                return new StockResult(stock.Status, stock.Message);
            }
            shortList = stock.ShortList;
            stockMessage = stock.Message;
            stockSaved = stock.Status == SaveStatus.Saved;
        }
        string partyName = await PartyNameAsync(db, n, false);

        await using var tx = await db.Database.BeginTransactionAsync();
        if (shortList.Length > 0)
        {
            Audit.LogAction(db, user, "NEGATIVE_STOCK", "Products", "",
                            stockSaved ? stockMessage : operation + " - approved by user:" + shortList);
        }
        foreach (var l in lines)
        {
            if (n.NoteType == "DELIVERY")
            {
                decimal cost = await db.Products.Where(p => p.ProductID == l.ProductID).Select(p => p.AverageCost).FirstOrDefaultAsync();
                l.UnitCost = cost;
                await db.SaveChangesAsync();
                await SalesService.ApplyStockMovementAsync(db, user, l.ProductID, -l.Quantity, TtDeliveryNote, cost, "STOCK_NOTE", noteId,
                                                           n.NoteNumber, n.WarehouseID, notes: partyName);
            }
            else
            {
                l.UnitCost = l.UnitPrice;                        // the purchase price without VAT
                await db.SaveChangesAsync();
                await SalesService.ApplyStockMovementAsync(db, user, l.ProductID, l.Quantity, TtReceiptNote, l.UnitPrice, "STOCK_NOTE", noteId,
                                                           n.NoteNumber, n.WarehouseID, recalcAverage: true, notes: partyName);
            }
        }
        n.NoteDate = DateTime.Now;
        n.Status = "POSTED";
        await db.SaveChangesAsync();
        await SyncOrdersAsync(db, n);                            // partly or fully delivered / received
        Audit.LogAction(db, user, "STOCK_NOTE_POST", "StockNotes", n.NoteNumber, n.NoteType + " Warehouse=" + n.WarehouseID);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), noteId, n.NoteNumber);
    }

    /// <summary>modStockNotes.UnpostStockNote: only before its invoice. Its moves are deleted: a delivery gives the goods back, a
    /// receipt takes them out again with the average cost it brought (WeightedAverage of the opposite quantity).</summary>
    public async Task<StockResult> UnpostNoteAsync(ActingUser user, int noteId, bool confirmStock = false)
    {
        string msg = await PermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var n = await db.StockNotes.FirstOrDefaultAsync(x => x.StockNoteID == noteId);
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
        string shortList = "", stockMessage = "";
        bool stockSaved = true;
        const string operation = "إلغاء ترحيل إذن الاستلام";
        if (n.NoteType == "RECEIPT")                             // the received goods leave the warehouse again
        {
            var lines = await db.StockNoteLines.AsNoTracking().Where(x => x.StockNoteID == noteId).ToListAsync();
            if (lines.Count > 0)
            {
                var ids = lines.Select(l => l.ProductID).Distinct().ToList();
                var products = await db.Products.AsNoTracking().Where(p => ids.Contains(p.ProductID)).ToDictionaryAsync(p => p.ProductID);
                var stock = await Sales.CheckStockAsync(db, settings, user.EmployeeID,
                                                        lines.Select(l => (products[l.ProductID], l.Quantity)).ToList(), n.WarehouseID, operation);
                if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
                {
                    return new StockResult(stock.Status, stock.Message);
                }
                shortList = stock.ShortList;
                stockMessage = stock.Message;
                stockSaved = stock.Status == SaveStatus.Saved;
            }
        }
        var before = Audit.Snapshot("StockNotes", n);
        await using var tx = await db.Database.BeginTransactionAsync();
        if (shortList.Length > 0)
        {
            Audit.LogAction(db, user, "NEGATIVE_STOCK", "Products", "",
                            stockSaved ? stockMessage : operation + " - approved by user:" + shortList);
        }
        var moves = await db.InventoryTransactions.Where(x => x.ReferenceType == "STOCK_NOTE" && x.ReferenceID == noteId).ToListAsync();
        foreach (var m in moves)
        {
            var p = await db.Products.FirstAsync(x => x.ProductID == m.ProductID);
            if (n.NoteType == "RECEIPT")
            {
                p.AverageCost = InvoiceCalculator.WeightedAverage(p.CurrentQuantity, p.AverageCost, -m.Quantity, m.UnitCost);
            }
            p.CurrentQuantity -= m.Quantity;
            p.UpdatedAt = DateTime.Now;
        }
        db.InventoryTransactions.RemoveRange(moves);
        n.Status = "DRAFT";
        await db.SaveChangesAsync();
        await SyncOrdersAsync(db, n);                            // reserved / on order again
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        var after = Audit.Snapshot("StockNotes", n);
        var changes = before.Zip(after).Where(x => !Audit.SameValue(x.First.Value, x.Second.Value))
                            .Select(x => new AuditChange(x.First.Field, x.First.Caption, Audit.ValueText(x.First.Value), Audit.ValueText(x.Second.Value)))
                            .ToList();
        await Audit.WriteAsync(db, user, "STOCK_NOTE_UNPOST", "StockNotes", noteId.ToString(),
                               Audit.Label(after.Select(s => (s.Field, s.Value))), changes);
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), noteId, n.NoteNumber);
    }

    /// <summary>modStockNotes.DeleteStockNote: a draft only; its lines go with it.</summary>
    public async Task<StockResult> DeleteNoteAsync(ActingUser user, int noteId)
    {
        string msg = await PermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var n = await db.StockNotes.FirstOrDefaultAsync(x => x.StockNoteID == noteId);
        if (n is null || n.Status != "DRAFT")
        {
            return StockResult.Refused("تُحذف المسودة فقط. ألغِ ترحيل الإذن أولًا.");
        }
        var snapshot = Audit.Snapshot("StockNotes", n);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.StockNoteLines.RemoveRange(await db.StockNoteLines.Where(x => x.StockNoteID == noteId).ToListAsync());
        db.StockNotes.Remove(n);
        await db.SaveChangesAsync();
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList();
        await Audit.WriteAsync(db, user, "STOCK_NOTE_DELETE", "StockNotes", noteId.ToString(),
                               Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", noteId, n.NoteNumber);
    }

    // ------------------------------------------------------------------ the invoice of a note

    /// <summary>modStockNotes.InvoiceStockNote: the sales invoice of a delivery note, or the purchase invoice of a receipt note,
    /// at the prices of the note, through PostSaleAsync / PostPurchaseAsync with its StockNoteID (no stock moves: the cost of each
    /// line is that of the note). The web has no shared cart, so the question of an unsaved cart of Access does not arise.</summary>
    public async Task<SaleResult> InvoiceNoteAsync(ActingUser user, int noteId, NoteInvoiceRequest pay)
    {
        string msg = await PermissionAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return SaleResult.Refused(msg);
        }
        StockNotes? n;
        List<StockNoteLines> lines;
        await using (var db = await factory.CreateDbContextAsync())
        {
            n = await db.StockNotes.AsNoTracking().FirstOrDefaultAsync(x => x.StockNoteID == noteId);
            if (n is null || n.Status != "POSTED")
            {
                return SaleResult.Refused("تصدر الفاتورة من إذن مُرحَّل لم تصدر فاتورته.");
            }
            if (pay.PaymentType != "CASH" && pay.PaymentType != "CREDIT")
            {
                return SaleResult.Refused("اختر دفع الفاتورة: نقدي أو آجل.");
            }
            lines = await db.StockNoteLines.AsNoTracking().Where(x => x.StockNoteID == noteId).OrderBy(x => x.StockNoteLineID).ToListAsync();
        }
        int? method = pay.PaymentType == "CASH" ? SalesService.CashMethodId : null;
        SaleResult result;
        if (n.NoteType == "DELIVERY")
        {
            var sale = new SaleRequest(PartyOf(n), pay.PaymentType, method, 0, null, "إذن التسليم " + n.NoteNumber,
                                       lines.Select(l => new CartLine(l.ProductID, l.Quantity, l.UnitPrice)).ToList());
            result = await Sales.PostSaleAsync(user, sale, stockNoteId: noteId);
        }
        else
        {
            var buy = new PurchaseRequest(PartyOf(n), pay.SupplierInvoiceNo, DateTime.Today, pay.PaymentType, method, pay.ChargeVat, 0, null,
                                          "إذن الاستلام " + n.NoteNumber,
                                          lines.Select(l => new PurchaseLine(l.ProductID, l.Quantity, l.UnitPrice)).ToList());
            result = await Purchases.PostPurchaseAsync(user, buy, stockNoteId: noteId);
        }
        if (result.Status != SaveStatus.Saved)
        {
            return result;
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            Audit.LogAction(db, user, "STOCK_NOTE_INVOICE", "StockNotes", n.NoteNumber, "Invoice=" + result.InvoiceID);
            await db.SaveChangesAsync();
        }
        string journalMessage = await SyncJournalAsync(user);
        return result with { Message = journalMessage };
    }

    /// <summary>modStockNotes.NoteInvoiceProblem, called by PostSaleAsync / PostPurchaseAsync: the note is posted, of this type
    /// and party, and the invoice holds its lines in their order. Gives the cost of each line (that of the note) and the warehouse.</summary>
    internal static async Task<(string Problem, List<decimal> Costs, int WarehouseID)> NoteInvoiceProblemAsync(
        RetailDbContext db, int noteId, string noteType, int partyId, IReadOnlyList<int> productIds)
    {
        var n = await db.StockNotes.AsNoTracking().FirstOrDefaultAsync(x => x.StockNoteID == noteId);
        if (n is null || n.Status != "POSTED")
        {
            return ("الإذن غير مُرحَّل أو صدرت فاتورته.", [], 0);
        }
        if (n.NoteType != noteType || PartyOf(n) != partyId)
        {
            return ("الفاتورة ليست لنفس نوع الإذن وطرفه.", [], 0);
        }
        var lines = await db.StockNoteLines.AsNoTracking().Where(x => x.StockNoteID == noteId).OrderBy(x => x.StockNoteLineID)
                            .Select(x => new { x.ProductID, x.UnitCost }).ToListAsync();
        var costs = new List<decimal>();
        int i = 0;
        foreach (var l in lines)
        {
            if (i >= productIds.Count || l.ProductID != productIds[i])
            {
                break;
            }
            costs.Add(l.UnitCost);
            i++;
        }
        string problem = i != lines.Count || i != productIds.Count ? "أسطر الفاتورة ليست أسطر الإذن." : "";
        return (problem, costs, n.WarehouseID);
    }

    /// <summary>modStockNotes.MarkNoteInvoiced: inside the transaction of the invoice; a note gets one invoice only.</summary>
    internal static async Task MarkNoteInvoicedAsync(RetailDbContext db, int noteId, int? salesInvoiceId, int? purchaseInvoiceId)
    {
        var n = await db.StockNotes.FirstOrDefaultAsync(x => x.StockNoteID == noteId && x.Status == "POSTED")
                ?? throw new InvalidOperationException("الإذن لم يعد مُرحَّلًا");
        n.Status = "INVOICED";
        if (salesInvoiceId is not null)
        {
            n.SalesInvoiceID = salesInvoiceId;
        }
        if (purchaseInvoiceId is not null)
        {
            n.PurchaseInvoiceID = purchaseInvoiceId;
        }
        await db.SaveChangesAsync();
        await SyncOrdersAsync(db, n);                            // the order may be invoiced now
        await db.SaveChangesAsync();
    }

    // ------------------------------------------------------------------ the orders of a note (modSalesOrders, modPurchaseOrders)

    internal static readonly string[] OpenSalesOrder = ["APPROVED", "PREPARING", "PARTIAL"];
    internal static readonly string[] OpenPurchaseOrder = ["APPROVED", "PARTIAL"];

    internal sealed record OrderLineStatus(int LineID, int OrderID, int ProductID, decimal Quantity, decimal Delivered, decimal Invoiced)
    {
        public decimal Remaining => Quantity > Delivered ? Quantity - Delivered : 0;
    }

    /// <summary>qrySalesOrderLineStatus of one order line or of every line of an order.</summary>
    internal static async Task<List<OrderLineStatus>> SalesOrderLinesAsync(RetailDbContext db, int? orderId, int? lineId)
    {
        var q = db.SalesOrderLines.AsNoTracking().AsQueryable();
        q = lineId is { } l ? q.Where(x => x.SalesOrderLineID == l) : q.Where(x => x.SalesOrderID == orderId);
        var lines = await q.ToListAsync();
        var ids = lines.Select(x => x.SalesOrderLineID).ToList();
        var notes = await (from nl in db.StockNoteLines.AsNoTracking()
                           join n in db.StockNotes.AsNoTracking() on nl.StockNoteID equals n.StockNoteID
                           where n.Status != "DRAFT" && nl.SalesOrderLineID != null && ids.Contains(nl.SalesOrderLineID.Value)
                           select new { Line = nl.SalesOrderLineID!.Value, nl.Quantity, n.Status }).ToListAsync();
        return lines.Select(x => new OrderLineStatus(x.SalesOrderLineID, x.SalesOrderID, x.ProductID, x.Quantity,
                                                     notes.Where(d => d.Line == x.SalesOrderLineID).Sum(d => d.Quantity),
                                                     notes.Where(d => d.Line == x.SalesOrderLineID && d.Status == "INVOICED").Sum(d => d.Quantity)))
                    .ToList();
    }

    /// <summary>qryPurchaseOrderLineStatus of one order line or of every line of an order.</summary>
    internal static async Task<List<OrderLineStatus>> PurchaseOrderLinesAsync(RetailDbContext db, int? orderId, int? lineId)
    {
        var q = db.PurchaseOrderLines.AsNoTracking().AsQueryable();
        q = lineId is { } l ? q.Where(x => x.PurchaseOrderLineID == l) : q.Where(x => x.PurchaseOrderID == orderId);
        var lines = await q.ToListAsync();
        var ids = lines.Select(x => x.PurchaseOrderLineID).ToList();
        var notes = await (from nl in db.StockNoteLines.AsNoTracking()
                           join n in db.StockNotes.AsNoTracking() on nl.StockNoteID equals n.StockNoteID
                           where n.Status != "DRAFT" && nl.PurchaseOrderLineID != null && ids.Contains(nl.PurchaseOrderLineID.Value)
                           select new { Line = nl.PurchaseOrderLineID!.Value, nl.Quantity, n.Status }).ToListAsync();
        return lines.Select(x => new OrderLineStatus(x.PurchaseOrderLineID, x.PurchaseOrderID, x.ProductID, x.Quantity,
                                                     notes.Where(d => d.Line == x.PurchaseOrderLineID).Sum(d => d.Quantity),
                                                     notes.Where(d => d.Line == x.PurchaseOrderLineID && d.Status == "INVOICED").Sum(d => d.Quantity)))
                    .ToList();
    }

    /// <summary>modSalesOrders.OrderNoteProblem: before a delivery note of an order is posted, the order is open, the note is for
    /// its customer and warehouse, each line delivers the product of its order line and not more than what is left of it.</summary>
    private static async Task<string> OrderNoteProblemAsync(RetailDbContext db, StockNotes n)
    {
        if (n.SalesOrderID is not { } orderId)
        {
            return "";
        }
        var o = await db.SalesOrders.AsNoTracking().FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
        if (o is null || !OpenSalesOrder.Contains(o.Status))
        {
            return "طلبية هذا الإذن ليست مفتوحة للتسليم (مُسلَّمة أو ملغاة).";
        }
        if ((n.CustomerID ?? 0) != o.CustomerID || n.WarehouseID != o.WarehouseID)
        {
            return "الإذن ليس لعميل الطلبية ومخزنها.";
        }
        var groups = (await db.StockNoteLines.AsNoTracking().Where(x => x.StockNoteID == n.StockNoteID && x.SalesOrderLineID != null).ToListAsync())
            .GroupBy(x => (Line: x.SalesOrderLineID!.Value, x.ProductID)).OrderBy(g => g.Key.Line).ThenBy(g => g.Key.ProductID);
        foreach (var g in groups)
        {
            var ln = (await SalesOrderLinesAsync(db, null, g.Key.Line)).FirstOrDefault();
            if (ln is null)
            {
                return "سطر في الإذن لا يطابق سطرًا في الطلبية.";
            }
            if (ln.OrderID != orderId || ln.ProductID != g.Key.ProductID)
            {
                return "سطر في الإذن لا يطابق صنف سطره في الطلبية.";
            }
            if (g.Sum(x => x.Quantity) > ln.Remaining)
            {
                string name = await db.Products.Where(p => p.ProductID == g.Key.ProductID).Select(p => p.ProductName).FirstAsync();
                return "الكمية في الإذن أكبر من الباقي في الطلبية: " + name + ": الباقي " + InvoiceCalculator.Plain(ln.Remaining);
            }
        }
        return "";
    }

    /// <summary>modPurchaseOrders.PurchaseOrderNoteProblem: the same for a receipt note of a purchase order.</summary>
    private static async Task<string> PurchaseOrderNoteProblemAsync(RetailDbContext db, StockNotes n)
    {
        if (n.PurchaseOrderID is not { } orderId)
        {
            return "";
        }
        var o = await db.PurchaseOrders.AsNoTracking().FirstOrDefaultAsync(x => x.PurchaseOrderID == orderId);
        if (o is null || !OpenPurchaseOrder.Contains(o.Status))
        {
            return "أمر الشراء لهذا الإذن ليس مفتوحًا للاستلام (مستلم أو ملغى).";
        }
        if ((n.SupplierID ?? 0) != o.SupplierID || n.WarehouseID != o.WarehouseID)
        {
            return "الإذن ليس لمورد أمر الشراء ومخزنه.";
        }
        var groups = (await db.StockNoteLines.AsNoTracking().Where(x => x.StockNoteID == n.StockNoteID && x.PurchaseOrderLineID != null).ToListAsync())
            .GroupBy(x => (Line: x.PurchaseOrderLineID!.Value, x.ProductID)).OrderBy(g => g.Key.Line).ThenBy(g => g.Key.ProductID);
        foreach (var g in groups)
        {
            var ln = (await PurchaseOrderLinesAsync(db, null, g.Key.Line)).FirstOrDefault();
            if (ln is null)
            {
                return "سطر في الإذن لا يطابق سطرًا في أمر الشراء.";
            }
            if (ln.OrderID != orderId || ln.ProductID != g.Key.ProductID)
            {
                return "سطر في الإذن لا يطابق صنف سطره في أمر الشراء.";
            }
            if (g.Sum(x => x.Quantity) > ln.Remaining)
            {
                string name = await db.Products.Where(p => p.ProductID == g.Key.ProductID).Select(p => p.ProductName).FirstAsync();
                return "الكمية في الإذن أكبر من الباقي في أمر الشراء: " + name + ": الباقي " + InvoiceCalculator.Plain(ln.Remaining);
            }
        }
        return "";
    }

    /// <summary>SyncSalesOrder / SyncPurchaseOrder of the orders of a note, inside the transaction that posted, unposted or
    /// invoiced it (the note is saved first).</summary>
    private static async Task SyncOrdersAsync(RetailDbContext db, StockNotes n)
    {
        if (n.SalesOrderID is { } so)
        {
            await SyncSalesOrderAsync(db, so);
        }
        if (n.PurchaseOrderID is { } po)
        {
            await SyncPurchaseOrderAsync(db, po);
        }
    }

    /// <summary>modSalesOrders.SyncSalesOrder: the status of an order follows its notes; a draft, cancelled or closed order keeps
    /// its status.</summary>
    internal static async Task SyncSalesOrderAsync(RetailDbContext db, int orderId)
    {
        var o = await db.SalesOrders.FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
        if (o is null || (!OpenSalesOrder.Contains(o.Status) && o.Status != "DELIVERED" && o.Status != "INVOICED"))
        {
            return;
        }
        var lines = await SalesOrderLinesAsync(db, orderId, null);
        decimal delivered = lines.Sum(l => l.Delivered), invoiced = lines.Sum(l => l.Invoiced), remaining = lines.Sum(l => l.Remaining);
        string status = delivered == 0 ? (o.PreparedAt is null ? "APPROVED" : "PREPARING")
                      : remaining > 0 ? "PARTIAL"
                      : invoiced >= delivered ? "INVOICED" : "DELIVERED";
        if (status != o.Status)
        {
            o.Status = status;
            await db.SaveChangesAsync();
        }
    }

    /// <summary>modPurchaseOrders.SyncPurchaseOrder with PurchaseOrderStatusFor.</summary>
    internal static async Task SyncPurchaseOrderAsync(RetailDbContext db, int orderId)
    {
        var o = await db.PurchaseOrders.FirstOrDefaultAsync(x => x.PurchaseOrderID == orderId);
        if (o is null || (!OpenPurchaseOrder.Contains(o.Status) && o.Status != "RECEIVED" && o.Status != "INVOICED"))
        {
            return;
        }
        var lines = await PurchaseOrderLinesAsync(db, orderId, null);
        string status = PurchaseOrderStatusFor(lines.Sum(l => l.Delivered), lines.Sum(l => l.Invoiced), lines.Sum(l => l.Remaining));
        if (status != o.Status)
        {
            o.Status = status;
            await db.SaveChangesAsync();
        }
    }

    /// <summary>modPurchaseOrders.PurchaseOrderStatusFor.</summary>
    public static string PurchaseOrderStatusFor(decimal received, decimal invoiced, decimal remaining) =>
        received == 0 ? "APPROVED" : remaining > 0 ? "PARTIAL" : invoiced >= received ? "INVOICED" : "RECEIVED";

    // ------------------------------------------------------------------ lists

    /// <summary>modStockNotes.NotePartyRows: the active customers of a delivery note, the active suppliers of a receipt note.</summary>
    public async Task<List<(int Id, string Name)>> PartiesAsync(string noteType, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (noteType == "RECEIPT")
        {
            var s = await db.Suppliers.AsNoTracking().Where(x => x.IsActive).ToListAsync();
            return s.Select(x => (x.SupplierID, Name(x.SupplierName, x.SupplierNameEn, english))).OrderBy(x => x.Item2).ToList();
        }
        var c = await db.Customers.AsNoTracking().Where(x => x.IsActive).ToListAsync();
        return c.Select(x => (x.CustomerID, Name(x.CustomerName, x.CustomerNameEn, english))).OrderBy(x => x.Item2).ToList();
    }

    /// <summary>qryStockNoteValue: Sum(Quantity * UnitCost).</summary>
    private static decimal LineValue(decimal qty, decimal cost) => Math.Round(qty * cost, 4, MidpointRounding.ToEven);

    /// <summary>The notes, newest first (StockNoteListRefresh): a type and a status (empty = all).</summary>
    public async Task<List<StockNoteRow>> NotesAsync(string? noteType, string? status, bool english, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = db.StockNotes.AsNoTracking().AsQueryable();
        if (!string.IsNullOrWhiteSpace(noteType))
        {
            q = q.Where(n => n.NoteType == noteType);
        }
        if (!string.IsNullOrWhiteSpace(status))
        {
            q = q.Where(n => n.Status == status);
        }
        var rows = await q.OrderByDescending(n => n.StockNoteID).Take(take).ToListAsync();
        var ids = rows.Select(r => r.StockNoteID).ToList();
        var lines = await db.StockNoteLines.AsNoTracking().Where(l => ids.Contains(l.StockNoteID)).ToListAsync();
        var customers = await db.Customers.AsNoTracking().ToDictionaryAsync(c => c.CustomerID, c => Name(c.CustomerName, c.CustomerNameEn, english));
        var suppliers = await db.Suppliers.AsNoTracking().ToDictionaryAsync(s => s.SupplierID, s => Name(s.SupplierName, s.SupplierNameEn, english));
        var warehouses = await db.Warehouses.AsNoTracking().ToDictionaryAsync(w => w.WarehouseID, w => Name(w.WarehouseName, w.WarehouseNameEn, english));
        var sales = rows.Where(r => r.SalesInvoiceID != null).Select(r => r.SalesInvoiceID!.Value).ToList();
        var buys = rows.Where(r => r.PurchaseInvoiceID != null).Select(r => r.PurchaseInvoiceID!.Value).ToList();
        var saleNo = await db.SalesInvoices.AsNoTracking().Where(h => sales.Contains(h.SalesInvoiceID)).ToDictionaryAsync(h => h.SalesInvoiceID, h => h.InvoiceNumber);
        var buyNo = await db.PurchaseInvoices.AsNoTracking().Where(h => buys.Contains(h.PurchaseInvoiceID)).ToDictionaryAsync(h => h.PurchaseInvoiceID, h => h.InvoiceNumber);
        return rows.Select(r =>
        {
            var mine = lines.Where(l => l.StockNoteID == r.StockNoteID).ToList();
            string party = r.NoteType == "DELIVERY" ? customers.GetValueOrDefault(r.CustomerID ?? 0, "") : suppliers.GetValueOrDefault(r.SupplierID ?? 0, "");
            string? inv = r.SalesInvoiceID is { } s ? saleNo.GetValueOrDefault(s) : r.PurchaseInvoiceID is { } b ? buyNo.GetValueOrDefault(b) : null;
            return new StockNoteRow(r.StockNoteID, r.NoteNumber, r.NoteType, r.NoteDate, party, warehouses.GetValueOrDefault(r.WarehouseID, ""),
                                    r.Status, mine.Count, mine.Sum(l => LineValue(l.Quantity, l.UnitCost)), inv);
        }).ToList();
    }

    /// <summary>One note with its lines (StockNoteShow); Available = the free stock of its warehouse.</summary>
    public async Task<StockNoteView?> NoteAsync(int noteId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var n = await db.StockNotes.AsNoTracking().FirstOrDefaultAsync(x => x.StockNoteID == noteId);
        if (n is null)
        {
            return null;
        }
        var units = await db.Units.AsNoTracking().ToDictionaryAsync(u => u.UnitID);
        var lines = await (from l in db.StockNoteLines.AsNoTracking()
                           join p in db.Products on l.ProductID equals p.ProductID
                           where l.StockNoteID == noteId
                           orderby l.StockNoteLineID
                           select new { l, p }).ToListAsync();
        var views = new List<StockNoteLineView>();
        foreach (var x in lines)
        {
            decimal available = await SalesService.AvailableQtyAsync(db, x.p.ProductID, n.WarehouseID)
                                - await SalesService.ReservedQtyAsync(db, x.p.ProductID, n.WarehouseID, n.SalesOrderID ?? 0);
            views.Add(new StockNoteLineView(x.l.StockNoteLineID, x.p.ProductID, x.p.ProductCode, Name(x.p.ProductName, x.p.ProductNameEn, english),
                                            units.TryGetValue(x.p.UnitID, out var u) ? Name(u.UnitName, u.UnitNameEn, english) : "",
                                            x.l.Quantity, x.l.UnitPrice, x.l.UnitCost, LineValue(x.l.Quantity, x.l.UnitCost), available,
                                            x.l.SalesOrderLineID is not null || x.l.PurchaseOrderLineID is not null));
        }
        var wh = await db.Warehouses.AsNoTracking().FirstOrDefaultAsync(w => w.WarehouseID == n.WarehouseID);
        string employee = await db.Employees.Where(e => e.EmployeeID == n.EmployeeID).Select(e => e.EmployeeName).FirstOrDefaultAsync() ?? "";
        string? order = n.SalesOrderID is { } so ? await db.SalesOrders.Where(o => o.SalesOrderID == so).Select(o => o.OrderNumber).FirstOrDefaultAsync() : null;
        string? po = n.PurchaseOrderID is { } pid ? await db.PurchaseOrders.Where(o => o.PurchaseOrderID == pid).Select(o => o.OrderNumber).FirstOrDefaultAsync() : null;
        int? invoiceId = n.SalesInvoiceID ?? n.PurchaseInvoiceID;
        string? invoiceNo = n.SalesInvoiceID is { } si ? await db.SalesInvoices.Where(h => h.SalesInvoiceID == si).Select(h => h.InvoiceNumber).FirstOrDefaultAsync()
                          : n.PurchaseInvoiceID is { } pi ? await db.PurchaseInvoices.Where(h => h.PurchaseInvoiceID == pi).Select(h => h.InvoiceNumber).FirstOrDefaultAsync()
                          : null;
        return new StockNoteView(n.StockNoteID, n.NoteNumber, n.NoteType, n.NoteDate, n.WarehouseID,
                                 wh is null ? "" : Name(wh.WarehouseName, wh.WarehouseNameEn, english), PartyOf(n), await PartyNameAsync(db, n, english),
                                 n.Status, employee, n.Notes, views.Sum(v => v.Value), order, po, invoiceId, invoiceNo, views,
                                 n.SalesOrderID, n.PurchaseOrderID);
    }
}
