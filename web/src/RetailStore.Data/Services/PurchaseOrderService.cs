using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;

namespace RetailStore.Data.Services;

/// <summary>A line of a purchase order on the page: PurchaseOrderLineID = an existing line, null = a new one; UnitCost 0 = the price
/// it starts with (NoteDefaultPrice of a receipt: the purchase price, else the average cost).</summary>
public sealed record PurchaseOrderLineInput(int? PurchaseOrderLineID, int ProductID, decimal Quantity, decimal UnitCost);

/// <summary>A new draft purchase order (modPurchaseOrders.CreatePurchaseOrder) with its lines.</summary>
public sealed record PurchaseOrderRequest(int SupplierID, int WarehouseID, DateTime? ExpectedDate, string? Notes,
                                          IReadOnlyList<PurchaseOrderLineInput> Lines);

/// <summary>A line with what was received (posted receipt notes), invoiced and what is left (qryPurchaseOrderLineStatus).</summary>
public sealed record PurchaseOrderLineView(int PurchaseOrderLineID, int ProductID, string ProductCode, string ProductName, string UnitName,
                                           decimal Quantity, decimal UnitCost, decimal Value, decimal Received, decimal Invoiced,
                                           decimal Remaining);

public sealed record PurchaseOrderView(int PurchaseOrderID, string OrderNumber, DateTime OrderDate, int SupplierID, string SupplierName,
                                       int WarehouseID, string WarehouseName, DateTime? ExpectedDate, string Status, DateTime? ApprovedAt,
                                       string EmployeeName, string? Notes, decimal Quantity, decimal Received, decimal Value,
                                       List<OrderNoteView> StockNotes, List<PurchaseOrderLineView> Lines);

public sealed record PurchaseOrderRow(int PurchaseOrderID, string OrderNumber, DateTime OrderDate, DateTime? ExpectedDate, string SupplierName,
                                      string WarehouseName, string Status, int LineCount, decimal Quantity, decimal Received, decimal Value);

/// <summary>A row of the purchase suggestion (PurchaseSuggestQuery); InDraft = the product is already in a draft order, so
/// CreateSuggestedOrders leaves it.</summary>
public sealed record PurchaseSuggestRow(int ProductID, string ProductCode, string ProductName, int? SupplierID, string SupplierName,
                                        decimal CurrentQuantity, decimal OnOrderQty, decimal MinimumQuantity, decimal ReorderQuantity,
                                        decimal SuggestQty, decimal PurchasePrice, decimal SuggestValue, bool InDraft);

/// <summary>What CreateSuggestedOrders made: the drafts, the products left without an active supplier, the last draft.</summary>
public sealed record SuggestResult(SaveStatus Status, string Message, int Created, int Skipped, int LastOrderID);

/// <summary>The purchase orders and the purchase suggestion (modPurchaseOrders, docs/74) on the web (plan 8, batch 8D-1, docs/94):
/// the same checks, their order and their Arabic messages, the same rows and audit lines. A purchase order is a draft (by hand
/// or from the suggestion), approved (what is left of it is on order), received by receipt notes made from it (StockNoteService
/// posts them and keeps the order in step, SyncPurchaseOrder), cancelled or closed.</summary>
public sealed class PurchaseOrderService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string OrderForm = "frmPurchaseOrder";

    private static string Name(string arabic, string? english, bool inEnglish) => SalesService.Name(arabic, english, inEnglish);

    private const string NoPermission = "ليست لديك صلاحية أوامر الشراء.";
    private const string DraftLinesOnly = "تُعدَّل أسطر المسودة فقط. أعد أمر الشراء لمسودة أولًا.";

    /// <summary>The screen (CanOpenScreen, then CanScreenAction of the button), then HasPermission("PURCHASE_ORDERS").</summary>
    private async Task<string> PermissionAsync(int employeeId, ScreenAction action, string key = "PURCHASE_ORDERS", string refused = NoPermission)
    {
        string msg = await permissions.OpenProblemAsync(employeeId, OrderForm);
        if (msg.Length == 0)
        {
            msg = await permissions.ActionProblemAsync(employeeId, OrderForm, action);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        return await permissions.HasPermissionAsync(employeeId, key) ? "" : refused;
    }

    /// <summary>modPurchaseOrders.PoIsOpen.</summary>
    public static bool IsOpen(string status) => StockNoteService.OpenPurchaseOrder.Contains(status);

    /// <summary>modPurchaseOrders.PurchaseOrderStatusName.</summary>
    public static string StatusName(string status) => status switch
    {
        "DRAFT" => "مسودة",
        "APPROVED" => "معتمد، تحت الطلب",
        "PARTIAL" => "مستلم جزئيًا",
        "RECEIVED" => "مستلم كله، لم يُفوتر كله",
        "INVOICED" => "مستلم ومفوتر",
        "CANCELLED" => "ملغى",
        "CLOSED" => "مغلق بعد استلام جزء منه",
        _ => status,
    };

    /// <summary>modPurchaseOrders.SuggestQty: the quantity PurchaseSuggestQuery suggests (0 = above the reorder level).</summary>
    public static decimal SuggestQty(decimal currentQty, decimal onOrder, decimal minimumQty, decimal reorderQty)
    {
        if (minimumQty <= 0 || currentQty + onOrder > minimumQty)
        {
            return 0;
        }
        return reorderQty > 0 ? reorderQty : 2 * minimumQty - currentQty - onOrder;
    }

    private static Task<int> NoteCountAsync(RetailDbContext db, int orderId, bool onlyDrafts = false) =>
        db.StockNotes.CountAsync(n => n.PurchaseOrderID == orderId && (!onlyDrafts || n.Status == "DRAFT"));

    /// <summary>modPurchaseOrders.PurchaseOrderLineProblem.</summary>
    public static string LineProblem(Products? p, decimal qty, decimal unitCost)
    {
        if (p is null)
        {
            return "اختر الصنف.";
        }
        if (!p.TrackStock)
        {
            return "هذا الصنف لا يتابع المخزون، فلا يُستلم بإذن.";
        }
        if (qty <= 0)
        {
            return "الكمية أكبر من صفر.";
        }
        return unitCost < 0 ? "السعر لا يكون سالبًا." : "";
    }

    private static async Task<string> LinesProblemAsync(RetailDbContext db, IReadOnlyList<PurchaseOrderLineInput> lines)
    {
        foreach (var l in lines)
        {
            var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == l.ProductID);
            string problem = LineProblem(p, l.Quantity, l.UnitCost);
            if (problem.Length > 0)
            {
                return problem;
            }
        }
        return "";
    }

    /// <summary>The price a new line starts with (PurchaseOrderLineBeforeUpdate: NoteDefaultPrice("RECEIPT")).</summary>
    public async Task<decimal> StartPriceAsync(int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.Products.AnyAsync(p => p.ProductID == productId) ? await StockNoteService.StartPriceAsync(db, "RECEIPT", 0, productId) : 0;
    }

    /// <summary>modPurchaseOrders.CreatePurchaseOrder, then its lines (PurchaseOrderLineBeforeUpdate).</summary>
    public async Task<StockResult> CreateOrderAsync(ActingUser user, PurchaseOrderRequest req)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        msg = await NewOrderProblemAsync(db, req.SupplierID, req.WarehouseID);
        if (msg.Length == 0)
        {
            msg = await LinesProblemAsync(db, req.Lines);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var o = await AddOrderAsync(db, user, req.SupplierID, req.WarehouseID, req.ExpectedDate, req.Notes);
        await WriteLinesAsync(db, user, o, req.Lines);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", o.PurchaseOrderID, o.OrderNumber);
    }

    private static async Task<string> NewOrderProblemAsync(RetailDbContext db, int supplierId, int warehouseId)
    {
        if (!await StockNoteService.PartyIsActiveAsync(db, "RECEIPT", supplierId))
        {
            return "اختر المورد.";
        }
        return await db.Warehouses.AnyAsync(w => w.IsActive && w.WarehouseID == warehouseId) ? "" : "اختر المخزن.";
    }

    private static async Task<PurchaseOrders> AddOrderAsync(RetailDbContext db, ActingUser user, int supplierId, int warehouseId,
                                                            DateTime? expected, string? notes)
    {
        string text = (notes ?? "").Trim();
        var o = new PurchaseOrders
        {
            OrderNumber = await NumberSequences.NextNumberAsync(db, "PURCHASE_ORDER"), OrderDate = DateTime.Now, SupplierID = supplierId,
            WarehouseID = warehouseId, ExpectedDate = expected?.Date, Status = "DRAFT", EmployeeID = user.EmployeeID,
            Notes = text.Length == 0 ? null : SalesService.Clip(text, 255),
        };
        db.PurchaseOrders.Add(o);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "PURCHASE_ORDER_NEW", "PurchaseOrders", o.PurchaseOrderID.ToString());
        await db.SaveChangesAsync();
        return o;
    }

    /// <summary>The lines of a draft (frmPurchaseOrderLines: «تُعدَّل أسطر المسودة فقط», each line checked, AuditFormBefore /
    /// AuditFormAfter; PurchaseOrderRemoveLine for a line left out: PURCHASE_ORDER_LINE_DELETE).</summary>
    public async Task<StockResult> SaveLinesAsync(ActingUser user, int orderId, IReadOnlyList<PurchaseOrderLineInput> lines)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.PurchaseOrders.FirstOrDefaultAsync(x => x.PurchaseOrderID == orderId);
        if (o is null || o.Status != "DRAFT")
        {
            return StockResult.Refused(DraftLinesOnly);
        }
        msg = await LinesProblemAsync(db, lines);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        await WriteLinesAsync(db, user, o, lines);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", orderId, o.OrderNumber);
    }

    private static async Task WriteLinesAsync(RetailDbContext db, ActingUser user, PurchaseOrders o, IReadOnlyList<PurchaseOrderLineInput> lines)
    {
        var current = await db.PurchaseOrderLines.Where(x => x.PurchaseOrderID == o.PurchaseOrderID).ToListAsync();
        var kept = lines.Where(l => l.PurchaseOrderLineID is not null).Select(l => l.PurchaseOrderLineID!.Value).ToHashSet();
        foreach (var gone in current.Where(c => !kept.Contains(c.PurchaseOrderLineID)))
        {
            var snapshot = Audit.Snapshot("PurchaseOrderLines", gone);
            db.PurchaseOrderLines.Remove(gone);
            await db.SaveChangesAsync();
            await LineAudit.DeletedAsync(db, user, "PURCHASE_ORDER_LINE_DELETE", "PurchaseOrderLines", gone.PurchaseOrderLineID, snapshot);
        }
        foreach (var l in lines)
        {
            decimal cost = l.UnitCost == 0 ? await StockNoteService.StartPriceAsync(db, "RECEIPT", 0, l.ProductID) : l.UnitCost;
            var row = current.FirstOrDefault(c => c.PurchaseOrderLineID == l.PurchaseOrderLineID);
            if (row is null)
            {
                row = new PurchaseOrderLines { PurchaseOrderID = o.PurchaseOrderID, ProductID = l.ProductID, Quantity = l.Quantity, UnitCost = cost };
                db.PurchaseOrderLines.Add(row);
                await db.SaveChangesAsync();
                await LineAudit.AddedAsync(db, user, "PurchaseOrderLines", row.PurchaseOrderLineID, row);
            }
            else if (row.ProductID != l.ProductID || row.Quantity != l.Quantity || row.UnitCost != cost)
            {
                var before = Audit.Snapshot("PurchaseOrderLines", row);
                row.ProductID = l.ProductID;
                row.Quantity = l.Quantity;
                row.UnitCost = cost;
                await db.SaveChangesAsync();
                await LineAudit.EditedAsync(db, user, "EDIT", "PurchaseOrderLines", row.PurchaseOrderLineID, before, row);
            }
        }
    }

    /// <summary>modPurchaseOrders.ApprovePurchaseOrder: what is left of it is on order (qryOnOrderStock).</summary>
    public async Task<StockResult> ApproveAsync(ActingUser user, int orderId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.PurchaseOrders.FirstOrDefaultAsync(x => x.PurchaseOrderID == orderId);
        if (o is null || o.Status != "DRAFT")
        {
            return StockResult.Refused("يُعتمد أمر الشراء وهو مسودة.");
        }
        if (!await StockNoteService.PartyIsActiveAsync(db, "RECEIPT", o.SupplierID))
        {
            return StockResult.Refused("المورد غير موجود أو غير نشط.");
        }
        msg = await PurchaseService.WarehouseProblemAsync(db, o.WarehouseID);
        if (msg.Length == 0)
        {
            var lines = await db.PurchaseOrderLines.AsNoTracking().Where(x => x.PurchaseOrderID == orderId).OrderBy(x => x.PurchaseOrderLineID)
                                .Select(x => new PurchaseOrderLineInput(x.PurchaseOrderLineID, x.ProductID, x.Quantity, x.UnitCost)).ToListAsync();
            msg = await LinesProblemAsync(db, lines);
            if (msg.Length == 0 && lines.Count == 0)
            {
                msg = "أضف الأصناف وكمياتها أولًا.";
            }
        }
        // its total above a level of the approval workflow needs an approved request (modApprovals, docs/125)
        int approvalId = 0;
        if (msg.Length == 0)
        {
            decimal total = await db.PurchaseOrderLines.Where(x => x.PurchaseOrderID == orderId).Select(x => x.Quantity * x.UnitCost)
                                    .ToListAsync() is var amounts ? amounts.Sum() : 0;
            (msg, approvalId) = await ApprovalService.GateAsync(db, user, "PURCHASE_ORDER", total, 0, 0, 0, orderId, o.OrderNumber, "");
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        o.Status = "APPROVED";
        o.ApprovedAt = DateTime.Now;
        if (approvalId > 0)
        {
            await ApprovalService.MarkUsedAsync(db, approvalId, o.OrderNumber);                       // modApprovals
        }
        Audit.LogAction(db, user, "PURCHASE_ORDER_APPROVE", "PurchaseOrders", orderId.ToString());
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", orderId, o.OrderNumber);
    }

    /// <summary>modPurchaseOrders.UnapprovePurchaseOrder: back to a draft while no receipt note was made from it.</summary>
    public async Task<StockResult> UnapproveAsync(ActingUser user, int orderId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.PurchaseOrders.FirstOrDefaultAsync(x => x.PurchaseOrderID == orderId);
        if (o is null || o.Status != "APPROVED")
        {
            return StockResult.Refused("يعود للمسودة أمر الشراء المعتمد.");
        }
        if (await NoteCountAsync(db, orderId) > 0)
        {
            return StockResult.Refused("صدرت من الأمر أذونات استلام. احذف المسودات منها، أو ألغِ الأمر.");
        }
        var before = Audit.Snapshot("PurchaseOrders", o);
        o.Status = "DRAFT";
        o.ApprovedAt = null;
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "PURCHASE_ORDER_UNAPPROVE", "PurchaseOrders", orderId, before, o);
        return new StockResult(SaveStatus.Saved, "", orderId, o.OrderNumber);
    }

    /// <summary>modPurchaseOrders.CancelPurchaseOrder: what is left is no longer on order; an order received in part is CLOSED.</summary>
    public async Task<StockResult> CancelAsync(ActingUser user, int orderId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.PurchaseOrders.FirstOrDefaultAsync(x => x.PurchaseOrderID == orderId);
        string st = o?.Status ?? "";
        if (st != "DRAFT" && !IsOpen(st))
        {
            return StockResult.Refused("أمر الشراء مستلم كله أو ملغى من قبل.");
        }
        if (await NoteCountAsync(db, orderId, true) > 0)
        {
            return StockResult.Refused("للأمر إذن استلام لم يُرحَّل. رحّله أو احذفه أولًا.");
        }
        decimal received = (await StockNoteService.PurchaseOrderLinesAsync(db, orderId, null)).Sum(l => l.Delivered);
        var before = Audit.Snapshot("PurchaseOrders", o!);
        o!.Status = received > 0 ? "CLOSED" : "CANCELLED";
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "PURCHASE_ORDER_CANCEL", "PurchaseOrders", orderId, before, o);
        return new StockResult(SaveStatus.Saved, "", orderId, o.OrderNumber);
    }

    /// <summary>modPurchaseOrders.DeletePurchaseOrder: a draft only; its lines go with it.</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int orderId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.PurchaseOrders.FirstOrDefaultAsync(x => x.PurchaseOrderID == orderId);
        if (o is null || o.Status != "DRAFT" || await NoteCountAsync(db, orderId) > 0)
        {
            return StockResult.Refused("تُحذف المسودة فقط. ألغِ أمر الشراء المعتمد بدل حذفه.");
        }
        var snapshot = Audit.Snapshot("PurchaseOrders", o);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.PurchaseOrderLines.RemoveRange(await db.PurchaseOrderLines.Where(x => x.PurchaseOrderID == orderId).ToListAsync());
        db.PurchaseOrders.Remove(o);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "PURCHASE_ORDER_DELETE", "PurchaseOrders", orderId, snapshot);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", orderId, o.OrderNumber);
    }

    /// <summary>modPurchaseOrders.CreateOrderReceiptNote: a draft receipt note in the warehouse of the order with what is left of
    /// each line, at the order price (CreateStockNote, then the lines with their PurchaseOrderLineID). Id of the result = the note.</summary>
    public async Task<StockResult> CreateReceiptNoteAsync(ActingUser user, int orderId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit, "STOCK_NOTES", "ليست لديك صلاحية أذونات التسليم والاستلام.");
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.PurchaseOrders.AsNoTracking().FirstOrDefaultAsync(x => x.PurchaseOrderID == orderId);
        if (o is null || !IsOpen(o.Status))
        {
            return StockResult.Refused("يُنشأ إذن الاستلام من أمر شراء معتمد لم يُستلم كله.");
        }
        if (await NoteCountAsync(db, orderId, true) > 0)
        {
            return StockResult.Refused("للأمر إذن استلام لم يُرحَّل. افتحه من «أذونات الأمر».");
        }
        var left = (await StockNoteService.PurchaseOrderLinesAsync(db, orderId, null)).Where(l => l.Remaining > 0).OrderBy(l => l.LineID).ToList();
        if (left.Count == 0)
        {
            return StockResult.Refused("استُلمت كل أصناف الأمر.");
        }
        var costs = await db.PurchaseOrderLines.AsNoTracking().Where(x => x.PurchaseOrderID == orderId)
                            .ToDictionaryAsync(x => x.PurchaseOrderLineID, x => x.UnitCost);
        // CreateStockNote
        if (!await db.Warehouses.AnyAsync(w => w.IsActive && w.WarehouseID == o.WarehouseID))
        {
            return StockResult.Refused("اختر المخزن.");
        }
        if (!await StockNoteService.PartyIsActiveAsync(db, "RECEIPT", o.SupplierID))
        {
            return StockResult.Refused("اختر المورد.");
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var n = new StockNotes
        {
            NoteNumber = await NumberSequences.NextNumberAsync(db, "RECEIPT_NOTE"), NoteType = "RECEIPT", NoteDate = DateTime.Now,
            WarehouseID = o.WarehouseID, SupplierID = o.SupplierID, Status = "DRAFT", EmployeeID = user.EmployeeID,
            Notes = "أمر الشراء " + o.OrderNumber, PurchaseOrderID = orderId,
        };
        db.StockNotes.Add(n);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "STOCK_NOTE_NEW", "StockNotes", n.StockNoteID.ToString());
        foreach (var l in left)
        {
            db.StockNoteLines.Add(new StockNoteLines
            {
                StockNoteID = n.StockNoteID, ProductID = l.ProductID, Quantity = l.Remaining, UnitPrice = costs[l.LineID], UnitCost = 0,
                PurchaseOrderLineID = l.LineID,
            });
        }
        Audit.LogAction(db, user, "PURCHASE_ORDER_NOTE", "PurchaseOrders", orderId.ToString(), "Note=" + n.StockNoteID);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", n.StockNoteID, n.NoteNumber);
    }

    // ------------------------------------------------------------------ the purchase suggestion

    /// <summary>qryOnOrderStock: what the approved and partly received orders still bring of each product.</summary>
    private static async Task<Dictionary<int, decimal>> OnOrderAsync(RetailDbContext db)
    {
        var open = await db.PurchaseOrders.AsNoTracking().Where(o => o.Status == "APPROVED" || o.Status == "PARTIAL")
                           .Select(o => o.PurchaseOrderID).ToListAsync();
        var result = new Dictionary<int, decimal>();
        foreach (int id in open)
        {
            foreach (var l in await StockNoteService.PurchaseOrderLinesAsync(db, id, null))
            {
                if (l.Remaining > 0)
                {
                    result[l.ProductID] = result.GetValueOrDefault(l.ProductID) + l.Remaining;
                }
            }
        }
        return result;
    }

    /// <summary>PurchaseSuggestQuery: the active products that follow their stock, with a reorder level, whose stock (all
    /// warehouses) plus what is on order is at or below it; ordered by supplier, then product (by name for the list).</summary>
    private static async Task<List<PurchaseSuggestRow>> SuggestRowsAsync(RetailDbContext db, bool english)
    {
        var onOrder = await OnOrderAsync(db);
        var products = await db.Products.AsNoTracking().Where(p => p.IsActive && p.TrackStock && p.MinimumQuantity > 0).ToListAsync();
        var suppliers = await db.Suppliers.AsNoTracking().ToDictionaryAsync(s => s.SupplierID, s => Name(s.SupplierName, s.SupplierNameEn, english));
        var inDraft = (await (from l in db.PurchaseOrderLines.AsNoTracking()
                              join o in db.PurchaseOrders on l.PurchaseOrderID equals o.PurchaseOrderID
                              where o.Status == "DRAFT"
                              select l.ProductID).ToListAsync()).ToHashSet();
        var rows = new List<PurchaseSuggestRow>();
        foreach (var p in products)
        {
            decimal open = onOrder.GetValueOrDefault(p.ProductID);
            if (p.CurrentQuantity + open > p.MinimumQuantity)
            {
                continue;
            }
            decimal qty = p.ReorderQuantity > 0 ? p.ReorderQuantity : 2 * p.MinimumQuantity - p.CurrentQuantity - open;
            rows.Add(new PurchaseSuggestRow(p.ProductID, p.ProductCode, Name(p.ProductName, p.ProductNameEn, english), p.SupplierID,
                                            p.SupplierID is { } s ? suppliers.GetValueOrDefault(s, "") : "", p.CurrentQuantity, open,
                                            p.MinimumQuantity, p.ReorderQuantity, qty, p.PurchasePrice, qty * p.PurchasePrice,
                                            inDraft.Contains(p.ProductID)));
        }
        return rows;
    }

    /// <summary>The purchase suggestion as the report PURCHASE_SUGGEST shows it (by supplier name, then product name).</summary>
    public async Task<List<PurchaseSuggestRow>> SuggestionsAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await SuggestRowsAsync(db, english)).OrderBy(r => r.SupplierName).ThenBy(r => r.ProductName).ToList();
    }

    /// <summary>modPurchaseOrders.CreateSuggestedOrders: one draft order per active supplier with the suggested lines of his
    /// products, at the last purchase price, in the warehouse chosen. A product already in a draft order is left; a product without
    /// an active supplier is skipped (counted).</summary>
    public async Task<SuggestResult> CreateSuggestedOrdersAsync(ActingUser user, int warehouseId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return new SuggestResult(SaveStatus.Refused, msg, 0, 0, 0);
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.Warehouses.AnyAsync(w => w.IsActive && w.WarehouseID == warehouseId))
        {
            return new SuggestResult(SaveStatus.Refused, "اختر المخزن الذي يستلم.", 0, 0, 0);
        }
        var rows = (await SuggestRowsAsync(db, false)).Where(r => r.SuggestQty > 0 && !r.InDraft)
                                                      .OrderBy(r => r.SupplierID ?? 0).ThenBy(r => r.ProductID).ToList();
        int created = 0, skipped = 0, last = 0, supplier = 0;
        await using (var tx = await db.Database.BeginTransactionAsync())
        {
            PurchaseOrders? order = null;
            foreach (var r in rows)
            {
                if (r.SupplierID is not { } sup || !await StockNoteService.PartyIsActiveAsync(db, "RECEIPT", sup))
                {
                    skipped++;
                    continue;
                }
                if (sup != supplier)
                {
                    msg = await NewOrderProblemAsync(db, sup, warehouseId);
                    if (msg.Length > 0)
                    {
                        break;
                    }
                    order = await AddOrderAsync(db, user, sup, warehouseId, null, "اقتراح الشراء");
                    supplier = sup;
                    created++;
                    last = order.PurchaseOrderID;
                }
                db.PurchaseOrderLines.Add(new PurchaseOrderLines
                {
                    PurchaseOrderID = order!.PurchaseOrderID, ProductID = r.ProductID, Quantity = r.SuggestQty, UnitCost = r.PurchasePrice,
                });
                await db.SaveChangesAsync();
            }
            if (msg.Length > 0)
            {
                await tx.RollbackAsync();
                return new SuggestResult(SaveStatus.Refused, msg, 0, skipped, 0);
            }
            await tx.CommitAsync();
        }
        Audit.LogAction(db, user, "PURCHASE_SUGGEST", "PurchaseOrders", created.ToString(), "Skipped=" + skipped);
        await db.SaveChangesAsync();
        if (created == 0 && skipped == 0)
        {
            return new SuggestResult(SaveStatus.Refused, "لا توجد أصناف وصلت لحد إعادة الطلب (أو هي في مسودات أوامر).", 0, 0, 0);
        }
        return new SuggestResult(SaveStatus.Saved, "", created, skipped, last);
    }

    // ------------------------------------------------------------------ lists

    /// <summary>The value of a purchase order line without VAT (PurchaseOrderShow: Quantity * UnitCost), also for the draft lines of the page.</summary>
    public static decimal LineValue(decimal qty, decimal cost) => Math.Round(qty * cost, 4, MidpointRounding.ToEven);

    /// <summary>The purchase orders, newest first (PurchaseOrderListRefresh): a status (empty = all).</summary>
    public async Task<List<PurchaseOrderRow>> OrdersAsync(string? status, bool english, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = db.PurchaseOrders.AsNoTracking().AsQueryable();
        if (!string.IsNullOrWhiteSpace(status))
        {
            q = q.Where(o => o.Status == status);
        }
        var rows = await q.OrderByDescending(o => o.PurchaseOrderID).Take(take).ToListAsync();
        var ids = rows.Select(r => r.PurchaseOrderID).ToList();
        var lines = await db.PurchaseOrderLines.AsNoTracking().Where(l => ids.Contains(l.PurchaseOrderID)).ToListAsync();
        var received = await (from nl in db.StockNoteLines.AsNoTracking()
                              join n in db.StockNotes.AsNoTracking() on nl.StockNoteID equals n.StockNoteID
                              where n.Status != "DRAFT" && n.PurchaseOrderID != null && ids.Contains(n.PurchaseOrderID.Value) && nl.PurchaseOrderLineID != null
                              select new { Order = n.PurchaseOrderID!.Value, nl.Quantity }).ToListAsync();
        var suppliers = await db.Suppliers.AsNoTracking().ToDictionaryAsync(s => s.SupplierID, s => Name(s.SupplierName, s.SupplierNameEn, english));
        var warehouses = await db.Warehouses.AsNoTracking().ToDictionaryAsync(w => w.WarehouseID, w => Name(w.WarehouseName, w.WarehouseNameEn, english));
        return rows.Select(r =>
        {
            var mine = lines.Where(l => l.PurchaseOrderID == r.PurchaseOrderID).ToList();
            return new PurchaseOrderRow(r.PurchaseOrderID, r.OrderNumber, r.OrderDate, r.ExpectedDate, suppliers.GetValueOrDefault(r.SupplierID, ""),
                                        warehouses.GetValueOrDefault(r.WarehouseID, ""), r.Status, mine.Count, mine.Sum(l => l.Quantity),
                                        received.Where(d => d.Order == r.PurchaseOrderID).Sum(d => d.Quantity),
                                        mine.Sum(l => LineValue(l.Quantity, l.UnitCost)));
        }).ToList();
    }

    /// <summary>One purchase order with its lines and its notes (PurchaseOrderShow).</summary>
    public async Task<PurchaseOrderView?> OrderAsync(int orderId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.PurchaseOrders.AsNoTracking().FirstOrDefaultAsync(x => x.PurchaseOrderID == orderId);
        if (o is null)
        {
            return null;
        }
        var status = (await StockNoteService.PurchaseOrderLinesAsync(db, orderId, null)).ToDictionary(l => l.LineID);
        var units = await db.Units.AsNoTracking().ToDictionaryAsync(u => u.UnitID);
        var lines = await (from l in db.PurchaseOrderLines.AsNoTracking()
                           join p in db.Products on l.ProductID equals p.ProductID
                           where l.PurchaseOrderID == orderId
                           orderby l.PurchaseOrderLineID
                           select new { l, p }).ToListAsync();
        var views = lines.Select(x =>
        {
            var s = status[x.l.PurchaseOrderLineID];
            return new PurchaseOrderLineView(x.l.PurchaseOrderLineID, x.p.ProductID, x.p.ProductCode, Name(x.p.ProductName, x.p.ProductNameEn, english),
                                             units.TryGetValue(x.p.UnitID, out var u) ? Name(u.UnitName, u.UnitNameEn, english) : "",
                                             x.l.Quantity, x.l.UnitCost, LineValue(x.l.Quantity, x.l.UnitCost), s.Delivered, s.Invoiced, s.Remaining);
        }).ToList();
        var sup = await db.Suppliers.AsNoTracking().FirstOrDefaultAsync(x => x.SupplierID == o.SupplierID);
        var wh = await db.Warehouses.AsNoTracking().FirstOrDefaultAsync(w => w.WarehouseID == o.WarehouseID);
        string employee = await db.Employees.Where(e => e.EmployeeID == o.EmployeeID).Select(e => e.EmployeeName).FirstOrDefaultAsync() ?? "";
        var notes = await db.StockNotes.AsNoTracking().Where(n => n.PurchaseOrderID == orderId).OrderBy(n => n.StockNoteID)
                            .Select(n => new OrderNoteView(n.StockNoteID, n.NoteNumber, n.NoteDate, n.Status)).ToListAsync();
        return new PurchaseOrderView(o.PurchaseOrderID, o.OrderNumber, o.OrderDate, o.SupplierID, sup is null ? "" : Name(sup.SupplierName, sup.SupplierNameEn, english),
                                     o.WarehouseID, wh is null ? "" : Name(wh.WarehouseName, wh.WarehouseNameEn, english), o.ExpectedDate, o.Status,
                                     o.ApprovedAt, employee, o.Notes, views.Sum(v => v.Quantity), views.Sum(v => v.Received), views.Sum(v => v.Value),
                                     notes, views);
    }
}
