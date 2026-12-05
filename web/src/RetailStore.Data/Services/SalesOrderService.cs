using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Sales;

namespace RetailStore.Data.Services;

/// <summary>A line of an order on the page: SalesOrderLineID = an existing line, null = a new one; UnitPrice 0 = the price it
/// starts with (OrderDefaultPrice).</summary>
public sealed record SalesOrderLineInput(int? SalesOrderLineID, int ProductID, decimal Quantity, decimal UnitPrice);

/// <summary>A new draft order (modSalesOrders.CreateSalesOrder) with its lines.</summary>
public sealed record SalesOrderRequest(int CustomerID, int WarehouseID, DateTime? RequiredDate, string? Notes,
                                       IReadOnlyList<SalesOrderLineInput> Lines);

/// <summary>A line with what was delivered (posted delivery notes), invoiced and what is left (qrySalesOrderLineStatus);
/// Available = the free stock of the order's warehouse (its stock less the other open orders).</summary>
public sealed record SalesOrderLineView(int SalesOrderLineID, int ProductID, string ProductCode, string ProductName, string UnitName,
                                        decimal Quantity, decimal UnitPrice, decimal Value, decimal Delivered, decimal Invoiced,
                                        decimal Remaining, decimal Available);

/// <summary>A delivery or receipt note made from an order.</summary>
public sealed record OrderNoteView(int StockNoteID, string NoteNumber, DateTime NoteDate, string Status);

public sealed record SalesOrderView(int SalesOrderID, string OrderNumber, DateTime OrderDate, int CustomerID, string CustomerName,
                                    int WarehouseID, string WarehouseName, string? RepName, DateTime? RequiredDate, string Status,
                                    DateTime? ApprovedAt, DateTime? PreparedAt, string EmployeeName, string? Notes,
                                    decimal Quantity, decimal Delivered, decimal Value, string? QuotationNumber,
                                    List<OrderNoteView> StockNotes, List<SalesOrderLineView> Lines);

public sealed record SalesOrderRow(int SalesOrderID, string OrderNumber, DateTime OrderDate, DateTime? RequiredDate, string CustomerName,
                                   string WarehouseName, string Status, int LineCount, decimal Quantity, decimal Delivered, decimal Value);

/// <summary>The customer orders (modSalesOrders, docs/62) on the web (plan 8, batch 8D-1, docs/94): the same checks, their order
/// and their Arabic messages, the same rows and audit lines. An order is a draft, approved (its quantities are reserved in its
/// warehouse: the free stock must cover it), prepared, then delivered by delivery notes made from it (StockNoteService posts them
/// and keeps the order in step, SyncSalesOrder), cancelled or closed. The screen checks of frmSalesOrder come first: the screen
/// may be opened (CanOpenScreen) and the action is allowed (CanScreenAction ADD / EDIT / DELETE).</summary>
public sealed class SalesOrderService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string OrderForm = "frmSalesOrder";

    private SalesService Sales => new(factory, permissions);

    private static string Name(string arabic, string? english, bool inEnglish) => SalesService.Name(arabic, english, inEnglish);

    private const string NoPermission = "ليست لديك صلاحية طلبيات العملاء.";
    private const string DraftLinesOnly = "تُعدَّل أسطر المسودة فقط. أعد الطلبية لمسودة أولًا.";

    /// <summary>The screen (CanOpenScreen, then CanScreenAction of the button), then HasPermission("SALES_ORDERS").</summary>
    private async Task<string> PermissionAsync(int employeeId, ScreenAction action, string key = "SALES_ORDERS", string refused = NoPermission)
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

    /// <summary>modSalesOrders.OrderIsOpen.</summary>
    public static bool IsOpen(string status) => StockNoteService.OpenSalesOrder.Contains(status);

    /// <summary>modSalesOrders.OrderStatusName.</summary>
    public static string StatusName(string status) => status switch
    {
        "DRAFT" => "مسودة",
        "APPROVED" => "معتمدة ومحجوزة",
        "PREPARING" => "قيد التجهيز",
        "PARTIAL" => "مُسلَّمة جزئيًا",
        "DELIVERED" => "مُسلَّمة كلها، لم تُفوتر كلها",
        "INVOICED" => "مُسلَّمة ومفوترة",
        "CANCELLED" => "ملغاة",
        "CLOSED" => "مغلقة بعد تسليم جزء منها",
        _ => status,
    };

    private static Task<int> NoteCountAsync(RetailDbContext db, int orderId, bool onlyDrafts = false) =>
        db.StockNotes.CountAsync(n => n.SalesOrderID == orderId && (!onlyDrafts || n.Status == "DRAFT"));

    /// <summary>modSalesReps.SalesRepFor: the rep of the open rep day, else the active rep of the customer, else the user's.</summary>
    private static async Task<int?> RepForAsync(RetailDbContext db, ActingUser user, int customerId) =>
        user.RepDay?.SalesRepID ?? await RepService.SalesRepForAsync(db, customerId, user.EmployeeID);

    /// <summary>The price a new line starts with (SalesOrderLineBeforeUpdate: a price of 0 takes OrderDefaultPrice): the order's
    /// customer and rep; for a new order, the customer chosen and his rep.</summary>
    public async Task<decimal> StartPriceAsync(ActingUser user, int orderId, int customerId, int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.Products.AnyAsync(p => p.ProductID == productId))
        {
            return 0;
        }
        var o = orderId > 0 ? await db.SalesOrders.AsNoTracking().FirstOrDefaultAsync(x => x.SalesOrderID == orderId) : null;
        if (o is not null)
        {
            return await RepService.OrderDefaultPriceAsync(db, o.CustomerID, o.SalesRepID, productId);
        }
        return customerId == 0 ? 0 : await RepService.OrderDefaultPriceAsync(db, customerId, await RepForAsync(db, user, customerId), productId);
    }

    /// <summary>modSalesOrders.CreateSalesOrder, then its lines (SalesOrderLineBeforeUpdate checks each line with
    /// SalesOrderLineProblem and gives a price of 0 its OrderDefaultPrice).</summary>
    public async Task<StockResult> CreateOrderAsync(ActingUser user, SalesOrderRequest req)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await StockNoteService.PartyIsActiveAsync(db, "DELIVERY", req.CustomerID))
        {
            msg = "اختر العميل.";
        }
        else if (!await db.Warehouses.AnyAsync(w => w.IsActive && w.WarehouseID == req.WarehouseID))
        {
            msg = "اختر المخزن.";
        }
        if (msg.Length == 0)
        {
            msg = await LinesProblemAsync(db, req.Lines);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        int? rep = await RepForAsync(db, user, req.CustomerID);
        await using var tx = await db.Database.BeginTransactionAsync();
        var o = new SalesOrders
        {
            OrderNumber = await NumberSequences.NextNumberAsync(db, "SALES_ORDER"), OrderDate = DateTime.Now,
            CustomerID = req.CustomerID, WarehouseID = req.WarehouseID, SalesRepID = rep, RequiredDate = req.RequiredDate?.Date,
            Status = "DRAFT", EmployeeID = user.EmployeeID, Notes = SalesService.Clip(req.Notes?.Trim(), 255) is { Length: > 0 } t ? t : null,
        };
        db.SalesOrders.Add(o);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "SALES_ORDER_NEW", "SalesOrders", o.SalesOrderID.ToString());
        await db.SaveChangesAsync();
        await WriteLinesAsync(db, user, o, req.Lines);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", o.SalesOrderID, o.OrderNumber);
    }

    private static async Task<string> LinesProblemAsync(RetailDbContext db, IReadOnlyList<SalesOrderLineInput> lines)
    {
        foreach (var l in lines)
        {
            var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == l.ProductID);
            string problem = RepService.LineProblem(p, l.Quantity, l.UnitPrice);
            if (problem.Length > 0)
            {
                return problem;
            }
        }
        return "";
    }

    /// <summary>The lines of a draft (frmSalesOrderLines: «تُعدَّل أسطر المسودة فقط», each line checked, AuditFormBefore /
    /// AuditFormAfter; SalesOrderRemoveLine for a line left out: SALES_ORDER_LINE_DELETE).</summary>
    public async Task<StockResult> SaveLinesAsync(ActingUser user, int orderId, IReadOnlyList<SalesOrderLineInput> lines)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.SalesOrders.FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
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

    private static async Task WriteLinesAsync(RetailDbContext db, ActingUser user, SalesOrders o, IReadOnlyList<SalesOrderLineInput> lines)
    {
        var current = await db.SalesOrderLines.Where(x => x.SalesOrderID == o.SalesOrderID).ToListAsync();
        var kept = lines.Where(l => l.SalesOrderLineID is not null).Select(l => l.SalesOrderLineID!.Value).ToHashSet();
        foreach (var gone in current.Where(c => !kept.Contains(c.SalesOrderLineID)))
        {
            var snapshot = Audit.Snapshot("SalesOrderLines", gone);
            db.SalesOrderLines.Remove(gone);
            await db.SaveChangesAsync();
            await LineAudit.DeletedAsync(db, user, "SALES_ORDER_LINE_DELETE", "SalesOrderLines", gone.SalesOrderLineID, snapshot);
        }
        foreach (var l in lines)
        {
            decimal price = l.UnitPrice == 0 ? await RepService.OrderDefaultPriceAsync(db, o.CustomerID, o.SalesRepID, l.ProductID) : l.UnitPrice;
            var row = current.FirstOrDefault(c => c.SalesOrderLineID == l.SalesOrderLineID);
            if (row is null)
            {
                row = new SalesOrderLines { SalesOrderID = o.SalesOrderID, ProductID = l.ProductID, Quantity = l.Quantity, UnitPrice = price };
                db.SalesOrderLines.Add(row);
                await db.SaveChangesAsync();
                await LineAudit.AddedAsync(db, user, "SalesOrderLines", row.SalesOrderLineID, row);
            }
            else if (row.ProductID != l.ProductID || row.Quantity != l.Quantity || row.UnitPrice != price)
            {
                var before = Audit.Snapshot("SalesOrderLines", row);
                row.ProductID = l.ProductID;
                row.Quantity = l.Quantity;
                row.UnitPrice = price;
                await db.SaveChangesAsync();
                await LineAudit.EditedAsync(db, user, "EDIT", "SalesOrderLines", row.SalesOrderLineID, before, row);
            }
        }
    }

    /// <summary>modSalesOrders.ApproveSalesOrder: the free stock of the warehouse (its stock less the other open orders) must
    /// cover the order; from now on it is reserved. confirmStock = the user answered yes to the question on the stock.</summary>
    public async Task<StockResult> ApproveAsync(ActingUser user, int orderId, bool confirmStock = false)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.SalesOrders.FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
        if (o is null || o.Status != "DRAFT")
        {
            return StockResult.Refused("تُعتمد الطلبية وهي مسودة.");
        }
        if (!await StockNoteService.PartyIsActiveAsync(db, "DELIVERY", o.CustomerID))
        {
            return StockResult.Refused("العميل غير موجود أو غير نشط.");
        }
        msg = await PurchaseService.WarehouseProblemAsync(db, o.WarehouseID);
        var lines = await db.SalesOrderLines.AsNoTracking().Where(x => x.SalesOrderID == orderId).OrderBy(x => x.SalesOrderLineID).ToListAsync();
        if (msg.Length == 0)
        {
            msg = await LinesProblemAsync(db, lines.Select(l => new SalesOrderLineInput(l.SalesOrderLineID, l.ProductID, l.Quantity, l.UnitPrice)).ToList());
            if (msg.Length == 0 && lines.Count == 0)
            {
                msg = "أضف الأصناف وكمياتها أولًا.";
            }
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        const string operation = "اعتماد الطلبية وحجز كمياتها";
        var settings = await SettingsReader.ReadAsync(db);
        var ids = lines.Select(l => l.ProductID).Distinct().ToList();
        var products = await db.Products.AsNoTracking().Where(p => ids.Contains(p.ProductID)).ToDictionaryAsync(p => p.ProductID);
        var stock = await Sales.CheckStockAsync(db, settings, user.EmployeeID, lines.Select(l => (products[l.ProductID], l.Quantity)).ToList(),
                                                o.WarehouseID, operation, orderId);
        if (stock.Status == SaveStatus.Refused || (stock.Status == SaveStatus.NeedsConfirmation && !confirmStock))
        {
            return new StockResult(stock.Status, stock.Message);
        }
        if (stock.ShortList.Length > 0)
        {
            Audit.LogAction(db, user, "NEGATIVE_STOCK", "Products", "",
                            stock.Status == SaveStatus.Saved ? stock.Message : operation + " - approved by user:" + stock.ShortList);
        }
        o.Status = "APPROVED";
        o.ApprovedAt = DateTime.Now;
        Audit.LogAction(db, user, "SALES_ORDER_APPROVE", "SalesOrders", orderId.ToString());
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", orderId, o.OrderNumber);
    }

    /// <summary>modSalesOrders.PrepareSalesOrder: APPROVED -> PREPARING (the warehouse is picking it).</summary>
    public async Task<StockResult> PrepareAsync(ActingUser user, int orderId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.SalesOrders.FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
        if (o is null || o.Status != "APPROVED")
        {
            return StockResult.Refused("يبدأ تجهيز الطلبية المعتمدة.");
        }
        o.Status = "PREPARING";
        o.PreparedAt = DateTime.Now;
        Audit.LogAction(db, user, "SALES_ORDER_PREPARE", "SalesOrders", orderId.ToString());
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", orderId, o.OrderNumber);
    }

    /// <summary>modSalesOrders.UnapproveSalesOrder: back to a draft (its lines can be changed again) while no delivery note was
    /// made from it.</summary>
    public async Task<StockResult> UnapproveAsync(ActingUser user, int orderId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.SalesOrders.FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
        string st = o?.Status ?? "";
        if (st != "APPROVED" && st != "PREPARING")
        {
            return StockResult.Refused("تعود للمسودة الطلبية المعتمدة أو قيد التجهيز.");
        }
        if (await NoteCountAsync(db, orderId) > 0)
        {
            return StockResult.Refused("صدرت من الطلبية أذونات تسليم. احذف المسودات منها، أو ألغِ الطلبية.");
        }
        var before = Audit.Snapshot("SalesOrders", o!);
        o!.Status = "DRAFT";
        o.ApprovedAt = null;
        o.PreparedAt = null;
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "SALES_ORDER_UNAPPROVE", "SalesOrders", orderId, before, o);
        return new StockResult(SaveStatus.Saved, "", orderId, o.OrderNumber);
    }

    /// <summary>modSalesOrders.CancelSalesOrder: what is left is no longer reserved; an order delivered in part is CLOSED (its notes
    /// stay as they are).</summary>
    public async Task<StockResult> CancelAsync(ActingUser user, int orderId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.SalesOrders.FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
        string st = o?.Status ?? "";
        if (st != "DRAFT" && !IsOpen(st))
        {
            return StockResult.Refused("الطلبية مُسلَّمة كلها أو ملغاة من قبل.");
        }
        if (await NoteCountAsync(db, orderId, true) > 0)
        {
            return StockResult.Refused("للطلبية إذن تسليم لم يُرحَّل. رحّله أو احذفه أولًا.");
        }
        decimal delivered = (await StockNoteService.SalesOrderLinesAsync(db, orderId, null)).Sum(l => l.Delivered);
        var before = Audit.Snapshot("SalesOrders", o!);
        o!.Status = delivered > 0 ? "CLOSED" : "CANCELLED";
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "SALES_ORDER_CANCEL", "SalesOrders", orderId, before, o);
        return new StockResult(SaveStatus.Saved, "", orderId, o.OrderNumber);
    }

    /// <summary>modSalesOrders.DeleteSalesOrder: a draft only; its lines go with it, and the quotation it was made from is issued
    /// again (modQuotations.QuotationOrderDeleted).</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int orderId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.SalesOrders.FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
        if (o is null || o.Status != "DRAFT" || await NoteCountAsync(db, orderId) > 0)
        {
            return StockResult.Refused("تُحذف المسودة فقط. ألغِ الطلبية المعتمدة بدل حذفها.");
        }
        var snapshot = Audit.Snapshot("SalesOrders", o);
        await using var tx = await db.Database.BeginTransactionAsync();
        foreach (var q in await db.Quotations.Where(x => x.SalesOrderID == orderId).ToListAsync())
        {
            q.Status = "ISSUED";
            q.SalesOrderID = null;
        }
        db.SalesOrderLines.RemoveRange(await db.SalesOrderLines.Where(x => x.SalesOrderID == orderId).ToListAsync());
        db.SalesOrders.Remove(o);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "SALES_ORDER_DELETE", "SalesOrders", orderId, snapshot);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", orderId, o.OrderNumber);
    }

    /// <summary>modSalesOrders.CreateOrderDeliveryNote: a draft delivery note from the warehouse of the order with what is left of
    /// each line, at the order price (CreateStockNote, then the lines with their SalesOrderLineID). The user may lower the
    /// quantities (a partial delivery) on the note before posting it. Id of the result = the note.</summary>
    public async Task<StockResult> CreateDeliveryNoteAsync(ActingUser user, int orderId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit, "STOCK_NOTES", "ليست لديك صلاحية أذونات التسليم والاستلام.");
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.SalesOrders.AsNoTracking().FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
        if (o is null || !IsOpen(o.Status))
        {
            return StockResult.Refused("يُنشأ إذن التسليم من طلبية معتمدة لم تُسلَّم كلها.");
        }
        if (await NoteCountAsync(db, orderId, true) > 0)
        {
            return StockResult.Refused("للطلبية إذن تسليم لم يُرحَّل. افتحه من «أذونات الطلبية».");
        }
        var left = (await StockNoteService.SalesOrderLinesAsync(db, orderId, null)).Where(l => l.Remaining > 0).OrderBy(l => l.LineID).ToList();
        if (left.Count == 0)
        {
            return StockResult.Refused("سُلِّمت كل أصناف الطلبية.");
        }
        var prices = await db.SalesOrderLines.AsNoTracking().Where(x => x.SalesOrderID == orderId)
                             .ToDictionaryAsync(x => x.SalesOrderLineID, x => x.UnitPrice);
        // CreateStockNote
        if (!await db.Warehouses.AnyAsync(w => w.IsActive && w.WarehouseID == o.WarehouseID))
        {
            return StockResult.Refused("اختر المخزن.");
        }
        if (!await StockNoteService.PartyIsActiveAsync(db, "DELIVERY", o.CustomerID))
        {
            return StockResult.Refused("اختر العميل.");
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var n = new StockNotes
        {
            NoteNumber = await NumberSequences.NextNumberAsync(db, "DELIVERY_NOTE"), NoteType = "DELIVERY", NoteDate = DateTime.Now,
            WarehouseID = o.WarehouseID, CustomerID = o.CustomerID, Status = "DRAFT", EmployeeID = user.EmployeeID,
            Notes = "الطلبية " + o.OrderNumber, SalesOrderID = orderId,
        };
        db.StockNotes.Add(n);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "STOCK_NOTE_NEW", "StockNotes", n.StockNoteID.ToString());
        foreach (var l in left)
        {
            db.StockNoteLines.Add(new StockNoteLines
            {
                StockNoteID = n.StockNoteID, ProductID = l.ProductID, Quantity = l.Remaining, UnitPrice = prices[l.LineID], UnitCost = 0,
                SalesOrderLineID = l.LineID,
            });
        }
        Audit.LogAction(db, user, "SALES_ORDER_NOTE", "SalesOrders", orderId.ToString(), "Note=" + n.StockNoteID);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", n.StockNoteID, n.NoteNumber);
    }

    // ------------------------------------------------------------------ lists

    /// <summary>The value of an order line (SalesOrderShow: Quantity * UnitPrice), also for the draft lines of the page.</summary>
    public static decimal LineValue(decimal qty, decimal price) => Math.Round(qty * price, 4, MidpointRounding.ToEven);

    /// <summary>The orders, newest first (SalesOrderListRefresh): a status (empty = all).</summary>
    public async Task<List<SalesOrderRow>> OrdersAsync(string? status, bool english, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = db.SalesOrders.AsNoTracking().AsQueryable();
        if (!string.IsNullOrWhiteSpace(status))
        {
            q = q.Where(o => o.Status == status);
        }
        var rows = await q.OrderByDescending(o => o.SalesOrderID).Take(take).ToListAsync();
        var ids = rows.Select(r => r.SalesOrderID).ToList();
        var lines = await db.SalesOrderLines.AsNoTracking().Where(l => ids.Contains(l.SalesOrderID)).ToListAsync();
        var delivered = await (from nl in db.StockNoteLines.AsNoTracking()
                               join n in db.StockNotes.AsNoTracking() on nl.StockNoteID equals n.StockNoteID
                               where n.Status != "DRAFT" && n.SalesOrderID != null && ids.Contains(n.SalesOrderID.Value) && nl.SalesOrderLineID != null
                               select new { Order = n.SalesOrderID!.Value, nl.Quantity }).ToListAsync();
        var customers = await db.Customers.AsNoTracking().ToDictionaryAsync(c => c.CustomerID, c => Name(c.CustomerName, c.CustomerNameEn, english));
        var warehouses = await db.Warehouses.AsNoTracking().ToDictionaryAsync(w => w.WarehouseID, w => Name(w.WarehouseName, w.WarehouseNameEn, english));
        return rows.Select(r =>
        {
            var mine = lines.Where(l => l.SalesOrderID == r.SalesOrderID).ToList();
            return new SalesOrderRow(r.SalesOrderID, r.OrderNumber, r.OrderDate, r.RequiredDate, customers.GetValueOrDefault(r.CustomerID, ""),
                                     warehouses.GetValueOrDefault(r.WarehouseID, ""), r.Status, mine.Count, mine.Sum(l => l.Quantity),
                                     delivered.Where(d => d.Order == r.SalesOrderID).Sum(d => d.Quantity),
                                     mine.Sum(l => LineValue(l.Quantity, l.UnitPrice)));
        }).ToList();
    }

    /// <summary>One order with its lines and its notes (SalesOrderShow).</summary>
    public async Task<SalesOrderView?> OrderAsync(int orderId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var o = await db.SalesOrders.AsNoTracking().FirstOrDefaultAsync(x => x.SalesOrderID == orderId);
        if (o is null)
        {
            return null;
        }
        var status = (await StockNoteService.SalesOrderLinesAsync(db, orderId, null)).ToDictionary(l => l.LineID);
        var units = await db.Units.AsNoTracking().ToDictionaryAsync(u => u.UnitID);
        var lines = await (from l in db.SalesOrderLines.AsNoTracking()
                           join p in db.Products on l.ProductID equals p.ProductID
                           where l.SalesOrderID == orderId
                           orderby l.SalesOrderLineID
                           select new { l, p }).ToListAsync();
        var views = new List<SalesOrderLineView>();
        foreach (var x in lines)
        {
            var s = status[x.l.SalesOrderLineID];
            decimal available = await SalesService.AvailableQtyAsync(db, x.p.ProductID, o.WarehouseID)
                                - await SalesService.ReservedQtyAsync(db, x.p.ProductID, o.WarehouseID, orderId);
            views.Add(new SalesOrderLineView(x.l.SalesOrderLineID, x.p.ProductID, x.p.ProductCode, Name(x.p.ProductName, x.p.ProductNameEn, english),
                                             units.TryGetValue(x.p.UnitID, out var u) ? Name(u.UnitName, u.UnitNameEn, english) : "",
                                             x.l.Quantity, x.l.UnitPrice, LineValue(x.l.Quantity, x.l.UnitPrice), s.Delivered, s.Invoiced,
                                             s.Remaining, available));
        }
        var c = await db.Customers.AsNoTracking().FirstOrDefaultAsync(x => x.CustomerID == o.CustomerID);
        var wh = await db.Warehouses.AsNoTracking().FirstOrDefaultAsync(w => w.WarehouseID == o.WarehouseID);
        var rep = o.SalesRepID is { } r ? await db.SalesReps.AsNoTracking().FirstOrDefaultAsync(x => x.SalesRepID == r) : null;
        string employee = await db.Employees.Where(e => e.EmployeeID == o.EmployeeID).Select(e => e.EmployeeName).FirstOrDefaultAsync() ?? "";
        string? quotation = await db.Quotations.Where(q => q.SalesOrderID == orderId).Select(q => q.QuotationNumber).FirstOrDefaultAsync();
        var notes = await db.StockNotes.AsNoTracking().Where(n => n.SalesOrderID == orderId).OrderBy(n => n.StockNoteID)
                            .Select(n => new OrderNoteView(n.StockNoteID, n.NoteNumber, n.NoteDate, n.Status)).ToListAsync();
        return new SalesOrderView(o.SalesOrderID, o.OrderNumber, o.OrderDate, o.CustomerID, c is null ? "" : Name(c.CustomerName, c.CustomerNameEn, english),
                                  o.WarehouseID, wh is null ? "" : Name(wh.WarehouseName, wh.WarehouseNameEn, english),
                                  rep is null ? null : Name(rep.RepName, rep.RepNameEn, english), o.RequiredDate, o.Status, o.ApprovedAt,
                                  o.PreparedAt, employee, o.Notes, views.Sum(v => v.Quantity), views.Sum(v => v.Delivered),
                                  views.Sum(v => v.Value), quotation, notes, views);
    }
}
