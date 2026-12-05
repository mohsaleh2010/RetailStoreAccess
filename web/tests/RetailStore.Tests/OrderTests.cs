using System.Net;
using System.Net.Http.Json;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modSalesOrders (customer orders) and modPurchaseOrders (purchase orders and the purchase suggestion) in C# (plan 8,
/// batch 8D-1, docs/94): the cases of TestSalesOrders and TestPurchaseOrders.</summary>
public class OrderTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public SalesOrderService Sales => new(Db, Db.Permissions);
        public PurchaseOrderService Buys => new(Db, Db.Permissions);
        public StockNoteService Notes => new(Db, Db.Permissions);
        public int Product, Customer, Supplier;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var s = new Suppliers { SupplierName = "TEST مورد الأوامر" };
            var c = new Customers { CustomerName = "TEST عميل الطلبيات" };
            db.AddRange(s, c);
            db.SaveChanges();
            var p = new Products { ProductCode = "TEST-SO-P", ProductName = "TEST صنف الطلبيات", SellingPrice = 23, PurchasePrice = 8,
                                   SupplierID = s.SupplierID };
            db.Add(p);
            db.SaveChanges();
            (Product, Customer, Supplier) = (p.ProductID, c.CustomerID, s.SupplierID);
        }

        public async Task StockInAsync(decimal qty, decimal cost)
        {
            await using var db = Db.CreateDbContext();
            await SalesService.ApplyStockMovementAsync(db, TestDb.Admin, Product, qty, 2, cost, "MANUAL", 0, "TEST", 1, recalcAverage: true);
        }

        public async Task<string> StatusAsync(int orderId)
        {
            await using var db = Db.CreateDbContext();
            return (await db.SalesOrders.AsNoTracking().FirstAsync(o => o.SalesOrderID == orderId)).Status;
        }

        public void Dispose() => Db.Dispose();
    }

    private static SalesOrderRequest Order(int customer, params SalesOrderLineInput[] lines) => new(customer, 1, null, "TEST", lines);

    [Fact]
    public async Task An_order_is_reserved_then_delivered_in_parts_and_invoiced()
    {
        using var s = new Store();
        await s.StockInAsync(10, 6);
        var o = await s.Sales.CreateOrderAsync(TestDb.Admin, Order(s.Customer, new SalesOrderLineInput(null, s.Product, 6, 0)));
        Assert.Equal(SaveStatus.Saved, o.Status);
        Assert.StartsWith("SO-", o.Number);
        var view = (await s.Sales.OrderAsync(o.Id, false))!;
        Assert.Equal(23m, view.Lines[0].UnitPrice);                         // a price of 0 takes OrderDefaultPrice

        Assert.Equal(SaveStatus.Saved, (await s.Sales.ApproveAsync(TestDb.Admin, o.Id)).Status);
        Assert.Equal("APPROVED", await s.StatusAsync(o.Id));
        // the 6 are reserved: a second order of 6 is over the free stock (10 - 6)
        var second = await s.Sales.CreateOrderAsync(TestDb.Admin, Order(s.Customer, new SalesOrderLineInput(null, s.Product, 6, 20)));
        var refused = await s.Sales.ApproveAsync(TestDb.Admin, second.Id);
        Assert.NotEqual(SaveStatus.Saved, refused.Status);
        Assert.Contains("اعتماد الطلبية وحجز كمياتها", refused.Message);
        Assert.Contains("محجوزة لطلبيات العملاء", refused.Message);
        Assert.Equal("DRAFT", await s.StatusAsync(second.Id));

        Assert.Equal(SaveStatus.Saved, (await s.Sales.PrepareAsync(TestDb.Admin, o.Id)).Status);
        Assert.Equal("PREPARING", await s.StatusAsync(o.Id));

        // a delivery note with what is left, lowered to 4 (a partial delivery)
        var n1 = await s.Sales.CreateDeliveryNoteAsync(TestDb.Admin, o.Id);
        Assert.Equal(SaveStatus.Saved, n1.Status);
        Assert.Equal("للطلبية إذن تسليم لم يُرحَّل. افتحه من «أذونات الطلبية».",
                     (await s.Sales.CreateDeliveryNoteAsync(TestDb.Admin, o.Id)).Message);
        var note = (await s.Notes.NoteAsync(n1.Id, false))!;
        Assert.Equal((6m, 23m, true), (note.Lines[0].Quantity, note.Lines[0].UnitPrice, note.Lines[0].FromOrder));
        Assert.Equal(o.Id, note.SalesOrderID);
        var line = note.Lines[0];
        Assert.Equal(SaveStatus.Saved, (await s.Notes.SaveNoteLinesAsync(TestDb.Admin, n1.Id,
            [new StockNoteLineInput(line.StockNoteLineID, line.ProductID, 4, line.UnitPrice)])).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Notes.PostNoteAsync(TestDb.Admin, n1.Id)).Status);
        Assert.Equal("PARTIAL", await s.StatusAsync(o.Id));
        Assert.Equal("تعود للمسودة الطلبية المعتمدة أو قيد التجهيز.", (await s.Sales.UnapproveAsync(TestDb.Admin, o.Id)).Message);

        var n2 = await s.Sales.CreateDeliveryNoteAsync(TestDb.Admin, o.Id);
        Assert.Equal(2m, (await s.Notes.NoteAsync(n2.Id, false))!.Lines[0].Quantity);
        Assert.Equal(SaveStatus.Saved, (await s.Notes.PostNoteAsync(TestDb.Admin, n2.Id)).Status);
        Assert.Equal("DELIVERED", await s.StatusAsync(o.Id));
        Assert.Equal("يُنشأ إذن التسليم من طلبية معتمدة لم تُسلَّم كلها.", (await s.Sales.CreateDeliveryNoteAsync(TestDb.Admin, o.Id)).Message);

        Assert.Equal(SaveStatus.Saved, (await s.Notes.InvoiceNoteAsync(TestDb.Admin, n1.Id, new NoteInvoiceRequest("CREDIT", null))).Status);
        Assert.Equal("DELIVERED", await s.StatusAsync(o.Id));
        Assert.Equal(SaveStatus.Saved, (await s.Notes.InvoiceNoteAsync(TestDb.Admin, n2.Id, new NoteInvoiceRequest("CREDIT", null))).Status);
        Assert.Equal("INVOICED", await s.StatusAsync(o.Id));
        view = (await s.Sales.OrderAsync(o.Id, false))!;
        Assert.Equal((6m, 6m, 0m, 2), (view.Lines[0].Delivered, view.Lines[0].Invoiced, view.Lines[0].Remaining, view.StockNotes.Count));
        Assert.Equal("الطلبية مُسلَّمة كلها أو ملغاة من قبل.", (await s.Sales.CancelAsync(TestDb.Admin, o.Id)).Message);

        await using var db = s.Db.CreateDbContext();
        foreach (var action in new[] { "SALES_ORDER_NEW", "SALES_ORDER_APPROVE", "SALES_ORDER_PREPARE", "SALES_ORDER_NOTE" })
        {
            Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == action), action);
        }
    }

    [Fact]
    public async Task Cancel_closes_a_partly_delivered_order_and_delete_takes_a_draft_only()
    {
        using var s = new Store();
        await s.StockInAsync(10, 6);
        var o = await s.Sales.CreateOrderAsync(TestDb.Admin, Order(s.Customer, new SalesOrderLineInput(null, s.Product, 5, 20)));
        await s.Sales.ApproveAsync(TestDb.Admin, o.Id);
        var n = await s.Sales.CreateDeliveryNoteAsync(TestDb.Admin, o.Id);
        Assert.Equal("للطلبية إذن تسليم لم يُرحَّل. رحّله أو احذفه أولًا.", (await s.Sales.CancelAsync(TestDb.Admin, o.Id)).Message);
        Assert.Equal("صدرت من الطلبية أذونات تسليم. احذف المسودات منها، أو ألغِ الطلبية.",
                     (await s.Sales.UnapproveAsync(TestDb.Admin, o.Id)).Message);
        var line = (await s.Notes.NoteAsync(n.Id, false))!.Lines[0];
        await s.Notes.SaveNoteLinesAsync(TestDb.Admin, n.Id, [new StockNoteLineInput(line.StockNoteLineID, line.ProductID, 1, line.UnitPrice)]);
        await s.Notes.PostNoteAsync(TestDb.Admin, n.Id);
        Assert.Equal(SaveStatus.Saved, (await s.Sales.CancelAsync(TestDb.Admin, o.Id)).Status);
        Assert.Equal("CLOSED", await s.StatusAsync(o.Id));
        Assert.Equal("تُحذف المسودة فقط. ألغِ الطلبية المعتمدة بدل حذفها.", (await s.Sales.DeleteAsync(TestDb.Admin, o.Id)).Message);

        // a draft: its lines change on the page, then it is cancelled or deleted
        var d = await s.Sales.CreateOrderAsync(TestDb.Admin, Order(s.Customer, new SalesOrderLineInput(null, s.Product, 1, 20)));
        Assert.Equal("الكمية أكبر من صفر.",
                     (await s.Sales.SaveLinesAsync(TestDb.Admin, d.Id, [new SalesOrderLineInput(null, s.Product, 0, 20)])).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Sales.SaveLinesAsync(TestDb.Admin, d.Id, [])).Status);
        Assert.Equal("أضف الأصناف وكمياتها أولًا.", (await s.Sales.ApproveAsync(TestDb.Admin, d.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Sales.DeleteAsync(TestDb.Admin, d.Id)).Status);
        Assert.Null(await s.Sales.OrderAsync(d.Id, false));
        await using var db = s.Db.CreateDbContext();
        Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "SALES_ORDER_LINE_DELETE"));
        Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "SALES_ORDER_DELETE" && a.RecordID == d.Id.ToString()));
        Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "SALES_ORDER_CANCEL"));
    }

    [Fact]
    public async Task A_purchase_order_is_on_order_then_received_and_invoiced()
    {
        using var s = new Store();
        var o = await s.Buys.CreateOrderAsync(TestDb.Admin, new PurchaseOrderRequest(s.Supplier, 1, DateTime.Today.AddDays(3), "TEST",
                                                                                      [new PurchaseOrderLineInput(null, s.Product, 10, 0)]));
        Assert.Equal(SaveStatus.Saved, o.Status);
        Assert.StartsWith("PO-", o.Number);
        Assert.Equal(8m, (await s.Buys.OrderAsync(o.Id, false))!.Lines[0].UnitCost);   // the purchase price
        Assert.Equal("يعود للمسودة أمر الشراء المعتمد.", (await s.Buys.UnapproveAsync(TestDb.Admin, o.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Buys.ApproveAsync(TestDb.Admin, o.Id)).Status);
        // on order: the suggestion counts it
        await using (var db = s.Db.CreateDbContext())
        {
            var p = await db.Products.FirstAsync(x => x.ProductID == s.Product);
            p.MinimumQuantity = 5;
            await db.SaveChangesAsync();
        }
        Assert.Empty(await s.Buys.SuggestionsAsync(false));                // 0 + 10 on order > 5

        var n = await s.Buys.CreateReceiptNoteAsync(TestDb.Admin, o.Id);
        Assert.Equal(SaveStatus.Saved, n.Status);
        Assert.Equal(SaveStatus.Saved, (await s.Notes.PostNoteAsync(TestDb.Admin, n.Id)).Status);
        var view = (await s.Buys.OrderAsync(o.Id, false))!;
        Assert.Equal(("RECEIVED", 10m, 0m), (view.Status, view.Received, view.Lines[0].Remaining));
        Assert.Equal("يُنشأ إذن الاستلام من أمر شراء معتمد لم يُستلم كله.", (await s.Buys.CreateReceiptNoteAsync(TestDb.Admin, o.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Notes.InvoiceNoteAsync(TestDb.Admin, n.Id, new NoteInvoiceRequest("CREDIT", "TEST-PO-1"))).Status);
        Assert.Equal("INVOICED", (await s.Buys.OrderAsync(o.Id, false))!.Status);
        Assert.Equal("أمر الشراء مستلم كله أو ملغى من قبل.", (await s.Buys.CancelAsync(TestDb.Admin, o.Id)).Message);

        var d = await s.Buys.CreateOrderAsync(TestDb.Admin, new PurchaseOrderRequest(s.Supplier, 1, null, null, []));
        Assert.Equal("أضف الأصناف وكمياتها أولًا.", (await s.Buys.ApproveAsync(TestDb.Admin, d.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Buys.CancelAsync(TestDb.Admin, d.Id)).Status);
        Assert.Equal("CANCELLED", (await s.Buys.OrderAsync(d.Id, false))!.Status);
        Assert.Equal("اختر المورد.", (await s.Buys.CreateOrderAsync(TestDb.Admin, new PurchaseOrderRequest(0, 1, null, null, []))).Message);
    }

    [Fact]
    public async Task The_suggestion_makes_one_draft_per_supplier_and_skips_a_product_without_one()
    {
        using var s = new Store();
        await s.StockInAsync(2, 6);
        int orphan;
        await using (var db = s.Db.CreateDbContext())
        {
            var p = await db.Products.FirstAsync(x => x.ProductID == s.Product);
            p.MinimumQuantity = 5;
            var o = new Products { ProductCode = "TEST-SO-ORPHAN", ProductName = "TEST صنف بلا مورد", MinimumQuantity = 3, ReorderQuantity = 7 };
            db.Add(o);
            await db.SaveChangesAsync();
            orphan = o.ProductID;
        }
        Assert.Equal((8m, 0m), (PurchaseOrderService.SuggestQty(2, 0, 5, 0), PurchaseOrderService.SuggestQty(6, 0, 5, 0)));
        Assert.Equal(7m, PurchaseOrderService.SuggestQty(0, 0, 3, 7));
        var rows = await s.Buys.SuggestionsAsync(false);
        Assert.Equal(8m, rows.Single(r => r.ProductID == s.Product).SuggestQty);
        Assert.Equal(7m, rows.Single(r => r.ProductID == orphan).SuggestQty);

        Assert.Equal("اختر المخزن الذي يستلم.", (await s.Buys.CreateSuggestedOrdersAsync(TestDb.Admin, 0)).Message);
        var r = await s.Buys.CreateSuggestedOrdersAsync(TestDb.Admin, 1);
        Assert.Equal((SaveStatus.Saved, 1, 1), (r.Status, r.Created, r.Skipped));
        var order = (await s.Buys.OrderAsync(r.LastOrderID, false))!;
        Assert.Equal(("DRAFT", s.Supplier, "اقتراح الشراء"), (order.Status, order.SupplierID, order.Notes));
        Assert.Equal((s.Product, 8m, 8m), (order.Lines.Single().ProductID, order.Lines.Single().Quantity, order.Lines.Single().UnitCost));
        // the product is in a draft now; the orphan is still skipped
        var again = await s.Buys.CreateSuggestedOrdersAsync(TestDb.Admin, 1);
        Assert.Equal((SaveStatus.Saved, 0, 1), (again.Status, again.Created, again.Skipped));
        await using (var db = s.Db.CreateDbContext())
        {
            (await db.Products.FirstAsync(x => x.ProductID == orphan)).IsActive = false;
            await db.SaveChangesAsync();
            Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "PURCHASE_SUGGEST"));
        }
        Assert.Equal("لا توجد أصناف وصلت لحد إعادة الطلب (أو هي في مسودات أوامر).",
                     (await s.Buys.CreateSuggestedOrdersAsync(TestDb.Admin, 1)).Message);
    }

    [Fact]
    public async Task The_orders_api_names_its_operations()
    {
        using var host = new ApiHost();
        var client = await host.AdminAsync();
        int supplier, product;
        await using (var db = host.Db.CreateDbContext())
        {
            var s = new Suppliers { SupplierName = "TEST مورد API" };
            var p = new Products { ProductCode = "TEST-PO-API", ProductName = "TEST صنف API", PurchasePrice = 4 };
            db.AddRange(s, p);
            db.SaveChanges();
            (supplier, product) = (s.SupplierID, p.ProductID);
        }
        var created = await client.PostAsJsonAsync("/api/v1/purchase-orders",
            new { SupplierID = supplier, WarehouseID = 1, Lines = new[] { new { ProductID = product, Quantity = 3, UnitCost = 0 } } });
        Assert.Equal(HttpStatusCode.Created, created.StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await client.GetAsync("/api/v1/sales-orders")).StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await client.GetAsync("/api/v1/purchase-orders/suggestion")).StatusCode);
        var refused = await client.PostAsync("/api/v1/sales-orders/999999/approve", null);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, refused.StatusCode);
    }
}
