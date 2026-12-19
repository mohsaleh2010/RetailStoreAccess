using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>The stock documents on the web (plan 8F-2, docs/97): the issue and receipt vouchers of modStockDocs, the delivery and
/// receipt notes of modStockNotes with the order checks and SyncSalesOrder, the stock count of modPurchases / modPurchaseScreens
/// and the manual moves of PostManualStock, with the messages of Access.</summary>
public class StockDocsTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public StockDocsService Docs => new(Db, Db.Permissions);
        public int Rice, Service, Branch, Party, Customer, Supplier;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var rice = new Products { ProductCode = "R1", Barcode = "628100", ProductName = "أرز", SellingPrice = 23, PurchasePrice = 12, AverageCost = 10,
                                      CurrentQuantity = 10 };
            var service = new Products { ProductCode = "SV", ProductName = "توصيل", SellingPrice = 5, TrackStock = false };
            var branch = new Warehouses { WarehouseName = "فرع الشمال", WarehouseType = "BRANCH" };
            var party = new StockParties { PartyName = "قسم الصيانة", PartyType = "DEPARTMENT" };
            var customer = new Customers { CustomerName = "عميل الجملة" };
            var supplier = new Suppliers { SupplierName = "مورد الأرز" };
            db.AddRange(rice, service, branch, party, customer, supplier);
            db.SaveChanges();
            (Rice, Service, Branch, Party, Customer, Supplier) = (rice.ProductID, service.ProductID, branch.WarehouseID, party.StockPartyID,
                                                                  customer.CustomerID, supplier.SupplierID);
            db.InventoryTransactions.Add(new InventoryTransactions { ProductID = rice.ProductID, TransactionTypeID = 8, Quantity = 10, UnitCost = 10,
                                                                     QuantityAfter = 10, ReferenceType = "OPENING", WarehouseID = 1,
                                                                     TransactionDate = DateTime.Today.AddDays(-40) });
            db.SaveChanges();
        }

        public void Dispose() => Db.Dispose();
    }

    private static StockVoucherRequest Voucher(string type, int party, params StockLineInput[] lines) => new(type, 1, party, "صيانة", lines);

    [Fact]
    public async Task An_issue_voucher_leaves_at_the_average_cost_and_its_unpost_puts_the_stock_back()
    {
        using var s = new Store();
        var r = await s.Docs.CreateDocumentAsync(TestDb.Admin, Voucher("ISSUE", s.Party, new StockLineInput(s.Rice, 4)));
        Assert.Equal((SaveStatus.Saved, "SIS-000001"), (r.Status, r.Number));
        Assert.Equal(SaveStatus.Saved, (await s.Docs.PostDocumentAsync(TestDb.Admin, r.Id)).Status);
        await using (var db = s.Db.CreateDbContext())
        {
            var move = await db.InventoryTransactions.SingleAsync(t => t.ReferenceType == "STOCK_DOC");
            Assert.Equal((-4m, 10m, 11, "قسم الصيانة"), (move.Quantity, move.UnitCost, move.TransactionTypeID, move.Notes));
            Assert.Equal(6m, (await db.Products.FindAsync(s.Rice))!.CurrentQuantity);
            Assert.Equal("POSTED", (await db.StockDocuments.FindAsync(r.Id))!.Status);
        }
        Assert.Equal("السند غير موجود أو تم ترحيله.", (await s.Docs.PostDocumentAsync(TestDb.Admin, r.Id)).Message);
        Assert.Equal("تُحذف المسودة فقط. ألغِ ترحيل السند أولًا.", (await s.Docs.DeleteDocumentAsync(TestDb.Admin, r.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.UnpostDocumentAsync(TestDb.Admin, r.Id)).Status);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal(10m, (await db.Products.FindAsync(s.Rice))!.CurrentQuantity);
            Assert.False(await db.InventoryTransactions.AnyAsync(t => t.ReferenceType == "STOCK_DOC"));
            Assert.Equal("DRAFT", (await db.StockDocuments.FindAsync(r.Id))!.Status);
        }
        Assert.Equal("السند ليس مُرحَّلًا.", (await s.Docs.UnpostDocumentAsync(TestDb.Admin, r.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.DeleteDocumentAsync(TestDb.Admin, r.Id)).Status);
    }

    [Fact]
    public async Task A_receipt_voucher_updates_the_average_and_the_checks_are_those_of_access()
    {
        using var s = new Store();
        Assert.Equal("اختر نوع السند: صرف أو استلام.", (await s.Docs.CreateDocumentAsync(TestDb.Admin, Voucher("", s.Party))).Message);
        Assert.Equal("اختر الجهة.", (await s.Docs.CreateDocumentAsync(TestDb.Admin, Voucher("RECEIPT", 0))).Message);
        Assert.Equal("هذا الصنف لا يتابع المخزون، فلا يُصرف ولا يُستلم.",
                     (await s.Docs.CreateDocumentAsync(TestDb.Admin, Voucher("RECEIPT", s.Party, new StockLineInput(s.Service, 1)))).Message);
        var empty = await s.Docs.CreateDocumentAsync(TestDb.Admin, Voucher("RECEIPT", s.Party));
        Assert.Equal("أضف الأصناف وكمياتها أولًا.", (await s.Docs.PostDocumentAsync(TestDb.Admin, empty.Id)).Message);
        var r = await s.Docs.CreateDocumentAsync(TestDb.Admin, Voucher("RECEIPT", s.Party, new StockLineInput(s.Rice, 10, 16)));
        Assert.Equal("SRC-000002", r.Number);      // the empty draft took SRC-000001
        Assert.Equal(SaveStatus.Saved, (await s.Docs.PostDocumentAsync(TestDb.Admin, r.Id)).Status);
        await using var db = s.Db.CreateDbContext();
        var rice = (await db.Products.FindAsync(s.Rice))!;
        Assert.Equal((20m, 13m), (rice.CurrentQuantity, rice.AverageCost));      // (10 x 10 + 10 x 16) / 20
        // an issue over the stock asks first (negative stock allowed by the settings) or is refused
        var big = await s.Docs.CreateDocumentAsync(TestDb.Admin, Voucher("ISSUE", s.Party, new StockLineInput(s.Rice, 50)));
        Assert.NotEqual(SaveStatus.Saved, (await s.Docs.PostDocumentAsync(TestDb.Admin, big.Id)).Status);
    }

    [Fact]
    public async Task A_delivery_note_of_an_order_delivers_it_and_refuses_more_than_what_is_left()
    {
        using var s = new Store();
        int orderId, lineId;
        await using (var db = s.Db.CreateDbContext())
        {
            var order = new SalesOrders { OrderNumber = "SO-000001", OrderDate = DateTime.Today, CustomerID = s.Customer, WarehouseID = 1, Status = "APPROVED",
                                          EmployeeID = 1 };
            db.Add(order);
            await db.SaveChangesAsync();
            var line = new SalesOrderLines { SalesOrderID = order.SalesOrderID, ProductID = s.Rice, Quantity = 5, UnitPrice = 23 };
            db.Add(line);
            await db.SaveChangesAsync();
            (orderId, lineId) = (order.SalesOrderID, line.SalesOrderLineID);
        }
        // a note of an order is made in Access (CreateOrderDeliveryNote); the web edits its lines and posts it
        var r = await s.Docs.CreateNoteAsync(TestDb.Admin, new StockVoucherRequest("DELIVERY", 1, s.Customer, null, []));
        Assert.Equal(SaveStatus.Saved, r.Status);
        await using (var db = s.Db.CreateDbContext())
        {
            (await db.StockNotes.FindAsync(r.Id))!.SalesOrderID = orderId;
            await db.SaveChangesAsync();
        }
        Assert.Equal(SaveStatus.Saved, (await s.Docs.SaveNoteAsync(TestDb.Admin, r.Id, null, [new StockLineInput(s.Rice, 6, 0, lineId)])).Status);
        await using (var db = s.Db.CreateDbContext())
        {
            var noteLine = await db.StockNoteLines.SingleAsync();
            Assert.Equal((23m, lineId), (noteLine.UnitPrice, noteLine.SalesOrderLineID!.Value));    // the price of the customer
        }
        Assert.Equal("الكمية في الإذن أكبر من الباقي في الطلبية: أرز: الباقي 5", (await s.Docs.PostNoteAsync(TestDb.Admin, r.Id)).Message);
        var lines = (await s.Docs.VoucherAsync("note", r.Id, false))!.Lines;
        Assert.Equal(SaveStatus.Saved, (await s.Docs.SaveNoteAsync(TestDb.Admin, r.Id, null,
            lines.Select(l => new StockLineInput(l.ProductID, 5, l.Price, l.OrderLineID)).ToList())).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.PostNoteAsync(TestDb.Admin, r.Id)).Status);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal("DELIVERED", (await db.SalesOrders.FindAsync(orderId))!.Status);
            var move = await db.InventoryTransactions.SingleAsync(t => t.ReferenceType == "STOCK_NOTE");
            Assert.Equal((-5m, 10m, 13), (move.Quantity, move.UnitCost, move.TransactionTypeID));
        }
        Assert.Equal(SaveStatus.Saved, (await s.Docs.UnpostNoteAsync(TestDb.Admin, r.Id)).Status);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal("APPROVED", (await db.SalesOrders.FindAsync(orderId))!.Status);
            var note = (await db.StockNotes.FindAsync(r.Id))!;
            note.Status = "INVOICED";
            await db.SaveChangesAsync();
        }
        Assert.Equal("صدرت فاتورة هذا الإذن، فلا يُلغى ترحيله. اعمل مرتجعًا للفاتورة.", (await s.Docs.UnpostNoteAsync(TestDb.Admin, r.Id)).Message);
    }

    [Fact]
    public async Task A_receipt_note_comes_in_at_its_price_and_updates_the_average()
    {
        using var s = new Store();
        Assert.Equal("اختر المورد.", (await s.Docs.CreateNoteAsync(TestDb.Admin, new StockVoucherRequest("RECEIPT", 1, 0, null, []))).Message);
        var r = await s.Docs.CreateNoteAsync(TestDb.Admin, new StockVoucherRequest("RECEIPT", 1, s.Supplier, null, [new StockLineInput(s.Rice, 10)]));
        Assert.Equal(SaveStatus.Saved, (await s.Docs.PostNoteAsync(TestDb.Admin, r.Id)).Status);
        await using var db = s.Db.CreateDbContext();
        var rice = (await db.Products.FindAsync(s.Rice))!;
        Assert.Equal((20m, 11m), (rice.CurrentQuantity, rice.AverageCost));      // the purchase price 12: (100 + 120) / 20
    }

    [Fact]
    public async Task A_count_of_a_warehouse_takes_its_own_stock_scans_and_posts_the_differences()
    {
        using var s = new Store();
        var c = await s.Docs.CreateCountAsync(TestDb.Admin, 1, null, null);
        Assert.Equal(SaveStatus.Saved, c.Status);
        Assert.StartsWith("يوجد جرد مفتوح لهذا المخزن", (await s.Docs.CreateCountAsync(TestDb.Admin, 1, null, null)).Message);
        var view = (await s.Docs.CountAsync(c.Id, false))!;
        Assert.Equal(10m, view.Lines.Single(l => l.ProductID == s.Rice).SystemQuantity);
        // the branch count of the same product sees the stock of the branch only (0), never Products.CurrentQuantity
        var b = await s.Docs.CreateCountAsync(TestDb.Admin, s.Branch, null, null);
        Assert.Equal(0m, (await s.Docs.CountAsync(b.Id, false))!.Lines.Single(l => l.ProductID == s.Rice).SystemQuantity);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.RefreshCountAsync(TestDb.Admin, b.Id)).Status);
        Assert.Equal(0m, (await s.Docs.CountAsync(b.Id, false))!.Lines.Single(l => l.ProductID == s.Rice).SystemQuantity);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.CancelCountAsync(TestDb.Admin, b.Id)).Status);

        Assert.Equal("لم يتم العثور على منتج بالباركود أو الكود: X9", (await s.Docs.ScanAsync(TestDb.Admin, c.Id, "X9")).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.ScanAsync(TestDb.Admin, c.Id, "7*628100")).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.ScanAsync(TestDb.Admin, c.Id, "R1")).Status);
        var line = (await s.Docs.CountAsync(c.Id, false, differencesOnly: true))!.Lines.Single();
        Assert.Equal((8m, -2m, -20m), (line.ActualQuantity!.Value, line.Difference, line.DifferenceValue));
        Assert.Equal("الكمية الفعلية لا يمكن أن تكون سالبة.", (await s.Docs.SetActualAsync(TestDb.Admin, line.DetailID, -1)).Message);
        var post = await s.Docs.PostCountAsync(TestDb.Admin, c.Id);
        Assert.Equal((SaveStatus.Saved, "تم ترحيل الجرد: 1 تسوية، صافي قيمة الفروقات -20.00"), (post.Status, post.Message));
        await using var db = s.Db.CreateDbContext();
        Assert.Equal(8m, (await db.Products.FindAsync(s.Rice))!.CurrentQuantity);
        Assert.Equal(-2m, (await db.InventoryTransactions.SingleAsync(t => t.ReferenceType == "STOCK_COUNT")).Quantity);
        Assert.Equal("الجرد غير موجود أو تم ترحيله أو إلغاؤه.", (await s.Docs.PostCountAsync(TestDb.Admin, c.Id)).Message);
        Assert.Equal("لا يمكن إلغاء جرد مُرحّل أو ملغى.", (await s.Docs.CancelCountAsync(TestDb.Admin, c.Id)).Message);
    }

    [Fact]
    public async Task A_manual_move_needs_its_reason_and_an_opening_balance_comes_once()
    {
        using var s = new Store();
        Assert.Equal("اكتب سبب الحركة في الملاحظات (مثال: تالف، هدية من المورد).",
                     (await s.Docs.PostManualStockAsync(TestDb.Admin, s.Rice, StockDocsService.TtStockOut, 1, null, "")).Message);
        Assert.StartsWith("الرصيد الافتتاحي يُسجَّل مرة واحدة",
                          (await s.Docs.PostManualStockAsync(TestDb.Admin, s.Rice, StockDocsService.TtOpening, 1, 10, null)).Message);
        Assert.Equal("نوع الحركة غير متاح للإدخال اليدوي.", (await s.Docs.PostManualStockAsync(TestDb.Admin, s.Rice, 7, 1, null, "x")).Message);
        var r = await s.Docs.PostManualStockAsync(TestDb.Admin, s.Rice, StockDocsService.TtStockOut, 2, null, "تالف");
        Assert.Equal((SaveStatus.Saved, "ADJ-000001"), (r.Status, r.Number));
        var opening = await s.Docs.PostManualStockAsync(TestDb.Admin, s.Rice, StockDocsService.TtOpening, 3, 9, null, s.Branch);
        Assert.Equal(SaveStatus.Saved, opening.Status);
        await using var db = s.Db.CreateDbContext();
        var moves = await db.InventoryTransactions.Where(t => t.ReferenceType == "MANUAL").OrderBy(t => t.TransactionID).ToListAsync();
        Assert.Equal([(-2m, 1, "تالف"), (3m, s.Branch, (string?)null)], moves.Select(m => (m.Quantity, m.WarehouseID, m.Notes)));
    }
}
