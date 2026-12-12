using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modBatches (module 5 of docs/69, docs/121): the state of a batch and FEFO against the cases of tools/batch_reference.py, and
/// the cases of TestBatches - three batches received (one expired), a sale of 7 pieces taken first expiry first without the expired
/// one, a return of 3 back to the batches it took the latest expiry first, an adjustment, a transfer, the write-off of the expired
/// batch by a stock issue voucher to the waste party, the delete refused for a batch with moves - with the messages in their order.</summary>
public class BatchTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public BatchService Batches => new(Db, Db.Permissions);
        public int Product;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var p = new Products { ProductCode = "TEST-BAT", ProductName = "TEST لبن", SellingPrice = 8, PurchasePrice = 5, AverageCost = 5,
                                   CurrentQuantity = 12, HasExpiry = true, ExpiryAlertDays = 30 };
            db.Add(p);
            db.SaveChanges();
            Product = p.ProductID;
        }

        /// <summary>A cash sale of `qty` pieces today in the main warehouse; the id of its line.</summary>
        public int Sale(decimal qty)
        {
            using var db = Db.CreateDbContext();
            var inv = new SalesInvoices { InvoiceNumber = "TEST-BAT-" + qty, InvoiceDate = DateTime.Today, CustomerID = 1, EmployeeID = 1,
                                          WarehouseID = 1, PaymentType = "CASH", TotalAmount = qty * 8, PaidAmount = qty * 8 };
            db.Add(inv);
            db.SaveChanges();
            var line = new SalesInvoiceDetails { SalesInvoiceID = inv.SalesInvoiceID, LineNumber = 1, ProductID = Product, Quantity = qty,
                                                 UnitFactor = 1, UnitPrice = 8, NetAmount = qty * 8, LineTotal = qty * 8, UnitCost = 5 };
            db.Add(line);
            db.SaveChanges();
            return line.SalesDetailID;
        }

        public void Return(int salesDetailId, decimal qty)
        {
            using var db = Db.CreateDbContext();
            int invoice = db.SalesInvoiceDetails.Single(d => d.SalesDetailID == salesDetailId).SalesInvoiceID;
            var ret = new SalesReturns { ReturnNumber = "TEST-BRT", ReturnDate = DateTime.Today, SalesInvoiceID = invoice, CustomerID = 1,
                                         EmployeeID = 1, Reason = "TEST" };
            db.Add(ret);
            db.SaveChanges();
            db.Add(new SalesReturnDetails { SalesReturnID = ret.SalesReturnID, SalesDetailID = salesDetailId, ProductID = Product,
                                            Quantity = qty, UnitPrice = 8, ReturnToStock = true });
            db.SaveChanges();
        }

        public async Task<Dictionary<string, decimal>> Remaining() =>
            (await Batches.BatchesAsync(Product, false)).ToDictionary(b => b.BatchNo, b => b.Remaining);

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_state_of_a_batch_and_fefo_are_those_of_the_python_mirror()
    {
        var d = new DateTime(2026, 12, 12);
        Assert.Equal("EXPIRED", BatchService.ExpiryState(5, d.AddDays(-1), d, 30));
        Assert.Equal("NEAR", BatchService.ExpiryState(5, d, d, 30));
        Assert.Equal("NEAR", BatchService.ExpiryState(5, d.AddDays(30), d, 30));
        Assert.Equal("OK", BatchService.ExpiryState(5, d.AddDays(31), d, 30));
        Assert.Equal("EMPTY", BatchService.ExpiryState(0, new DateTime(2020, 1, 1), d, 30));
        Assert.Equal("OK", BatchService.ExpiryState(2, d.AddDays(1), d, 0));
        var batches = new[] { (1, d.AddDays(10), d, 5m), (2, d.AddDays(100), d, 5m), (3, d.AddDays(5), d, 0m),
                              (4, d.AddDays(-1), d.AddDays(-9), 9m), (5, d.AddDays(3), d.AddDays(1), 9m) };
        var (takes, left) = BatchService.Fefo(batches, 12, d.AddHours(10));
        Assert.Equal([(1, 5m), (2, 5m)], takes);
        Assert.Equal(2m, left);
        var (backs, rest) = BatchService.ReturnBack([(1, d.AddDays(10), 5m), (2, d.AddDays(100), 2m)], 3);
        Assert.Equal([(2, 2m), (1, 1m)], backs);
        Assert.Equal(0m, rest);
        Assert.Equal("الكمية أكبر من رصيد التشغيلة (2.5).", BatchService.OverText(2.5m));
    }

    [Fact]
    public async Task Batches_are_received_sold_first_expiry_first_returned_and_written_off_as_in_access()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        var today = DateTime.Today;
        Assert.Equal("اختر الصنف.", (await s.Batches.ReceiveAsync(a, 0, 1, "X", today, null, 1, null)).Message);
        Assert.Equal("اكتب رقم التشغيلة.", (await s.Batches.ReceiveAsync(a, s.Product, 1, " ", today, null, 1, null)).Message);
        Assert.Equal("اكتب تاريخ الانتهاء.", (await s.Batches.ReceiveAsync(a, s.Product, 1, "TB-1", null, null, 1, null)).Message);
        Assert.Equal("تاريخ الإنتاج بعد تاريخ الانتهاء.",
                     (await s.Batches.ReceiveAsync(a, s.Product, 1, "TB-1", today, today.AddDays(1), 1, null)).Message);
        Assert.Equal("الكمية أكبر من صفر.", (await s.Batches.ReceiveAsync(a, s.Product, 1, "TB-1", today, null, 0, null)).Message);
        var tb1 = await s.Batches.ReceiveAsync(a, s.Product, 1, "TB-1", today.AddDays(10), null, 5, null);
        Assert.Equal((SaveStatus.Saved, "TB-1"), (tb1.Status, tb1.Number));
        Assert.Equal(SaveStatus.Saved, (await s.Batches.ReceiveAsync(a, s.Product, 1, "TB-2", today.AddDays(100), null, 5, null)).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Batches.ReceiveAsync(a, s.Product, 1, "TB-0", today.AddDays(-1), null, 2, null)).Status);
        Assert.StartsWith("التشغيلة مسجلة من قبل في هذا المخزن بتاريخ انتهاء آخر: ",
                          (await s.Batches.ReceiveAsync(a, s.Product, 1, "TB-1", today.AddDays(11), null, 1, null)).Message);

        int line = s.Sale(7);
        Assert.Equal(2, await s.Batches.SyncAsync());
        Assert.Equal(0, await s.Batches.SyncAsync());
        Assert.Equal(new Dictionary<string, decimal> { ["TB-1"] = 0, ["TB-2"] = 3, ["TB-0"] = 2 }, await s.Remaining());

        s.Return(line, 3);
        await s.Batches.SyncAsync();
        Assert.Equal(new Dictionary<string, decimal> { ["TB-1"] = 1, ["TB-2"] = 5, ["TB-0"] = 2 }, await s.Remaining());

        var rows = await s.Batches.BatchesAsync(s.Product, false);
        int b1 = rows.Single(b => b.BatchNo == "TB-1").BatchID, b0 = rows.Single(b => b.BatchNo == "TB-0").BatchID;
        Assert.Equal(("NEAR", "EXPIRED"), (rows.Single(b => b.BatchID == b1).State, rows.Single(b => b.BatchID == b0).State));
        Assert.Equal("اكتب كمية التسوية: موجبة للزيادة وسالبة للنقص.", (await s.Batches.AdjustAsync(a, b1, 0, "TEST")).Message);
        Assert.Equal("اكتب سبب التسوية.", (await s.Batches.AdjustAsync(a, b1, -1, " ")).Message);
        Assert.Equal("الكمية أكبر من رصيد التشغيلة (1).", (await s.Batches.AdjustAsync(a, b1, -2, "TEST")).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Batches.AdjustAsync(a, b1, 1, "TEST")).Status);
        Assert.Equal("اختر مخزنًا غير مخزن التشغيلة.", (await s.Batches.TransferAsync(a, b1, 1, 1)).Message);

        Assert.Equal("للتشغيلة حركات غير الاستلام، فلا تُحذف: سوِّها أو أتلفها.", (await s.Batches.DeleteAsync(a, b1)).Message);
        Assert.Equal("الكمية أكبر من رصيد التشغيلة (2).", (await s.Batches.WriteOffAsync(a, b0, 3, "TEST")).Message);
        var off = await s.Batches.WriteOffExpiredAsync(a, 1, confirmStock: true);
        Assert.Equal(SaveStatus.Saved, off.Status);
        Assert.Equal(0m, (await s.Remaining())["TB-0"]);
        Assert.Equal("لا توجد تشغيلات منتهية لها رصيد في هذا المخزن.", (await s.Batches.WriteOffExpiredAsync(a, 1)).Message);

        await using var db = s.Db.CreateDbContext();
        var doc = await db.StockDocuments.SingleAsync(d => d.DocNumber == off.Number);
        Assert.Equal(("ISSUE", "POSTED"), (doc.DocType, doc.Status));
        Assert.Equal(2m, await db.StockDocumentLines.Where(l => l.StockDocumentID == doc.StockDocumentID).SumAsync(l => l.Quantity));
        Assert.Equal(10m, (await db.Products.SingleAsync(p => p.ProductID == s.Product)).CurrentQuantity);
        Assert.Contains(await db.BatchMoves.Select(m => m.MoveType).ToListAsync(), x => x == "WRITE_OFF");
    }

    [Fact]
    public async Task A_product_not_tracked_takes_no_batch_until_its_setting_is_saved()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        Assert.Equal(SaveStatus.Saved, (await s.Batches.SaveSettingsAsync(a, s.Product, false, 30)).Status);
        Assert.StartsWith("الصنف لا يُتتبع بالتشغيلة",
                          (await s.Batches.ReceiveAsync(a, s.Product, 1, "X1", DateTime.Today.AddDays(9), null, 1, null)).Message);
        Assert.Equal("أيام التنبيه لا تكون سالبة", (await s.Batches.SaveSettingsAsync(a, s.Product, true, -1)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Batches.SaveSettingsAsync(a, s.Product, true, 10)).Status);
        var r = await s.Batches.ReceiveAsync(a, s.Product, 1, "X1", DateTime.Today.AddDays(9), null, 4, null);
        Assert.Equal(SaveStatus.Saved, r.Status);
        Assert.Equal(SaveStatus.Saved, (await s.Batches.DeleteAsync(a, r.Id)).Status);
        var p = (await s.Batches.ProductsAsync(false)).Single(x => x.ProductID == s.Product);
        Assert.Equal((true, 10, 0m), (p.HasExpiry, p.AlertDays, p.Remaining));
    }
}
