using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modSerials (module 10 of docs/69, docs/119): the end of the warranty against the Python mirror (Vectors.SerialWarranty), and
/// the cases of TestSerials - three serials received (a serial already there refuses the whole batch), two linked to an invoice of two
/// pieces (a third refused), sold to its customer with a warranty of 12 months, a repair inside the warranty that must be finished
/// before it is delivered, the serial back in stock, the delete refused for a sold serial and for one with repairs - with the messages
/// in their order.</summary>
public class SerialTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public SerialService Serials => new(Db, Db.Permissions);
        public int Product, Customer, Invoice;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var p = new Products { ProductCode = "TEST-SER", ProductName = "TEST جوال", SellingPrice = 1000, PurchasePrice = 800,
                                   HasSerial = true, WarrantyMonths = 12 };
            var c = new Customers { CustomerName = "TEST عميل الضمان", AllowCredit = true };
            db.AddRange(p, c);
            db.SaveChanges();
            var inv = new SalesInvoices { InvoiceNumber = "TEST-SER-1", InvoiceDate = DateTime.Today, CustomerID = c.CustomerID, EmployeeID = 1,
                                          PaymentType = "CASH", TotalAmount = 2000, PaidAmount = 2000 };
            db.Add(inv);
            db.SaveChanges();
            db.Add(new SalesInvoiceDetails { SalesInvoiceID = inv.SalesInvoiceID, LineNumber = 1, ProductID = p.ProductID, Quantity = 2,
                                             UnitFactor = 1, UnitPrice = 1000, NetAmount = 2000, LineTotal = 2000, UnitCost = 800 });
            db.SaveChanges();
            (Product, Customer, Invoice) = (p.ProductID, c.CustomerID, inv.SalesInvoiceID);
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_warranty_and_the_serials_typed_are_those_of_the_python_mirror()
    {
        foreach (var (sold, months, until) in Vectors.SerialWarranty)
        {
            Assert.Equal(until, SerialService.WarrantyEnd(sold, months));
        }
        Assert.Equal(["A1", "A2", "A3", "A4"], SerialService.SerialList("A1\r\n  A2 \r\n\r\n\tA3\rA4\n"));
        Assert.Equal("ab1", SerialService.Duplicate(["ab1", "x", "AB1"]));
        Assert.Equal("ENDED", SerialService.WarrantyState("SOLD", DateTime.Today.AddDays(-1), DateTime.Today));
        Assert.Equal("IN", SerialService.WarrantyState("SOLD", DateTime.Today, DateTime.Today));
        Assert.Equal("NONE", SerialService.WarrantyState("SOLD", null, DateTime.Today));
        Assert.Equal("", SerialService.WarrantyState("IN_STOCK", null, DateTime.Today));
    }

    [Fact]
    public async Task Serials_are_received_sold_repaired_and_returned_as_in_access()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        Assert.Equal("اختر الصنف.", (await s.Serials.ReceiveAsync(a, 0, "X", null)).Message);
        Assert.Equal("اكتب الأرقام التسلسلية: رقم في كل سطر.", (await s.Serials.ReceiveAsync(a, s.Product, " \r\n ", null)).Message);
        Assert.Equal("الرقم مكرر في القائمة: A", (await s.Serials.ReceiveAsync(a, s.Product, "A\na", null)).Message);
        var r = await s.Serials.ReceiveAsync(a, s.Product, "TS-001\r\nTS-002\r\nTS-003", null);
        Assert.Equal((SaveStatus.Saved, 3), (r.Status, r.Id));
        Assert.Equal("الرقم مسجل من قبل لهذا الصنف: ts-001", (await s.Serials.ReceiveAsync(a, s.Product, "TS-004\nts-001", null)).Message);

        Assert.Equal("اختر فاتورة البيع.", (await s.Serials.SellAsync(a, 0, s.Product, "TS-001")).Message);
        Assert.Equal("الرقم غير مسجل لهذا الصنف: TS-999", (await s.Serials.SellAsync(a, s.Invoice, s.Product, "TS-999")).Message);
        Assert.Equal("عدد الأرقام أكبر من قطع الصنف الباقية بلا أرقام في الفاتورة (2).",
                     (await s.Serials.SellAsync(a, s.Invoice, s.Product, "TS-001\nTS-002\nTS-003")).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Serials.SellAsync(a, s.Invoice, s.Product, "TS-001\nTS-002")).Status);
        Assert.Equal(0, await s.Serials.PiecesLeftAsync(s.Invoice, s.Product));
        Assert.Equal("الرقم مباع من قبل: TS-001", (await s.Serials.SellAsync(a, s.Invoice, s.Product, "TS-001")).Message);

        var rows = await s.Serials.SerialsAsync(s.Product, false);
        var sold = rows.Single(x => x.SerialNo == "TS-001");
        Assert.Equal(("SOLD", "TEST-SER-1", "TEST عميل الضمان", DateTime.Today.AddMonths(12), "IN"),
                     (sold.Status, sold.SaleNumber, sold.CustomerName, sold.WarrantyUntil!.Value, sold.Warranty));
        Assert.Equal("لا يُحذف رقم مباع: أرجعه للمخزون أولًا.", (await s.Serials.DeleteAsync(a, sold.SerialID)).Message);
        Assert.Equal(sold.SerialID, (await s.Serials.FindAsync(" ts-001 ", false))?.SerialID);

        Assert.Equal("اكتب العطل.", (await s.Serials.OpenRepairAsync(a, sold.SerialID, " ")).Message);
        var rep = await s.Serials.OpenRepairAsync(a, sold.SerialID, "TEST الشاشة");
        Assert.StartsWith("RPR-", rep.Number);
        Assert.True((await s.Serials.RepairsAsync(null, sold.SerialID, false)).Single().InWarranty);
        Assert.Equal("للرقم طلب صيانة لم يُسلَّم بعد.", (await s.Serials.OpenRepairAsync(a, sold.SerialID, "TEST")).Message);
        Assert.Equal("للرقم طلب صيانة لم يُسلَّم بعد.", (await s.Serials.ReturnAsync(a, sold.SerialID, null)).Message);
        Assert.Equal("سلِّم الطلب بعد إنهاء الإصلاح.", (await s.Serials.DeliverRepairAsync(a, rep.Id)).Message);
        Assert.Equal("اكتب نتيجة الإصلاح.", (await s.Serials.FinishRepairAsync(a, rep.Id, "", 0)).Message);
        Assert.Equal("التكلفة لا تكون سالبة.", (await s.Serials.FinishRepairAsync(a, rep.Id, "TEST", -1)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Serials.FinishRepairAsync(a, rep.Id, "TEST تغيير الشاشة", 0)).Status);
        Assert.Equal("لا يُحذف إلا طلب مفتوح.", (await s.Serials.DeleteRepairAsync(a, rep.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Serials.DeliverRepairAsync(a, rep.Id)).Status);

        Assert.Equal(SaveStatus.Saved, (await s.Serials.ReturnAsync(a, sold.SerialID, "TEST")).Status);
        Assert.Equal("الرقم في المخزون من قبل.", (await s.Serials.ReturnAsync(a, sold.SerialID, null)).Message);
        Assert.Equal(1, await s.Serials.PiecesLeftAsync(s.Invoice, s.Product));
        Assert.Equal("للرقم طلبات صيانة، فلا يُحذف.", (await s.Serials.DeleteAsync(a, sold.SerialID)).Message);
        var third = (await s.Serials.SerialsAsync(s.Product, false)).Single(x => x.SerialNo == "TS-003");
        Assert.Equal(SaveStatus.Saved, (await s.Serials.DeleteAsync(a, third.SerialID)).Status);

        await using var db = s.Db.CreateDbContext();
        var back = await db.ProductSerials.SingleAsync(x => x.SerialID == sold.SerialID);
        Assert.Equal(("IN_STOCK", null, "أُرجع من الفاتورة TEST-SER-1: TEST"), (back.Status, back.SalesInvoiceID, back.Notes));
        Assert.Equal(2, await db.ProductSerials.CountAsync(x => x.ProductID == s.Product));
        Assert.Contains(await db.AuditLog.Select(l => l.ActionType).ToListAsync(), x => x == "SERIAL_DELETE");
    }

    [Fact]
    public async Task A_product_not_tracked_takes_no_serials_until_its_setting_is_saved()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        Assert.Equal(SaveStatus.Saved, (await s.Serials.SaveSettingsAsync(a, s.Product, false, 0)).Status);
        Assert.StartsWith("الصنف لا يُتتبع بالرقم التسلسلي", (await s.Serials.ReceiveAsync(a, s.Product, "X1", null)).Message);
        Assert.Equal("مدة الضمان لا تكون سالبة", (await s.Serials.SaveSettingsAsync(a, s.Product, true, -1)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Serials.SaveSettingsAsync(a, s.Product, true, 6)).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Serials.ReceiveAsync(a, s.Product, "X1", null)).Status);
        var p = (await s.Serials.ProductsAsync(false)).Single(x => x.ProductID == s.Product);
        Assert.Equal((true, 6, 1, 0), (p.HasSerial, p.WarrantyMonths, p.InStock, p.Sold));
    }
}
