using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modAging (plan 8, batch 8F-2, docs/99): the cases of TestAging - the age columns, a payment linked to an invoice pays
/// that invoice, no more than the payment, the automatic link to the oldest invoice - and the messages of AllocatePayment in their order.</summary>
public class AgingTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public AgingService Aging => new(Db, Db.Permissions);
        public int Customer, Other, OldInvoice, NewInvoice, OtherInvoice, Payment;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var c = new Customers { CustomerName = "TEST عميل أعمار", AllowCredit = true };
            var o = new Customers { CustomerName = "TEST عميل آخر", AllowCredit = true };
            db.AddRange(c, o);
            db.SaveChanges();
            var old = new SalesInvoices { InvoiceNumber = "TEST-OLD", InvoiceDate = DateTime.Today.AddDays(-100), CustomerID = c.CustomerID,
                                          EmployeeID = 1, TotalAmount = 300, RemainingAmount = 300, DueDate = DateTime.Today.AddDays(-95) };
            var fresh = new SalesInvoices { InvoiceNumber = "TEST-NEW", InvoiceDate = DateTime.Today, CustomerID = c.CustomerID, EmployeeID = 1,
                                            TotalAmount = 200, RemainingAmount = 200, DueDate = DateTime.Today.AddDays(30) };
            var other = new SalesInvoices { InvoiceNumber = "TEST-OTH", InvoiceDate = DateTime.Today, CustomerID = o.CustomerID, EmployeeID = 1,
                                            TotalAmount = 50, RemainingAmount = 50, DueDate = DateTime.Today.AddDays(-10) };
            db.AddRange(old, fresh, other);
            var pay = new CustomerPayments { PaymentNumber = "TEST-PAY", CustomerID = c.CustomerID, PaymentDate = DateTime.Today, Amount = 120,
                                             EmployeeID = 1 };
            db.Add(pay);
            db.SaveChanges();
            (Customer, Other, OldInvoice, NewInvoice, OtherInvoice, Payment) =
                (c.CustomerID, o.CustomerID, old.SalesInvoiceID, fresh.SalesInvoiceID, other.SalesInvoiceID, pay.PaymentID);
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void Age_columns_are_those_of_access()
    {
        Assert.Equal([0, 1, 1, 2, 3, 4], new[] { 0, 1, 30, 31, 61, 91 }.Select(AgingService.AgeColumn));
    }

    [Fact]
    public async Task A_payment_pays_the_oldest_invoice_unless_it_is_linked_to_another()
    {
        using var s = new Store();
        var rows = await s.Aging.AgingAsync("C", DateTime.Today, false, s.Customer);
        // unlinked, the payment pays the oldest due first: 300 - 120 = 180 over 90 days, 200 not due
        Assert.Equal(180m, rows.Single(r => r.DocID == s.OldInvoice).Over90);
        Assert.Equal(200m, rows.Single(r => r.DocID == s.NewInvoice).NotDue);
        Assert.All(rows, r => Assert.Equal(r.OpenAmount, r.NotDue + r.Days30 + r.Days60 + r.Days90 + r.Over90 + r.Credit));
        var party = Assert.Single(AgingService.Parties(rows));
        Assert.Equal((380m, 95), (party.Balance, party.MaxDaysLate));

        // the messages of AllocatePayment, in their order
        Assert.Equal("اختر السند.", await s.Aging.AllocateAsync(TestDb.Admin, "C", 0, s.NewInvoice, 10));
        Assert.Equal("اختر فاتورة آجلة عليها متبقٍ.", await s.Aging.AllocateAsync(TestDb.Admin, "C", s.Payment, 0, 10));
        Assert.Equal("السند والفاتورة لطرفين مختلفين.", await s.Aging.AllocateAsync(TestDb.Admin, "C", s.Payment, s.OtherInvoice, 10));
        Assert.Equal("المبلغ يجب أن يكون أكبر من صفر.", await s.Aging.AllocateAsync(TestDb.Admin, "C", s.Payment, s.NewInvoice, 0));
        Assert.Equal("الباقي غير المربوط من السند 120.00 فقط.", await s.Aging.AllocateAsync(TestDb.Admin, "C", s.Payment, s.NewInvoice, 121));

        // linked to the new invoice, the payment pays it: the old one is late in full
        Assert.Equal("", await s.Aging.AllocateAsync(TestDb.Admin, "C", s.Payment, s.NewInvoice, 120));
        rows = await s.Aging.AgingAsync("C", DateTime.Today, false, s.Customer);
        Assert.Equal(300m, rows.Single(r => r.DocID == s.OldInvoice).Over90);
        Assert.Equal(80m, rows.Single(r => r.DocID == s.NewInvoice).NotDue);
        Assert.Equal("الباقي غير المربوط من السند 0.00 فقط.", await s.Aging.AllocateAsync(TestDb.Admin, "C", s.Payment, s.NewInvoice, 1));
        var (payments, invoices) = await s.Aging.FreeAsync("C", s.Customer);
        Assert.Equal((120m, 0m), (payments.Single().Allocated, payments.Single().Free));
        Assert.Equal([s.OldInvoice, s.NewInvoice], invoices.Select(i => i.InvoiceID));   // by due date
        Assert.Equal(80m, invoices.Single(i => i.InvoiceID == s.NewInvoice).Free);

        // removed, then linked automatically to the oldest due
        var link = Assert.Single(await s.Aging.AllocationsAsync("C", s.Customer));
        Assert.Equal(("TEST-PAY", "TEST-NEW", 120m), (link.PaymentNumber, link.InvoiceNumber, link.Amount));
        Assert.Equal("", await s.Aging.RemoveAsync(TestDb.Admin, "C", link.AllocationID));
        Assert.Equal(("", 1), await s.Aging.AutoAllocateAsync(TestDb.Admin, "C", s.Customer));
        link = Assert.Single(await s.Aging.AllocationsAsync("C", s.Customer));
        Assert.Equal(("TEST-OLD", 120m), (link.InvoiceNumber, link.Amount));
        Assert.Equal(("", 0), await s.Aging.AutoAllocateAsync(TestDb.Admin, "C", s.Customer));

        await using var db = s.Db.CreateDbContext();
        Assert.Equal(["ALLOCATE", "UNALLOCATE", "ALLOCATE"],
                     await db.AuditLog.AsNoTracking().Where(a => a.ActionType == "ALLOCATE" || a.ActionType == "UNALLOCATE")
                             .OrderBy(a => a.LogID).Select(a => a.ActionType).ToListAsync());
    }

    [Fact]
    public async Task The_links_of_supplier_payments_need_their_permission()
    {
        using var s = new Store();
        int id;
        await using (var db = s.Db.CreateDbContext())
        {
            var e = new Employees { EmployeeName = "TEST كاشير أعمار", Username = "testaging", RoleID = 3, IsActive = true };
            db.Add(e);
            await db.SaveChangesAsync();
            id = e.EmployeeID;
        }
        var cashier = new ActingUser(id, "TEST");
        Assert.Equal("لا تملك صلاحية سندات الصرف.", await s.Aging.AllocateAsync(cashier, "S", 1, 1, 1));
        Assert.Equal("لا تملك صلاحية سندات الصرف.", (await s.Aging.AutoAllocateAsync(cashier, "S", 1)).Message);
    }
}
