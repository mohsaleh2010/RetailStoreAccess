using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modCheque and the advance vouchers of modCash / modPayroll (plan 8, batch 8F-1, docs/98): the cases of TestCheques and of
/// SaveCashVoucher with an advance.</summary>
public class ChequeTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public ChequeService Cheques => new(Db, Db.Permissions);
        public TreasuryService Treasury => new(Db, Db.Permissions);
        public int Customer, Supplier, Bank;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var c = new Customers { CustomerName = "TEST عميل شيكات", AllowCredit = true };
            var s = new Suppliers { SupplierName = "TEST مورد شيكات" };
            var b = new Banks { BankName = "TEST بنك الشيكات", OpeningDate = DateTime.Today, IsActive = true };
            db.AddRange(c, s, b);
            db.SaveChanges();
            (Customer, Supplier, Bank) = (c.CustomerID, s.SupplierID, b.BankID);
        }

        public decimal CustomerBalance()
        {
            using var db = Db.CreateDbContext();
            return db.Customers.AsNoTracking().Single(c => c.CustomerID == Customer).CurrentBalance;
        }

        public decimal SupplierBalance()
        {
            using var db = Db.CreateDbContext();
            return db.Suppliers.AsNoTracking().Single(c => c.SupplierID == Supplier).CurrentBalance;
        }

        public Cheques Row(int id)
        {
            using var db = Db.CreateDbContext();
            return db.Cheques.AsNoTracking().Single(c => c.ChequeID == id);
        }

        public void Dispose() => Db.Dispose();
    }

    private static ChequeRequest In(int customer, string no, decimal amount, DateTime? due = null) =>
        new("IN", customer, no, "بنك الساحب", null, DateTime.Today, due ?? DateTime.Today, amount, null);

    [Fact]
    public async Task A_received_cheque_pays_the_customer_and_is_collected_bounced_undone_and_deleted_as_in_access()
    {
        using var s = new Store();
        var r = await s.Cheques.PostAsync(TestDb.Admin, In(s.Customer, "TEST-1001", 500));
        Assert.Equal(SaveStatus.Saved, r.Status);
        Assert.StartsWith("CHQ-", r.Number);
        Assert.Equal(-500m, s.CustomerBalance());
        Assert.Equal("هذا الشيك مسجل من قبل لنفس العميل.", (await s.Cheques.PostAsync(TestDb.Admin, In(s.Customer, "TEST-1001", 500))).Message);

        // the checks of ChequeProblem, in their order
        Assert.Equal("لا يُسجَّل شيك على العميل النقدي.", (await s.Cheques.PostAsync(TestDb.Admin, In(1, "X", 5))).Message);
        Assert.Equal("اكتب رقم الشيك.", (await s.Cheques.PostAsync(TestDb.Admin, In(s.Customer, " ", 5))).Message);
        Assert.Equal("المبلغ يجب أن يكون أكبر من صفر.", (await s.Cheques.PostAsync(TestDb.Admin, In(s.Customer, "X", 0))).Message);
        Assert.Equal("تاريخ الاستحقاق قبل تاريخ الاستلام.",
                     (await s.Cheques.PostAsync(TestDb.Admin, In(s.Customer, "X", 5, DateTime.Today.AddDays(-1)))).Message);
        Assert.Equal("تاريخ الإصدار بعد اليوم.", (await s.Cheques.PostAsync(TestDb.Admin,
            new ChequeRequest("OUT", s.Supplier, "X", null, s.Bank, DateTime.Today.AddDays(1), DateTime.Today.AddDays(1), 5, null))).Message);
        Assert.Equal("اختر البنك المسحوب عليه الشيك.", (await s.Cheques.PostAsync(TestDb.Admin,
            new ChequeRequest("OUT", s.Supplier, "X", null, null, DateTime.Today, DateTime.Today, 5, null))).Message);

        // collected in the bank, then back under collection, then bounced: owed again
        Assert.Equal("اختر البنك.", (await s.Cheques.SetStatusAsync(TestDb.Admin, r.Id, "COLLECTED", DateTime.Today, null)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Cheques.SetStatusAsync(TestDb.Admin, r.Id, "COLLECTED", DateTime.Today, s.Bank)).Status);
        Assert.Equal(("COLLECTED", (int?)s.Bank), (s.Row(r.Id).Status, s.Row(r.Id).BankID));
        Assert.Equal("الشيك ليس تحت التحصيل.", (await s.Cheques.SetStatusAsync(TestDb.Admin, r.Id, "BOUNCED", DateTime.Today, null)).Message);
        Assert.Equal("يُحذف الشيك تحت التحصيل فقط: ألغِ تحصيله أو ارتداده أولًا.", (await s.Cheques.DeleteAsync(TestDb.Admin, r.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Cheques.UndoStatusAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal("الشيك تحت التحصيل.", (await s.Cheques.UndoStatusAsync(TestDb.Admin, r.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Cheques.SetStatusAsync(TestDb.Admin, r.Id, "BOUNCED", DateTime.Today, null)).Status);
        Assert.Equal(0m, s.CustomerBalance());
        Assert.Equal(SaveStatus.Saved, (await s.Cheques.UndoStatusAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal(-500m, s.CustomerBalance());

        // a later cheque is not collected before it is due
        var later = await s.Cheques.PostAsync(TestDb.Admin, In(s.Customer, "TEST-1002", 200, DateTime.Today.AddDays(30)));
        string due = StockService.GDate(DateTime.Today.AddDays(30));
        Assert.Equal("الشيك مستحق في " + due + ": لا يُحصَّل قبل استحقاقه.",
                     (await s.Cheques.SetStatusAsync(TestDb.Admin, later.Id, "COLLECTED", DateTime.Today, s.Bank)).Message);
        var totals = await s.Cheques.TotalsAsync("IN");
        Assert.Equal((700m, 500m, 0m), (totals.Pending, totals.DueSoon, totals.Late));
        Assert.Equal(2, (await s.Cheques.ListAsync("IN", "PENDING", false)).Count);
        Assert.Single(await s.Cheques.ListAsync("IN", "DUE", false));

        // deleted while under collection: the balance goes back, the audit keeps the record
        Assert.Equal(SaveStatus.Saved, (await s.Cheques.DeleteAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal(-200m, s.CustomerBalance());
        await using var db = s.Db.CreateDbContext();
        Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "CHEQUE_DELETE" && a.RecordID == r.Id.ToString()));
        Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "CHEQUE_IN"));
    }

    [Fact]
    public async Task An_issued_cheque_pays_the_supplier_and_a_bounce_owes_him_again()
    {
        using var s = new Store();
        var r = await s.Cheques.PostAsync(TestDb.Admin,
            new ChequeRequest("OUT", s.Supplier, "TEST-2001", null, s.Bank, DateTime.Today, DateTime.Today, 300, "TEST"));
        Assert.Equal(SaveStatus.Saved, r.Status);
        Assert.Equal(-300m, s.SupplierBalance());
        Assert.Equal("اكتب تاريخ الارتداد.", (await s.Cheques.SetStatusAsync(TestDb.Admin, r.Id, "BOUNCED", null, null)).Message);
        Assert.Equal("اكتب تاريخ الصرف.", (await s.Cheques.SetStatusAsync(TestDb.Admin, r.Id, "COLLECTED", null, s.Bank)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Cheques.SetStatusAsync(TestDb.Admin, r.Id, "BOUNCED", DateTime.Today, null)).Status);
        Assert.Equal(0m, s.SupplierBalance());
        Assert.Equal("BOUNCED", Assert.Single(await s.Cheques.ListAsync("OUT", "BOUNCED", false)).Status);
    }

    [Fact]
    public async Task An_advance_voucher_names_its_employee_and_a_payback_is_no_more_than_his_advances()
    {
        using var s = new Store();
        int box = 1;
        var cash = await s.Treasury.PostCashVoucherAsync(TestDb.Admin, new CashVoucherRequest("IN", box, null, "OTHER", 1000, null, "TEST", null));
        Assert.Equal(SaveStatus.Saved, cash.Status);
        int employee = TestDb.Admin.EmployeeID;

        Assert.Equal("اختر الموظف صاحب السلفة.",
                     (await s.Treasury.PostCashVoucherAsync(TestDb.Admin, new CashVoucherRequest("OUT", box, null, "ADVANCE", 100, null, null, null))).Message);
        var adv = await s.Treasury.PostCashVoucherAsync(TestDb.Admin, new CashVoucherRequest("OUT", box, null, "ADVANCE", 100, null, null, null, employee));
        Assert.Equal(SaveStatus.Saved, adv.Status);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal((int?)employee, (await db.CashVouchers.SingleAsync(v => v.CashVoucherID == adv.Id)).AdvanceEmployeeID);
            Assert.Equal(100m, await TreasuryService.AdvanceBalanceAsync(db, employee));
        }
        Assert.Equal("المبلغ أكبر من رصيد سلف الموظف (100.00).",
                     (await s.Treasury.PostCashVoucherAsync(TestDb.Admin, new CashVoucherRequest("IN", box, null, "ADVANCE", 150, null, null, null, employee))).Message);
        Assert.Equal(SaveStatus.Saved,
                     (await s.Treasury.PostCashVoucherAsync(TestDb.Admin, new CashVoucherRequest("IN", box, null, "ADVANCE", 40, null, null, null, employee))).Status);
        Assert.Contains(await s.Treasury.AdvanceEmployeesAsync(), e => e.Id == employee && e.Balance == 60m);

        // a commission from the cash voucher page needs a rep with posted commissions not paid
        Assert.Equal("اختر المندوب.",
                     (await s.Treasury.PostCashVoucherAsync(TestDb.Admin, new CashVoucherRequest("OUT", box, null, "COMMISSION", 10, null, null, null))).Message);
        Assert.Equal("صرف العمولة يكون بسند صرف.",
                     (await s.Treasury.PostCashVoucherAsync(TestDb.Admin, new CashVoucherRequest("IN", box, null, "COMMISSION", 10, null, null, null, 1))).Message);
    }
}
