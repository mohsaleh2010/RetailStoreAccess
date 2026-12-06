using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modSalesReps, the commissions (plan 8, batch 8E-2, docs/97): the cases of TestSalesReps for a run and its payment.</summary>
public class CommissionTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public CommissionService Runs => new(Db, Db.Permissions);
        public TreasuryService Treasury => new(Db, Db.Permissions);
        public SalesService Sales => new(Db, Db.Permissions);
        public int Rep, Customer;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var r = new SalesReps { RepCode = "TEST-COM", RepName = "TEST مندوب العمولة", CommissionRate = 0.05m, CommissionBase = "COLLECTION" };
            db.Add(r);
            db.SaveChanges();
            var c = new Customers { CustomerName = "TEST عميل العمولة", SalesRepID = r.SalesRepID };
            db.Add(c);
            db.SaveChanges();
            (Rep, Customer) = (r.SalesRepID, c.CustomerID);
        }

        /// <summary>A collection of the rep this month (the base of his commission), in cash.</summary>
        public async Task CollectAsync(decimal amount)
        {
            var r = await Sales.PostPaymentAsync(TestDb.Admin, new PaymentRequest(Customer, amount, 1, "TEST"), confirmOverBalance: true);
            Assert.Equal(SaveStatus.Saved, r.Status);
        }

        public async Task<CommissionRuns?> RowAsync(int id)
        {
            await using var db = Db.CreateDbContext();
            return await db.CommissionRuns.AsNoTracking().FirstOrDefaultAsync(r => r.CommissionRunID == id);
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_commission_is_the_base_by_the_rate_plus_the_adjustment_never_below_zero()
    {
        Assert.Equal(12.35m, CommissionService.CalcCommission(246.9m, 0.05m, 0));       // 12.345 half away from zero
        Assert.Equal(2.35m, CommissionService.CalcCommission(246.9m, 0.05m, -10));
        Assert.Equal(0m, CommissionService.CalcCommission(100, 0.05m, -10));
        Assert.Equal(new DateTime(2024, 2, 29), CommissionService.MonthEnd(new DateTime(2024, 2, 3)));
    }

    [Fact]
    public async Task A_run_is_made_edited_posted_and_paid_as_in_access()
    {
        using var s = new Store();
        await s.CollectAsync(1000);
        var run = await s.Runs.CreateAsync(TestDb.Admin, DateTime.Today);
        Assert.Equal(SaveStatus.Saved, run.Status);
        Assert.StartsWith("COM-", run.Number);
        string month = DateTime.Today.ToString("yyyy/MM", System.Globalization.CultureInfo.InvariantCulture);
        Assert.Equal("يوجد مسير عمولات لشهر " + month + " بالفعل.", (await s.Runs.CreateAsync(TestDb.Admin, DateTime.Today)).Message);
        Assert.Equal("لا يُنشأ مسير لشهر لم يبدأ.", (await s.Runs.CreateAsync(TestDb.Admin, DateTime.Today.AddMonths(1))).Message);

        var view = (await s.Runs.RunAsync(run.Id, false))!;
        var line = Assert.Single(view.Lines, l => l.SalesRepID == s.Rep);
        Assert.Equal((1000m, "COLLECTION", 1000m, 0.05m, 50m), (line.Collections, line.CommissionBase, line.BaseAmount, line.CommissionRate, line.Commission));

        // the lines of the draft: the rate and the adjustment, then every commission and the total again
        Assert.Equal(SaveStatus.Saved, (await s.Runs.SaveLinesAsync(TestDb.Admin, run.Id, [new CommissionLineEdit(line.CommissionLineID, 1, 0, null)])).Status);
        Assert.Equal("نسبة العمولة بين 0% و 100%.", (await s.Runs.PostAsync(TestDb.Admin, run.Id)).Message);
        await s.Runs.SaveLinesAsync(TestDb.Admin, run.Id, [new CommissionLineEdit(line.CommissionLineID, 0.1m, -10, "TEST")]);
        view = (await s.Runs.RunAsync(run.Id, false))!;
        Assert.Equal(90m, view.Lines.Single(l => l.SalesRepID == s.Rep).Commission);
        Assert.Equal(view.Commission, (await s.RowAsync(run.Id))!.TotalAmount);

        Assert.Equal(SaveStatus.Saved, (await s.Runs.PostAsync(TestDb.Admin, run.Id)).Status);
        Assert.Equal("POSTED", (await s.RowAsync(run.Id))!.Status);
        Assert.Equal("المسير غير موجود أو مرحَّل.", (await s.Runs.PostAsync(TestDb.Admin, run.Id)).Message);
        Assert.Equal("المسير ليس مسودة.", (await s.Runs.RebuildAsync(TestDb.Admin, run.Id)).Message);
        Assert.Equal("تُحذف المسودة فقط: ألغِ الترحيل أولًا.", (await s.Runs.DeleteAsync(TestDb.Admin, run.Id)).Message);

        // the payment: CommissionVoucherProblem, then a cash voucher of category COMMISSION that keeps the rep
        decimal payable = view.Lines.Where(l => l.SalesRepID == s.Rep).Sum(l => l.Commission);
        Assert.Equal(payable, (await s.Runs.PayablesAsync(false)).Single(p => p.SalesRepID == s.Rep).Payable);
        Assert.Equal("اختر المندوب.", (await s.Treasury.PostCommissionVoucherAsync(TestDb.Admin, null, 1, 10, "", null)).Message);
        Assert.Equal("المبلغ أكبر من عمولات المندوب المستحقة (90.00).",
                     (await s.Treasury.PostCommissionVoucherAsync(TestDb.Admin, s.Rep, 1, 100, "", null)).Message);
        var paid = await s.Treasury.PostCommissionVoucherAsync(TestDb.Admin, s.Rep, 1, 40, "TEST", null);
        Assert.Equal(SaveStatus.Saved, paid.Status);
        await using (var db = s.Db.CreateDbContext())
        {
            var v = await db.CashVouchers.AsNoTracking().FirstAsync(x => x.CashVoucherID == paid.Id);
            Assert.Equal(("OUT", "COMMISSION", s.Rep, 40m), (v.VoucherType, v.Category, v.SalesRepID!.Value, v.Amount));
        }
        Assert.Equal(50m, (await s.Runs.PayablesAsync(false)).Single(p => p.SalesRepID == s.Rep).Payable);
        Assert.Equal("اختر المندوب.", (await s.Treasury.PostCashVoucherAsync(TestDb.Admin,
            new CashVoucherRequest("OUT", 1, null, "COMMISSION", 10, "", "", null))).Message);     // the cash voucher page names the rep (8F-1)

        // a rep paid from the run keeps it posted
        Assert.Equal("TEST مندوب العمولة: صُرف له جزء من هذه العمولات. ألغِ سند الصرف أولًا.",
                     (await s.Runs.UnpostAsync(TestDb.Admin, run.Id)).Message);
    }

    [Fact]
    public async Task A_draft_is_rebuilt_unposted_and_deleted()
    {
        using var s = new Store();
        await s.CollectAsync(200);
        var run = await s.Runs.CreateAsync(TestDb.Admin, DateTime.Today);
        Assert.Equal("المسير غير مرحَّل.", (await s.Runs.UnpostAsync(TestDb.Admin, run.Id)).Message);
        var line = (await s.Runs.RunAsync(run.Id, false))!.Lines.Single(l => l.SalesRepID == s.Rep);
        await s.Runs.SaveLinesAsync(TestDb.Admin, run.Id, [new CommissionLineEdit(line.CommissionLineID, 0.05m, 5, null)]);
        Assert.Equal(15m, (await s.Runs.RunAsync(run.Id, false))!.Lines.Single(l => l.SalesRepID == s.Rep).Commission);
        Assert.Equal(SaveStatus.Saved, (await s.Runs.RebuildAsync(TestDb.Admin, run.Id)).Status);
        Assert.Equal(10m, (await s.Runs.RunAsync(run.Id, false))!.Lines.Single(l => l.SalesRepID == s.Rep).Commission);   // the adjustment is lost

        Assert.Equal(SaveStatus.Saved, (await s.Runs.PostAsync(TestDb.Admin, run.Id)).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Runs.UnpostAsync(TestDb.Admin, run.Id)).Status);
        Assert.Equal(("DRAFT", (DateTime?)null), ((await s.RowAsync(run.Id))!.Status, (await s.RowAsync(run.Id))!.PostedAt));
        Assert.Equal(SaveStatus.Saved, (await s.Runs.DeleteAsync(TestDb.Admin, run.Id)).Status);
        Assert.Null(await s.RowAsync(run.Id));
        await using var db = s.Db.CreateDbContext();
        Assert.False(await db.CommissionLines.AnyAsync(l => l.CommissionRunID == run.Id));
        Assert.True(await db.AuditLog.AnyAsync(l => l.ActionType == "COMMISSION_DELETE" && l.RecordID == run.Id.ToString()));
        Assert.True(await db.AuditLog.AnyAsync(l => l.ActionType == "EDIT" && l.ObjectName == "CommissionLines"));
    }
}
