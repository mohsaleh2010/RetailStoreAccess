using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modPayroll on the web (plan 8, batch 8H-2, docs/105): the cases of TestPayroll for a run, its posting and its payment, and
/// the employee pay screen without add or delete.</summary>
public class PayrollTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public PayrollService Payroll => new(Db, Db.Permissions, new TreasuryService(Db, Db.Permissions));
        public int Box;
        public string Name = "";

        public Store()
        {
            using var db = Db.CreateDbContext();
            foreach (var e in db.Employees)
            {
                e.OnPayroll = false;
            }
            var me = db.Employees.First(e => e.EmployeeID == TestDb.Admin.EmployeeID);
            (me.OnPayroll, me.IsActive, me.BasicSalary, me.HousingAllowance, me.TransportAllowance, me.OtherAllowance, me.IsSaudi,
             me.AdvanceInstallment) = (true, true, 4000, 1000, 400, 0, true, 500);
            Name = me.EmployeeName;
            Box = db.CashBoxes.Where(b => b.IsActive).Min(b => b.CashBoxID);
            db.SaveChanges();
        }

        /// <summary>A cash voucher written as TestPayroll writes it.</summary>
        public void Voucher(string number, DateTime day, string type, string category, decimal amount, int? advanceEmployee)
        {
            using var db = Db.CreateDbContext();
            db.Add(new CashVouchers
            {
                VoucherNumber = number, VoucherDate = day, VoucherType = type, CashBoxID = Box, Category = category, Amount = amount,
                Description = "TEST", EmployeeID = TestDb.Admin.EmployeeID, AdvanceEmployeeID = advanceEmployee,
            });
            db.SaveChanges();
        }

        public async Task<decimal> AdvanceAsync()
        {
            await using var db = Db.CreateDbContext();
            return await TreasuryService.AdvanceBalanceAsync(db, TestDb.Admin.EmployeeID);
        }

        public void Dispose() => Db.Dispose();
    }

    private static readonly GosiRates Rates = new(0.0975m, 0.1175m, 0.02m, 45000);

    [Fact]
    public void The_line_amounts_are_those_of_CalcPayLine()
    {
        var a = PayrollService.CalcPayLine(Rates, 5000, 1250, 500, 0, 0, 0, 0, 0, true);
        Assert.Equal((6250m, 609.38m, 734.38m, 6140.62m), (a.Wage, a.GosiEmployee, a.GosiEmployer, a.Net));
        var b = PayrollService.CalcPayLine(Rates, 50000, 0, 0, 0, 0, 0, 0, 0, false);
        Assert.Equal((45000m, 0m, 900m), (b.Wage, b.GosiEmployee, b.GosiEmployer));
        Assert.Equal(1000.12m, PayrollService.CalcPayLine(Rates with { EmployeeRate = 0.1000125m }, 10000, 0, 0, 0, 0, 0, 0, 0, true).GosiEmployee);
    }

    /// <summary>docs/116: the insured wage and the Egyptian shares (11 % / 18.75 %, 2,700 to 16,700), as tests/test_insurance_eg.py.</summary>
    [Fact]
    public async Task Egyptian_social_insurance_takes_the_insured_wage_between_the_limits()
    {
        var eg = new GosiRates(0.11m, 0.1875m, 0, 16700, 2700, FullWage: true);
        var a = PayrollService.CalcPayLine(eg, 4000, 1000, 500, 0, 0, 0, 0, 0, true);
        Assert.Equal((5500m, 605m, 1031.25m, 4895m), (a.Wage, a.GosiEmployee, a.GosiEmployer, a.Net));
        Assert.Equal(2700m, PayrollService.CalcPayLine(eg, 2000, 0, 0, 0, 0, 0, 0, 0, true).Wage);
        Assert.Equal(16700m, PayrollService.CalcPayLine(eg, 20000, 0, 0, 0, 0, 0, 0, 0, true).Wage);
        var b = PayrollService.CalcPayLine(eg, 20000, 0, 0, 0, 0, 0, 0, 0, true, 8000);
        Assert.Equal((8000m, 880m, 1500m), (b.Wage, b.GosiEmployee, b.GosiEmployer));
        Assert.Equal(0m, PayrollService.InsuranceWage(0, 0, 0, 0, true, 2700, 0));
        Assert.Equal(6250m, PayrollService.CalcPayLine(Rates, 5000, 1250, 500, 0, 0, 0, 0, 0, true).Wage);

        using var s = new Store();
        Assert.Equal("اكتب الحد الأدنى لأجر الاشتراك (0 = بلا حد).",
                     (await s.Payroll.SaveGosiRatesAsync(TestDb.Admin, 0.11m, 0.1875m, 0, 16700, -1)).Message);
        Assert.Equal("الحد الأدنى لأجر الاشتراك أكبر من الحد الأعلى.",
                     (await s.Payroll.SaveGosiRatesAsync(TestDb.Admin, 0.11m, 0.1875m, 0, 16700, 20000)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Payroll.SaveGosiRatesAsync(TestDb.Admin, 0.11m, 0.1875m, 0, 16700, 2700)).Status);
        await using (var db = s.Db.CreateDbContext())
        {
            var me = db.Employees.First(e => e.EmployeeID == TestDb.Admin.EmployeeID);
            me.InsuredWage = 6000;
            await db.SaveChangesAsync();
        }
        var pm = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1).AddDays(-1);
        var run = await s.Payroll.CreateAsync(TestDb.Admin, pm);
        var line = (await s.Payroll.RunAsync(run.Id))!.Lines.Single();
        Assert.Equal((6000m, 6000m, 660m), (line.InsuredWage, line.GosiWage, line.GosiEmployee));
        Assert.Equal(2700m, (await s.Payroll.RatesAsync()).MinWage);
    }

    /// <summary>docs/117: the brackets of law 7 of 2024 (the seed rows of SalaryTaxBrackets), as tests/test_salary_tax_eg.py.</summary>
    private static readonly SalaryTaxBracket[] Law7 =
    [
        new(0, 0.275m, 0), new(55000, 0.1m, 600000), new(40000, 0, 0), new(70000, 0.15m, 700000), new(200000, 0.2m, 800000),
        new(400000, 0.225m, 900000), new(1200000, 0.25m, 1200000),
    ];

    [Fact]
    public async Task Egyptian_salary_tax_is_taken_on_the_brackets_after_the_insurance()
    {
        Assert.Equal(0m, PayrollService.AnnualSalaryTax(30000, Law7));
        Assert.Equal(9750m, PayrollService.AnnualSalaryTax(100000, Law7));
        Assert.Equal(1500.75m, PayrollService.AnnualSalaryTax(55005, Law7));
        Assert.Equal(141250m, PayrollService.AnnualSalaryTax(650000, Law7));
        Assert.Equal(128752.5m, PayrollService.AnnualSalaryTax(600010, Law7));
        Assert.Equal(169000m, PayrollService.AnnualSalaryTax(750000, Law7));
        Assert.Equal(382500m, PayrollService.AnnualSalaryTax(1500000, Law7));
        Assert.Equal(812.5m, PayrollService.MonthlySalaryTax(10000, 20000, Law7));
        Assert.Equal(0m, PayrollService.MonthlySalaryTax(2000, 20000, Law7));

        var eg = new GosiRates(0.11m, 0.1875m, 0, 16700, 2700, FullWage: true, TaxExemption: 20000, TaxBrackets: Law7);
        var a = PayrollService.CalcPayLine(eg, 12000, 1000, 400, 0, 0, 0, 0, 0, true);
        Assert.Equal((1474m, 1197.67m, 13400m - 1474m - 1197.67m), (a.GosiEmployee, a.SalaryTax, a.Net));
        Assert.Equal(0m, PayrollService.CalcPayLine(eg, 12000, 1000, 400, 0, 0, 0, 0, 0, true, 0, taxExempt: true).SalaryTax);
        Assert.Equal(0m, PayrollService.CalcPayLine(eg with { FullWage = false }, 12000, 1000, 400, 0, 0, 0, 0, 0, true).SalaryTax);

        using var s = new Store();
        await using (var db = s.Db.CreateDbContext())
        {
            var st = db.Settings.First(x => x.SettingID == 1);
            (st.CountryCode, st.GosiEmployeeRate, st.GosiEmployerRate, st.GosiNonSaudiRate, st.GosiMinWage, st.GosiMaxWage) =
                ("EG", 0.11m, 0.1875m, 0m, 2700m, 16700m);
            db.Employees.First(e => e.EmployeeID == TestDb.Admin.EmployeeID).BasicSalary = 12000;
            await db.SaveChangesAsync();
        }
        Assert.Equal(7, (await s.Payroll.RatesAsync()).TaxBrackets!.Count);
        Assert.Equal("اكتب الإعفاء الشخصي السنوي لضريبة كسب العمل.",
                     (await s.Payroll.SaveGosiRatesAsync(TestDb.Admin, 0.11m, 0.1875m, 0, 16700, 2700, -1)).Message);
        var pm = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1).AddDays(-1);
        var run = await s.Payroll.CreateAsync(TestDb.Admin, pm);
        var view = (await s.Payroll.RunAsync(run.Id))!;
        Assert.Equal(1197.67m, view.Lines.Single().SalaryTax);
        Assert.Equal(1197.67m, view.Totals.SumTax);
        Assert.Equal(13400m - 1474m - 1197.67m - view.Lines.Single().AdvanceDeduction, view.Lines.Single().NetPay);
    }

    [Fact]
    public async Task A_payroll_is_made_posted_paid_and_taken_back_as_in_access()
    {
        using var s = new Store();
        var pm = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1).AddDays(-1);           // last month
        decimal adv = await s.AdvanceAsync();
        s.Voucher("TEST-ADV", pm.AddDays(-10), "OUT", "ADVANCE", 1200, TestDb.Admin.EmployeeID);
        Assert.Equal(adv + 1200, await s.AdvanceAsync());

        var run = await s.Payroll.CreateAsync(TestDb.Admin, pm);
        Assert.Equal(SaveStatus.Saved, run.Status);
        Assert.StartsWith("PAY-", run.Number);
        Assert.Equal("يوجد مسير لشهر " + pm.ToString("yyyy/MM", System.Globalization.CultureInfo.InvariantCulture) + " بالفعل.",
                     (await s.Payroll.CreateAsync(TestDb.Admin, pm.AddDays(-3))).Message);
        Assert.Equal("لا يُنشأ مسير لشهر لم يبدأ.", (await s.Payroll.CreateAsync(TestDb.Admin, DateTime.Today.AddMonths(1))).Message);
        var line = Assert.Single((await s.Payroll.RunAsync(run.Id))!.Lines);
        Assert.Equal((500m, 5400m), (line.AdvanceDeduction, line.OtherAllow + line.Basic + line.Housing));

        // more than the advance balance is refused at posting
        await s.Payroll.SaveLinesAsync(TestDb.Admin, run.Id, [new PayrollLineEdit(line.PayrollLineID, 0, 0, 0, 999999, 0, null)]);
        Assert.Equal(s.Name + ": خصم السلفة أكبر من رصيد سلفه (" + (adv + 1200).ToString("#,##0.00", System.Globalization.CultureInfo.InvariantCulture) + ").",
                     (await s.Payroll.PostAsync(TestDb.Admin, run.Id)).Message);
        await s.Payroll.SaveLinesAsync(TestDb.Admin, run.Id, [new PayrollLineEdit(line.PayrollLineID, 0, 0, 6000, 0, 0, null)]);
        Assert.Equal(s.Name + ": خصم الغياب أكبر من الأساسي والسكن.", (await s.Payroll.PostAsync(TestDb.Admin, run.Id)).Message);
        await s.Payroll.SaveLinesAsync(TestDb.Admin, run.Id, [new PayrollLineEdit(line.PayrollLineID, 100, 0, 0, 500, 0, "TEST")]);
        Assert.Equal(SaveStatus.Saved, (await s.Payroll.PostAsync(TestDb.Admin, run.Id)).Status);
        var view = (await s.Payroll.RunAsync(run.Id))!;
        Assert.Equal(4000m + 1000 + 400 + 100 - 500 - 487.5m, view.Totals.SumNet);
        Assert.Equal(adv + 700, await s.AdvanceAsync());
        Assert.Equal("تُحذف المسودة فقط: ألغِ الترحيل أولًا.", (await s.Payroll.DeleteAsync(TestDb.Admin, run.Id)).Message);

        // the payment from the box: its balance on the day must cover the net
        var p = await s.Payroll.PayAsync(TestDb.Admin, run.Id, DateTime.Today, "CASHBOX", null, s.Box);
        if (p.Status != SaveStatus.Saved)
        {
            Assert.StartsWith("رصيد الصندوق في ", p.Message);
            s.Voucher("TEST-CIN", pm, "IN", "OTHER", view.Totals.SumNet + 100000, null);   // the box paid the advance too
            p = await s.Payroll.PayAsync(TestDb.Admin, run.Id, DateTime.Today, "CASHBOX", null, s.Box);
        }
        Assert.True(p.Status == SaveStatus.Saved, p.Message);
        Assert.Equal("المسير مصروف بالفعل.", (await s.Payroll.PayAsync(TestDb.Admin, run.Id, DateTime.Today, "CASHBOX", null, s.Box)).Message);
        Assert.Equal("PAID", (await s.Payroll.RunAsync(run.Id))!.Run.Stage);
        Assert.Equal("المسير مصروف: ألغِ الصرف أولًا.", (await s.Payroll.UnpostAsync(TestDb.Admin, run.Id)).Message);

        Assert.Equal(SaveStatus.Saved, (await s.Payroll.UndoPayAsync(TestDb.Admin, run.Id)).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Payroll.UnpostAsync(TestDb.Admin, run.Id)).Status);
        Assert.Equal(adv + 1200, await s.AdvanceAsync());
        Assert.Equal(SaveStatus.Saved, (await s.Payroll.DeleteAsync(TestDb.Admin, run.Id)).Status);
        Assert.Null(await s.Payroll.RunAsync(run.Id));
    }

    [Fact]
    public async Task The_payment_checks_and_the_gosi_rates_follow_the_module()
    {
        using var s = new Store();
        var pm = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1).AddDays(-1);
        var run = await s.Payroll.CreateAsync(TestDb.Admin, pm);
        Assert.Equal("رحّل المسير أولًا، ثم سجّل صرفه.", (await s.Payroll.PayAsync(TestDb.Admin, run.Id, DateTime.Today, "BANK", 1, null)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Payroll.PostAsync(TestDb.Admin, run.Id)).Status);
        Assert.Equal("اكتب تاريخ الصرف.", (await s.Payroll.PayAsync(TestDb.Admin, run.Id, null, "BANK", 1, null)).Message);
        Assert.Equal("تاريخ الصرف بعد اليوم.", (await s.Payroll.PayAsync(TestDb.Admin, run.Id, DateTime.Today.AddDays(1), "BANK", 1, null)).Message);
        Assert.Equal("تاريخ الصرف قبل شهر المسير.", (await s.Payroll.PayAsync(TestDb.Admin, run.Id, pm.AddMonths(-1), "BANK", 1, null)).Message);
        Assert.Equal("اختر البنك.", (await s.Payroll.PayAsync(TestDb.Admin, run.Id, DateTime.Today, "BANK", -5, null)).Message);
        Assert.Equal("اختر الصندوق.", (await s.Payroll.PayAsync(TestDb.Admin, run.Id, DateTime.Today, "CASHBOX", null, null)).Message);
        Assert.Equal("اختر الصرف من بنك أو صندوق.", (await s.Payroll.PayAsync(TestDb.Admin, run.Id, DateTime.Today, "", null, null)).Message);
        Assert.Equal("المسير غير مصروف.", (await s.Payroll.UndoPayAsync(TestDb.Admin, run.Id)).Message);

        Assert.Equal("اكتب النسب الثلاث.", (await s.Payroll.SaveGosiRatesAsync(TestDb.Admin, 0.1m, null, 0.02m, 45000)).Message);
        Assert.Equal("النسبة بين 0% و 100%.", (await s.Payroll.SaveGosiRatesAsync(TestDb.Admin, 1, 0.1m, 0.02m, 45000)).Message);
        Assert.Equal("اكتب الحد الأعلى للأجر الخاضع (0 = بلا حد).", (await s.Payroll.SaveGosiRatesAsync(TestDb.Admin, 0.1m, 0.1m, 0.02m, -1)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Payroll.SaveGosiRatesAsync(TestDb.Admin, 0.1m, 0.12m, 0.03m, 0)).Status);
        Assert.Equal(new GosiRates(0.1m, 0.12m, 0.03m, 0), (await s.Payroll.RatesAsync()) with { MinWage = 0, FullWage = false, TaxExemption = 0, TaxBrackets = null });
        Assert.Equal(1m, PayrollService.CalcPayLine(await s.Payroll.RatesAsync(), 100000, 0, 0, 0, 0, 0, 0, 0, true).Wage / 100000);
    }

    [Fact]
    public async Task The_employee_pay_screen_edits_without_adding_or_deleting()
    {
        using var db = new TestDb();
        var spec = ScreenSpecs.Employees;
        Assert.False(spec.AllowAdd);
        Assert.False(spec.AllowDelete);
        Assert.Equal(DataScreenService.NoAddText, (await db.Screens.SaveAsync(spec, new Employees { EmployeeName = "TEST" }, true, TestDb.Admin)).Message);
        Assert.Equal(DataScreenService.NoDeleteText, (await db.Screens.DeleteAsync(spec, TestDb.Admin.EmployeeID, TestDb.Admin)).Message);
        var me = (await db.Screens.LoadAsync(spec, TestDb.Admin.EmployeeID))!;
        string name = me.EmployeeName;
        me.BasicSalary = 7000;
        me.EmployeeName = "TEST changed";                                   // locked on the screen: kept
        Assert.Equal(SaveStatus.Saved, (await db.Screens.SaveAsync(spec, me, false, TestDb.Admin)).Status);
        await using var c = db.CreateDbContext();
        var row = await c.Employees.AsNoTracking().FirstAsync(e => e.EmployeeID == TestDb.Admin.EmployeeID);
        Assert.Equal((7000m, name), (row.BasicSalary, row.EmployeeName));
    }
}
