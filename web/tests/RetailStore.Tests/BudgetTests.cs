using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modBudget (plan 8, batch 8G-4, docs/103): the cases of TestBudget - one budget per year, the lines of every account, a line
/// once per account and centre, the spread of an annual amount, the months from the actual of a year, and the budget against the actual.</summary>
public class BudgetTests
{
    private static BudgetService Service(TestDb db) => new(db, db.Permissions, new JournalService(db, new ServerViewJournalReader()));

    /// <summary>An expense of the month: the journal builds its entry (expense account 5100 debit).</summary>
    private static void Expense(TestDb t, DateTime on, decimal amount)
    {
        using var db = t.CreateDbContext();
        db.Add(new Expenses { ExpenseNumber = "EXP-" + on.Ticks, ExpenseDate = on, ExpenseTypeID = 1, Amount = amount, TotalAmount = amount,
                              EmployeeID = 1 });
        db.SaveChanges();
    }

    [Fact]
    public async Task A_budget_per_year_with_its_lines()
    {
        using var t = new TestDb();
        var b = Service(t);
        var a = TestDb.Admin;
        Assert.Equal(("اكتب السنة.", 0), await b.CreateAsync(a, 1990, null));
        var (msg, id) = await b.CreateAsync(a, 2026, "");
        Assert.Equal("", msg);
        Assert.Equal("توجد موازنة لسنة 2026 بالفعل.", (await b.CreateAsync(a, 2026, null)).Message);
        Assert.Equal("موازنة 2026", (await b.BudgetsAsync()).Single().BudgetName);

        var (_, added) = await b.AddAllAccountsAsync(a, id);
        Assert.True(added > 0);
        Assert.Equal(0, (await b.AddAllAccountsAsync(a, id)).Added);
        var view = (await b.ShowAsync(id, false))!;
        Assert.Equal(added, view.Lines.Count);
        Assert.All(view.Lines, l => Assert.Contains(l.AccountType, new[] { "REVENUE", "EXPENSE" }));

        await using (var db = t.CreateDbContext())
        {
            Assert.Equal("الموازنة لحسابات الإيرادات والمصروفات فقط.", await BudgetService.AccountProblemAsync(db, 1300));
            Assert.Equal("اختر الحساب.", await BudgetService.AccountProblemAsync(db, null));
        }
        var first = view.Lines.First(l => l.AccountType == "REVENUE");
        var months = Enumerable.Repeat(100m, 12).ToList();
        Assert.Equal("الحساب " + first.AccountCode + " موجود في الموازنة لنفس المركز.",
                     await b.SaveLineAsync(a, id, 0, first.AccountCode, null, months));
        months[3] = -1;
        Assert.Equal("مبالغ الموازنة لا تكون سالبة.", await b.SaveLineAsync(a, id, first.BudgetLineID, first.AccountCode, null, months));
        months[3] = 100;
        Assert.Equal("", await b.SaveLineAsync(a, id, first.BudgetLineID, first.AccountCode, null, months));

        // an annual amount over the twelve months, the rounding in December
        var exp = view.Lines.First(l => l.AccountType == "EXPENSE");
        Assert.Equal("المبلغ لا يكون سالبًا.", await b.SpreadAnnualAsync(a, exp.BudgetLineID, -5));
        Assert.Equal("اختر سطرًا من الموازنة.", await b.SpreadAnnualAsync(a, 999999, 5));
        Assert.Equal("", await b.SpreadAnnualAsync(a, exp.BudgetLineID, 1000));
        view = (await b.ShowAsync(id, false))!;
        var spread = view.Lines.Single(l => l.BudgetLineID == exp.BudgetLineID);
        Assert.Equal(83.33m, spread.Months[0]);
        Assert.Equal(83.37m, spread.Months[11]);
        Assert.Equal(1000m, spread.YearTotal);
        Assert.Equal((1200m, 1000m), (view.Revenue, view.Expenses));

        Assert.Equal("", await b.DeleteAsync(a, id));
        Assert.Empty(await b.BudgetsAsync());
        await using (var db = t.CreateDbContext())
        {
            Assert.False(await db.BudgetLines.AnyAsync());
            var actions = await db.AuditLog.Select(x => x.ActionType).ToListAsync();
            Assert.Contains("BUDGET_CREATE", actions);
            Assert.Contains("BUDGET_DELETE", actions);
        }
    }

    [Fact]
    public async Task The_months_from_the_actual_and_the_budget_against_the_actual()
    {
        using var t = new TestDb();
        var b = Service(t);
        var a = TestDb.Admin;
        Expense(t, new DateTime(2025, 3, 10), 200);
        Expense(t, new DateTime(2026, 3, 12), 300);
        var (_, id) = await b.CreateAsync(a, 2026, null);
        await b.AddAllAccountsAsync(a, id);
        Assert.Equal("", await b.LoadAsync(a));
        await using (var db = t.CreateDbContext())
        {
            int code = await db.JournalLines.Where(l => l.Debit == 200).Select(l => l.AccountCode).FirstAsync();
            Assert.Equal(200m, await BudgetService.ActualOfMonthAsync(db, code, null, 2025, 3));
            Assert.Equal(0m, await BudgetService.ActualOfMonthAsync(db, code, null, 2025, 4));
        }
        Assert.Equal("", await b.FillFromActualAsync(a, id, 2025, 0.1));
        var view = (await b.ShowAsync(id, false))!;
        var line = view.Lines.Single(l => l.Months[2] != 0);
        Assert.Equal(220m, line.Months[2]);

        Assert.Equal("اكتب الفترة.", BudgetService.PeriodProblem(null, DateTime.Today));
        Assert.Equal("نهاية الفترة قبل بدايتها.", BudgetService.PeriodProblem(new DateTime(2026, 3, 2), new DateTime(2026, 3, 1)));
        Assert.Equal("المقارنة داخل سنة واحدة (موازنة السنة).", BudgetService.PeriodProblem(new DateTime(2025, 12, 1), new DateTime(2026, 1, 31)));
        var c = await b.CompareAsync(a, new DateTime(2026, 3, 1), new DateTime(2026, 3, 31), false);
        var row = c.Rows.Single(r => r.AccountCode == line.AccountCode);
        Assert.Equal((220m, 300m, 80m), (row.BudgetAmount, row.ActualAmount, row.Variance));
        Assert.Equal("غير ملائم", row.VarianceNote);
        Assert.Equal((-220m, -300m), (c.Budget, c.Actual));
        await using (var db = t.CreateDbContext())
        {
            Assert.Contains("BUDGET_FILL", await db.AuditLog.Select(x => x.ActionType).ToListAsync());
        }
    }
}
