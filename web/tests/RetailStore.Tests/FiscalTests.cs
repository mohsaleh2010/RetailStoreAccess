using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modFiscal and modClosing (plan 8, batch 8G-1, docs/100): the cases of TestFiscalPeriods and TestClosing - the rules of a
/// new period, the closed period, the year closing in order to retained earnings 3300 and its reopening.</summary>
public class FiscalTests
{
    private static readonly DateTime Today = new(2026, 6, 15);

    private static FiscalService Service(TestDb db) => new(db, db.Permissions);

    /// <summary>An entry: a sale of amount on the day (cash 1100 / a revenue account).</summary>
    private static void Entry(TestDb t, DateTime on, decimal amount, string type = "MANUAL")
    {
        using var db = t.CreateDbContext();
        int revenue = db.Accounts.Where(a => a.AccountType == "REVENUE" && a.IsPosting).Select(a => a.AccountCode).First();
        int cash = db.Accounts.Where(a => a.AccountType == "ASSET" && a.IsPosting).Select(a => a.AccountCode).First();
        var e = new JournalEntries { EntryNumber = "T-" + on.Ticks, EntryDate = on, SourceType = type, SourceID = on.Year * 1000 + on.DayOfYear, TotalDebit = amount,
                                     TotalCredit = amount, LineCount = 2 };
        db.Add(e);
        db.SaveChanges();
        db.AddRange(new JournalLines { EntryID = e.EntryID, LineNumber = 1, AccountCode = cash, Debit = amount },
                    new JournalLines { EntryID = e.EntryID, LineNumber = 2, AccountCode = revenue, Credit = amount });
        db.SaveChanges();
    }

    [Fact]
    public async Task A_period_follows_the_rules_of_fiscal_period_problem()
    {
        using var t = new TestDb();
        var f = Service(t);
        var a = TestDb.Admin;
        Entry(t, new DateTime(2024, 3, 1), 100);
        Assert.Equal("اكتب اسم الفترة.", await f.AddPeriodAsync(a, " ", Today, Today));
        Assert.Equal("أدخل بداية الفترة ونهايتها.", await f.AddPeriodAsync(a, "X", null, Today));
        Assert.Equal("نهاية الفترة لا تكون قبل بدايتها.", await f.AddPeriodAsync(a, "X", Today, Today.AddDays(-1)));
        Assert.Equal("الفترة المالية لا تزيد على 24 شهرًا.", await f.AddPeriodAsync(a, "X", Today, Today.AddMonths(24)));
        Assert.Equal("توجد قيود قبل 2024/07/01 (أولها 2024/03/01). ابدأ الفترة الأولى في 1 يناير، فتبقى السنوات قبلها ميلادية، أو قبل أول قيد.",
                     await f.AddPeriodAsync(a, "X", new DateTime(2024, 7, 1), new DateTime(2025, 6, 30)));
        var next = await f.NextPeriodAsync(Today);
        Assert.Equal(("2024", new DateTime(2024, 1, 1), new DateTime(2024, 12, 31), true), (next.PeriodName, next.StartDate, next.EndDate, next.First));

        Assert.Equal("", await f.AddPeriodAsync(a, "2024", new DateTime(2024, 1, 1), new DateTime(2024, 12, 31)));
        Assert.Equal("توجد فترة بهذا الاسم.", await f.AddPeriodAsync(a, "2024", new DateTime(2025, 1, 1), new DateTime(2025, 12, 31)));
        Assert.Equal("تبدأ الفترة الجديدة في 2025/01/01، اليوم التالي لنهاية آخر فترة: لا تداخل ولا فجوة بين الفترات.",
                     await f.AddPeriodAsync(a, "X", new DateTime(2025, 1, 2), new DateTime(2025, 12, 31)));
        Assert.Equal("", await f.AddPeriodAsync(a, "2025/2026", new DateTime(2025, 1, 1), new DateTime(2026, 3, 31)));
        Assert.Equal("لا تنتهي فترتان في سنة ميلادية واحدة: إقفال الفترة يُعرف بسنة نهايتها.",
                     await f.AddPeriodAsync(a, "X", new DateTime(2026, 4, 1), new DateTime(2026, 12, 31)));
        next = await f.NextPeriodAsync(Today);
        Assert.Equal(("2026/2027", new DateTime(2026, 4, 1), false), (next.PeriodName, next.StartDate, next.First));

        await using (var db = t.CreateDbContext())
        {
            Assert.Equal([2024, 2026], await FiscalService.KeysAsync(db, Today));
            var periods = await db.FiscalPeriods.ToListAsync();
            Assert.Equal((new DateTime(2025, 1, 1), new DateTime(2026, 3, 31), "2025/2026"),
                         (FiscalService.YearStart(periods, 2026), FiscalService.YearEnd(periods, 2026), FiscalService.KeyName(periods, 2026)));
            Assert.Equal((new DateTime(2023, 1, 1), "2023"), (FiscalService.YearStart(periods, 2023), FiscalService.KeyName(periods, 2023)));
        }
        Assert.Equal("", await f.DeleteLastPeriodAsync(a));
        Assert.Equal(["2024"], (await f.PeriodsAsync()).Select(p => p.PeriodName));
    }

    [Fact]
    public async Task The_closed_period_and_the_year_closing_follow_mod_closing()
    {
        using var t = new TestDb();
        var f = Service(t);
        var a = TestDb.Admin;
        Entry(t, new DateTime(2024, 5, 1), 300);
        Entry(t, new DateTime(2025, 5, 1), 200);

        // the closed period
        Assert.Equal("لا توجد فترة مقفلة.", await f.ReopenPeriodAsync(a, null, "x"));
        Assert.Equal("يُقفل ما قبل اليوم فقط: اختر تاريخًا قبل 2026/06/15.", await f.ClosePeriodAsync(a, Today, "", Today));
        Assert.Equal("", await f.ClosePeriodAsync(a, new DateTime(2026, 5, 31), "", Today));
        Assert.Equal(new DateTime(2026, 5, 31), await f.ClosedThroughAsync());
        Assert.Equal("الفترة مقفلة حتى 2026/05/31 بالفعل. لإرجاعها استخدم «إعادة الفتح».",
                     await f.ClosePeriodAsync(a, new DateTime(2026, 4, 30), "", Today));
        Assert.Equal("اختر تاريخًا قبل 2026/05/31، أو اترك التاريخ فارغًا لفتح كل الفترات.",
                     await f.ReopenPeriodAsync(a, new DateTime(2026, 5, 31), "x"));
        Assert.Equal("اكتب سبب إعادة الفتح.", await f.ReopenPeriodAsync(a, null, " "));
        Assert.Equal("", await f.ReopenPeriodAsync(a, null, "TEST"));
        Assert.Null(await f.ClosedThroughAsync());

        // the years are closed in order, after they end
        Assert.Equal("تُقفل السنة بعد انتهائها (بعد 2026/12/31).", await f.CloseYearAsync(a, 2026, "", Today));
        Assert.Equal("أقفل السنة 2024 أولًا: السنوات تُقفل بالترتيب.", await f.CloseYearAsync(a, 2025, "", Today));
        var (years, pick) = await f.YearsAsync(Today);
        Assert.Equal(2025, pick);
        Assert.Equal(500m, years.Single(y => y.FiscalKey == 2025).NetProfit);   // YearNetProfit: every open year until its end
        Assert.Equal("", await f.CloseYearAsync(a, 2024, "TEST", Today));
        Assert.Equal("السنة 2024 مقفلة بالفعل.", await f.CloseYearAsync(a, 2024, "", Today));
        Assert.Equal(new DateTime(2024, 12, 31), await f.ClosedThroughAsync());
        await using (var db = t.CreateDbContext())
        {
            var h = await db.FiscalYearClosings.SingleAsync();
            Assert.Equal(("FY-2024", 300m, new DateTime(2024, 12, 31)), (h.ClosingNumber, h.NetProfit, h.ClosingDate));
            var lines = await db.FiscalYearClosingLines.OrderBy(l => l.LineNumber).ToListAsync();
            Assert.Equal(2, lines.Count);
            Assert.Equal((300m, 0m), (lines[0].Debit, lines[0].Credit));                 // the revenue back to zero
            Assert.Equal((3300, 0m, 300m, "صافي ربح السنة 2024"), (lines[1].AccountCode, lines[1].Debit, lines[1].Credit, lines[1].LineText));
        }
        Assert.Equal("السنة 2024 مقفلة بقيد إقفال. أعد فتح السنة أولًا.", await f.ReopenPeriodAsync(a, null, "x"));

        // only the last closed year reopens, with a reason
        Assert.Equal("السنة 2025 غير مقفلة.", await f.ReopenYearAsync(a, 2025, "x"));
        Assert.Equal("اكتب سبب إعادة فتح السنة.", await f.ReopenYearAsync(a, 2024, ""));
        Assert.Equal("", await f.ReopenYearAsync(a, 2024, "TEST"));
        Assert.Equal(new DateTime(2023, 12, 31), await f.ClosedThroughAsync());
        await using (var db = t.CreateDbContext())
        {
            Assert.False(await db.FiscalYearClosings.AnyAsync());
            Assert.False(await db.FiscalYearClosingLines.AnyAsync());
        }
        Assert.Equal(["YEAR_OPEN", "YEAR_CLOSE", "REOPEN", "CLOSE"], (await f.HistoryAsync()).Select(h => h.ActionType));
    }

    [Fact]
    public async Task Only_period_close_may_close()
    {
        using var t = new TestDb();
        int id;
        await using (var db = t.CreateDbContext())
        {
            var e = new Employees { EmployeeName = "TEST كاشير إقفال", Username = "testclose", RoleID = 3, IsActive = true };
            db.Add(e);
            await db.SaveChangesAsync();
            id = e.EmployeeID;
        }
        var cashier = new ActingUser(id, "TEST");
        var f = Service(t);
        Assert.Equal("لا تملك صلاحية إقفال الفترات.", await f.ClosePeriodAsync(cashier, new DateTime(2026, 1, 31), "", Today));
        Assert.Equal("لا تملك صلاحية الفترات المالية (إقفال الفترات).", await f.AddPeriodAsync(cashier, "2026", new DateTime(2026, 1, 1),
                                                                                              new DateTime(2026, 12, 31)));
    }
}
