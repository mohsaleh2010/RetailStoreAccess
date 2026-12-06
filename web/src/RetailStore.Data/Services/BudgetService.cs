using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Data.Reports;

namespace RetailStore.Data.Services;

/// <summary>A budget of cboBudget: its year and name.</summary>
public sealed record BudgetRow(int BudgetID, int BudgetYear, string BudgetName);

/// <summary>A line of frmBudgetLines: the account, the cost centre (null = all centres), the twelve months and the year.</summary>
public sealed record BudgetLineRow(int BudgetLineID, int AccountCode, string AccountName, string AccountType, int? CostCenterID, string CenterName,
                                   decimal[] Months, decimal YearTotal);

/// <summary>An account a line may take (BUDGET_ACCOUNTS: the active revenue and expense accounts).</summary>
public sealed record BudgetAccountChoice(int AccountCode, string AccountName);

/// <summary>A cost centre a line may take.</summary>
public sealed record BudgetCenterChoice(int CostCenterID, string CenterName);

/// <summary>The budget shown (BudgetShow): the budget, its lines and lblTotals (revenue, expenses, the net profit expected).</summary>
public sealed record BudgetView(BudgetRow Budget, List<BudgetLineRow> Lines, decimal Revenue, decimal Expenses);

/// <summary>A line of lstVariance (BudgetVsActualQuery).</summary>
public sealed record BudgetVarianceRow(int BudgetLineID, int AccountCode, string AccountName, string AccountType, string BudgetCenter,
                                       decimal BudgetAmount, decimal ActualAmount, decimal Variance, decimal? VariancePct, string VarianceNote);

/// <summary>BudgetCompare: the lines and the net profit of the budget and the actual (lblVariance).</summary>
public sealed record BudgetComparison(string Message, List<BudgetVarianceRow> Rows, decimal Budget, decimal Actual);

/// <summary>modBudget (plan 8, batch 8G-4, docs/103): one budget per year (Budgets), a line per revenue or expense account and cost
/// centre with twelve months (BudgetLines), the lines of every account, the months from the actual of a year, an annual amount spread,
/// and the budget against the actual of a period (BudgetVsActualQuery through SavedQueryRunner). Same checks, order and Arabic messages
/// as the module.</summary>
public sealed class BudgetService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string Form = "frmBudget";

    private static string N(long v) => v.ToString(System.Globalization.CultureInfo.InvariantCulture);

    private static string Pick(bool english, string arabic, string? en) => english && !string.IsNullOrWhiteSpace(en) ? en! : arabic;

    /// <summary>The name of a budget created without one (CreateBudget).</summary>
    public static string DefaultName(int budgetYear) => "موازنة " + N(budgetYear);

    /// <summary>The twelve months of a line.</summary>
    public static decimal[] MonthsOf(BudgetLines l) => [l.M1, l.M2, l.M3, l.M4, l.M5, l.M6, l.M7, l.M8, l.M9, l.M10, l.M11, l.M12];

    private static void SetMonths(BudgetLines l, IReadOnlyList<decimal> m)
    {
        (l.M1, l.M2, l.M3, l.M4, l.M5, l.M6) = (m[0], m[1], m[2], m[3], m[4], m[5]);
        (l.M7, l.M8, l.M9, l.M10, l.M11, l.M12) = (m[6], m[7], m[8], m[9], m[10], m[11]);
    }

    // ------------------------------------------------------------------ the rules

    /// <summary>CanBudget.</summary>
    public async Task<string> CanBudgetAsync(int employeeId, ScreenAction action)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "BUDGET"))
        {
            return "لا تملك صلاحية الموازنة.";
        }
        return (await permissions.ActionProblemAsync(employeeId, Form, action)).Length > 0 ? "لا تملك هذه الصلاحية في شاشة الموازنة." : "";
    }

    /// <summary>BudgetAccountProblem.</summary>
    public static async Task<string> AccountProblemAsync(RetailDbContext db, int? accountCode)
    {
        if (accountCode is not { } code)
        {
            return "اختر الحساب.";
        }
        return await db.Accounts.AnyAsync(a => a.AccountCode == code && (a.AccountType == "REVENUE" || a.AccountType == "EXPENSE"))
            ? "" : "الموازنة لحسابات الإيرادات والمصروفات فقط.";
    }

    /// <summary>BudgetLineProblem: the account, then once per budget and centre.</summary>
    public static async Task<string> LineProblemAsync(RetailDbContext db, int budgetId, int lineId, int? accountCode, int? costCenterId)
    {
        string msg = await AccountProblemAsync(db, accountCode);
        if (msg.Length > 0)
        {
            return msg;
        }
        bool twice = await db.BudgetLines.AnyAsync(l => l.BudgetID == budgetId && l.BudgetLineID != lineId && l.AccountCode == accountCode
                                                        && l.CostCenterID == costCenterId);
        return twice ? "الحساب " + N(accountCode!.Value) + " موجود في الموازنة لنفس المركز." : "";
    }

    private async Task<string> SyncAsync(ActingUser user) => journal is null ? "" : (await journal.SyncAsync(user)).Message;

    // ------------------------------------------------------------------ the budgets

    public async Task<List<BudgetRow>> BudgetsAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.Budgets.AsNoTracking().OrderByDescending(b => b.BudgetYear)
            .Select(b => new BudgetRow(b.BudgetID, b.BudgetYear, b.BudgetName)).ToListAsync();
    }

    /// <summary>BudgetLoad: the budget of this year, else the latest.</summary>
    public async Task<int> DefaultBudgetAsync(DateTime today)
    {
        await using var db = await factory.CreateDbContextAsync();
        int? id = await db.Budgets.AsNoTracking().Where(b => b.BudgetYear == today.Year).Select(b => (int?)b.BudgetID).FirstOrDefaultAsync();
        id ??= await db.Budgets.AsNoTracking().OrderByDescending(b => b.BudgetYear).Select(b => (int?)b.BudgetID).FirstOrDefaultAsync();
        return id ?? 0;
    }

    /// <summary>CreateBudget: one budget per year.</summary>
    public async Task<(string Message, int BudgetID)> CreateAsync(ActingUser user, int budgetYear, string? budgetName)
    {
        string msg = await CanBudgetAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return (msg, 0);
        }
        await using var db = await factory.CreateDbContextAsync();
        if (budgetYear < 2000 || budgetYear > 2100)
        {
            return ("اكتب السنة.", 0);
        }
        if (await db.Budgets.AnyAsync(b => b.BudgetYear == budgetYear))
        {
            return ("توجد موازنة لسنة " + N(budgetYear) + " بالفعل.", 0);
        }
        string name = (budgetName ?? "").Trim();
        var b = new Budgets
        {
            BudgetYear = (short)budgetYear,
            BudgetName = SalesService.Clip(name.Length > 0 ? name : DefaultName(budgetYear), 100)!,
            EmployeeID = user.EmployeeID,
        };
        db.Budgets.Add(b);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "BUDGET_CREATE", "Budgets", N(budgetYear));
        await db.SaveChangesAsync();
        return ("", b.BudgetID);
    }

    /// <summary>DeleteBudget: the budget with its lines.</summary>
    public async Task<string> DeleteAsync(ActingUser user, int budgetId)
    {
        string msg = await CanBudgetAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var b = await db.Budgets.FirstOrDefaultAsync(x => x.BudgetID == budgetId);
        if (b is null)
        {
            return "";
        }
        var before = Audit.Snapshot("Budgets", b);
        db.BudgetLines.RemoveRange(db.BudgetLines.Where(l => l.BudgetID == budgetId));
        db.Budgets.Remove(b);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "BUDGET_DELETE", "Budgets", budgetId, before);
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>AddAllAccounts: a line (all centres) for every active revenue / expense sub-account not in the budget yet.</summary>
    public async Task<(string Message, int Added)> AddAllAccountsAsync(ActingUser user, int budgetId)
    {
        string msg = await CanBudgetAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return (msg, 0);
        }
        await using var db = await factory.CreateDbContextAsync();
        var have = db.BudgetLines.Where(l => l.BudgetID == budgetId).Select(l => l.AccountCode);
        var codes = await db.Accounts.AsNoTracking()
            .Where(a => a.IsPosting && a.IsActive && (a.AccountType == "REVENUE" || a.AccountType == "EXPENSE") && !have.Contains(a.AccountCode))
            .OrderBy(a => a.AccountCode).Select(a => a.AccountCode).ToListAsync();
        foreach (int code in codes)
        {
            db.BudgetLines.Add(new BudgetLines { BudgetID = budgetId, AccountCode = code });
        }
        await db.SaveChangesAsync();
        return ("", codes.Count);
    }

    /// <summary>BudgetShow + BudgetTotals.</summary>
    public async Task<BudgetView?> ShowAsync(int budgetId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var b = await db.Budgets.AsNoTracking().FirstOrDefaultAsync(x => x.BudgetID == budgetId);
        if (b is null)
        {
            return null;
        }
        var raw = await (from l in db.BudgetLines.AsNoTracking()
                         join a in db.Accounts.AsNoTracking() on l.AccountCode equals a.AccountCode
                         join c in db.CostCenters.AsNoTracking() on l.CostCenterID equals (int?)c.CostCenterID into cs
                         from c in cs.DefaultIfEmpty()
                         where l.BudgetID == budgetId
                         orderby l.AccountCode, l.BudgetLineID
                         select new { Line = l, a.AccountName, a.AccountNameEn, a.AccountType, CenterName = c == null ? null : c.CenterName,
                                      CenterNameEn = c == null ? null : c.CenterNameEn }).ToListAsync();
        var lines = raw.Select(r =>
        {
            var m = MonthsOf(r.Line);
            return new BudgetLineRow(r.Line.BudgetLineID, r.Line.AccountCode, Pick(english, r.AccountName, r.AccountNameEn), r.AccountType,
                                     r.Line.CostCenterID, r.CenterName is null ? "" : Pick(english, r.CenterName, r.CenterNameEn), m, m.Sum());
        }).ToList();
        decimal rev = lines.Where(l => l.AccountType == "REVENUE").Sum(l => l.YearTotal);
        decimal costs = lines.Where(l => l.AccountType == "EXPENSE").Sum(l => l.YearTotal);
        return new BudgetView(new BudgetRow(b.BudgetID, b.BudgetYear, b.BudgetName), lines, rev, costs);
    }

    public async Task<List<BudgetAccountChoice>> AccountChoicesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.Accounts.AsNoTracking().Where(a => (a.AccountType == "REVENUE" || a.AccountType == "EXPENSE") && a.IsActive)
                .OrderBy(a => a.TreeKey).Select(a => new { a.AccountCode, a.AccountName, a.AccountNameEn }).ToListAsync())
            .Select(a => new BudgetAccountChoice(a.AccountCode, N(a.AccountCode) + "  " + Pick(english, a.AccountName, a.AccountNameEn))).ToList();
    }

    public async Task<List<BudgetCenterChoice>> CentersAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.CostCenters.AsNoTracking().OrderBy(c => c.CenterCode)
                .Select(c => new { c.CostCenterID, c.CenterName, c.CenterNameEn }).ToListAsync())
            .Select(c => new BudgetCenterChoice(c.CostCenterID, Pick(english, c.CenterName, c.CenterNameEn))).ToList();
    }

    // ------------------------------------------------------------------ the lines

    /// <summary>BudgetLineCheck: a new line (id 0) of the budget or a line changed.</summary>
    public async Task<string> SaveLineAsync(ActingUser user, int budgetId, int lineId, int? accountCode, int? costCenterId, IReadOnlyList<decimal> months)
    {
        await using var db = await factory.CreateDbContextAsync();
        string msg = await LineProblemAsync(db, budgetId, lineId, accountCode, costCenterId);
        if (msg.Length == 0 && (months.Count != 12 || months.Any(m => m < 0)))   // the twelve months, none below zero
        {
            msg = "مبالغ الموازنة لا تكون سالبة.";
        }
        if (msg.Length == 0)
        {
            msg = await CanBudgetAsync(user.EmployeeID, lineId == 0 ? ScreenAction.Add : ScreenAction.Edit);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        if (!await db.Budgets.AnyAsync(b => b.BudgetID == budgetId))
        {
            return "السجل غير موجود.";
        }
        if (lineId == 0)
        {
            var line = new BudgetLines { BudgetID = budgetId, AccountCode = accountCode!.Value, CostCenterID = costCenterId };
            SetMonths(line, months);
            db.BudgetLines.Add(line);
            await db.SaveChangesAsync();
            await LineAudit.AddedAsync(db, user, "BudgetLines", line.BudgetLineID, line);
        }
        else
        {
            var line = await db.BudgetLines.FirstOrDefaultAsync(l => l.BudgetLineID == lineId && l.BudgetID == budgetId);
            if (line is null)
            {
                return "السجل غير موجود.";
            }
            var before = Audit.Snapshot("BudgetLines", line);
            line.AccountCode = accountCode!.Value;
            line.CostCenterID = costCenterId;
            SetMonths(line, months);
            await db.SaveChangesAsync();
            await LineAudit.EditedAsync(db, user, "EDIT", "BudgetLines", lineId, before, line);
        }
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>A line deleted from the grid (the permission to delete of the screen).</summary>
    public async Task<string> DeleteLineAsync(ActingUser user, int lineId)
    {
        string msg = await CanBudgetAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var line = await db.BudgetLines.FirstOrDefaultAsync(l => l.BudgetLineID == lineId);
        if (line is null)
        {
            return "";
        }
        var before = Audit.Snapshot("BudgetLines", line);
        db.BudgetLines.Remove(line);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "LINE_DELETE", "BudgetLines", lineId, before);
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>SpreadAnnual: the annual amount in twelve equal months (the rounding in December).</summary>
    public async Task<string> SpreadAnnualAsync(ActingUser user, int lineId, decimal annual)
    {
        string msg = await CanBudgetAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length == 0 && annual < 0)
        {
            msg = "المبلغ لا يكون سالبًا.";
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        decimal part = Math.Round(annual / 12, 2, MidpointRounding.ToEven);
        await using var db = await factory.CreateDbContextAsync();
        var line = await db.BudgetLines.FirstOrDefaultAsync(l => l.BudgetLineID == lineId);
        if (line is null)
        {
            return "اختر سطرًا من الموازنة.";
        }
        var m = Enumerable.Repeat(part, 11).Append(annual - 11 * part).ToList();
        SetMonths(line, m);
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>ActualOfMonth: the actual of an account (with its sub-accounts) in a month, revenue and expenses positive; the year
    /// closing entries aside.</summary>
    public static async Task<decimal> ActualOfMonthAsync(RetailDbContext db, int accountCode, int? costCenterId, int year, int month)
    {
        string type = await db.Accounts.Where(a => a.AccountCode == accountCode).Select(a => a.AccountType).FirstOrDefaultAsync() ?? "EXPENSE";
        var monthStart = new DateTime(year, 1, 1).AddMonths(month - 1);
        var monthEnd = monthStart.AddMonths(1);
        var q = from l in db.JournalLines.AsNoTracking()
                join e in db.JournalEntries.AsNoTracking() on l.EntryID equals e.EntryID
                join d in db.Accounts.AsNoTracking() on l.AccountCode equals d.AccountCode
                where (d.Level1Code == accountCode || d.Level2Code == accountCode || d.Level3Code == accountCode || d.Level4Code == accountCode
                       || d.Level5Code == accountCode)
                      && e.SourceType != "YEAR_CLOSE" && e.EntryDate >= monthStart && e.EntryDate < monthEnd
                      && (costCenterId == null || l.CostCenterID == costCenterId)
                select new { l.Debit, l.Credit };
        var rows = await q.ToListAsync();
        return type == "REVENUE" ? rows.Sum(r => r.Credit - r.Debit) : rows.Sum(r => r.Debit - r.Credit);
    }

    /// <summary>BudgetLoad: the entries brought up to date before the screen shows the actual.</summary>
    public Task<string> LoadAsync(ActingUser user) => SyncAsync(user);

    /// <summary>FillFromActual: every line, each month = the actual of the same month of the year x (1 + percent), rounded to a whole
    /// amount (VBA Round: to even), never below zero.</summary>
    public async Task<string> FillFromActualAsync(ActingUser user, int budgetId, int fromYear, double percent)
    {
        string msg = await CanBudgetAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var lines = await db.BudgetLines.Where(l => l.BudgetID == budgetId).ToListAsync();
        foreach (var line in lines)
        {
            var m = new decimal[12];
            for (int k = 1; k <= 12; k++)
            {
                decimal v = Math.Round(await ActualOfMonthAsync(db, line.AccountCode, line.CostCenterID, fromYear, k) * (decimal)(1 + percent), 0,
                                       MidpointRounding.ToEven);
                m[k - 1] = v < 0 ? 0 : v;
            }
            SetMonths(line, m);
        }
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "BUDGET_FILL", "Budgets", N(budgetId),
                        N(fromYear) + " " + (percent * 100).ToString("0", System.Globalization.CultureInfo.InvariantCulture) + "%");
        await db.SaveChangesAsync();
        return "";
    }

    // ------------------------------------------------------------------ the budget against the actual

    /// <summary>ComparePeriodOK.</summary>
    public static string PeriodProblem(DateTime? from, DateTime? to)
    {
        if (from is null || to is null)
        {
            return "اكتب الفترة.";
        }
        if (to.Value.Date < from.Value.Date)
        {
            return "نهاية الفترة قبل بدايتها.";
        }
        return to.Value.Year != from.Value.Year ? "المقارنة داخل سنة واحدة (موازنة السنة)." : "";
    }

    /// <summary>BudgetCompare: SyncJournal, then BudgetVsActualQuery of the period (the lines with a budget or an actual, revenue first
    /// in the order of the tree) and the net profit of the budget and of the actual.</summary>
    public async Task<BudgetComparison> CompareAsync(ActingUser user, DateTime? from, DateTime? to, bool english)
    {
        string msg = PeriodProblem(from, to);
        if (msg.Length > 0)
        {
            return new BudgetComparison(msg, [], 0, 0);
        }
        string sync = await SyncAsync(user);
        await using var db = await factory.CreateDbContextAsync();
        var p = new Dictionary<string, object?> { ["PeriodStart"] = from!.Value.Date, ["PeriodEnd"] = to!.Value.Date.AddDays(1) };
        var rows = await SavedQueryRunner.RunAsync(db, "BudgetVsActualQuery", p, [], english);
        var all = rows.Select(r => new
        {
            Row = new BudgetVarianceRow((int)r.Num("BudgetLineID"), (int)r.Num("AccountCode"), r.Text("AccountName"), r.Text("AccountType"),
                                        r.Text("BudgetCenter"), r.Num("BudgetAmount"), r.Num("ActualAmount"), r.Num("Variance"),
                                        r.Text("VariancePct").Length == 0 ? null : r.Num("VariancePct"), r.Text("VarianceNote")),
            Tree = r.Text("TreeKey"),
        }).ToList();
        decimal budget = all.Sum(x => x.Row.AccountType == "REVENUE" ? x.Row.BudgetAmount : -x.Row.BudgetAmount);
        decimal actual = all.Sum(x => x.Row.AccountType == "REVENUE" ? x.Row.ActualAmount : -x.Row.ActualAmount);
        var shown = all.Where(x => x.Row.BudgetAmount != 0 || x.Row.ActualAmount != 0)
                       .OrderByDescending(x => x.Row.AccountType, StringComparer.Ordinal).ThenBy(x => x.Tree, StringComparer.Ordinal)
                       .Select(x => x.Row).ToList();
        return new BudgetComparison(sync, shown, budget, actual);
    }
}
