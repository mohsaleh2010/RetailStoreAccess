using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Data.Reports;

namespace RetailStore.Data.Services;

/// <summary>A commission run of the list (cboRun of frmCommissions).</summary>
public sealed record CommissionRunRow(int CommissionRunID, string RunNumber, DateTime RunMonth, string Status, decimal TotalAmount,
                                      DateTime? PostedAt, int LineCount);

/// <summary>A line of a run (frmCommissionLines).</summary>
public sealed record CommissionLineRow(int CommissionLineID, int SalesRepID, string RepName, decimal NetSales, decimal Collections,
                                       string CommissionBase, decimal BaseAmount, decimal CommissionRate, decimal Adjustment,
                                       decimal Commission, string? Notes);

/// <summary>What the page edits on a line of a draft: the rate, the adjustment and the notes (the rest comes from the month).</summary>
public sealed record CommissionLineEdit(int CommissionLineID, decimal CommissionRate, decimal Adjustment, string? Notes);

/// <summary>A run with its lines and the totals of CommissionsTotals.</summary>
public sealed record CommissionRunView(CommissionRunRow Run, List<CommissionLineRow> Lines, decimal NetSales, decimal Collections,
                                       decimal Commission);

/// <summary>The commissions of a rep: posted, paid and payable (RepCommissionBalanceQuery).</summary>
public sealed record RepPayableRow(int SalesRepID, string RepName, decimal Posted, decimal Paid, decimal Payable);

/// <summary>modSalesReps, the commissions (plan 8, batch 8E-2, docs/97): a monthly run (CommissionRuns + CommissionLines), a line per
/// rep from RepPerformanceQuery, edited as a draft, posted (journal source COMMISSION through SyncJournal: 5530 on 2330), taken back,
/// deleted as a draft, and paid by a cash voucher of category COMMISSION (TreasuryService.PostCommissionVoucherAsync). Same checks,
/// order and Arabic messages as the module.</summary>
public sealed class CommissionService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string Form = "frmCommissions";

    private async Task<string> SyncJournalAsync(ActingUser user) => journal is null ? "" : (await journal.SyncAsync(user)).Message;

    private static string Month(DateTime m) => m.ToString("yyyy/MM", CultureInfo.InvariantCulture);

    /// <summary>modSalesReps.CanCommissions: the screen opens, SALES_REPS, then the action of the button.</summary>
    private async Task<string> CanCommissionsAsync(int employeeId, ScreenAction action)
    {
        string open = await permissions.OpenProblemAsync(employeeId, Form);
        if (open.Length > 0)
        {
            return open;
        }
        if (!await permissions.HasPermissionAsync(employeeId, "SALES_REPS"))
        {
            return "لا تملك صلاحية المندوبين وعمولاتهم.";
        }
        if ((await permissions.ActionProblemAsync(employeeId, Form, action)).Length > 0)
        {
            return "لا تملك هذه الصلاحية في شاشة عمولات المندوبين.";
        }
        return "";
    }

    /// <summary>modAssets.MonthEnd.</summary>
    public static DateTime MonthEnd(DateTime d) => new DateTime(d.Year, d.Month, 1).AddMonths(1).AddDays(-1);

    /// <summary>modSalesReps.CalcCommission: Max(0, Round(base x rate, 2) + adjustment).</summary>
    public static decimal CalcCommission(decimal baseAmount, decimal rate, decimal adjustment)
    {
        decimal c = RepService.RoundMoney(baseAmount * rate) + adjustment;
        return c < 0 ? 0 : c;
    }

    // ------------------------------------------------------------------ lists

    public async Task<List<CommissionRunRow>> RunsAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var counts = await db.CommissionLines.AsNoTracking().GroupBy(l => l.CommissionRunID)
            .Select(g => new { g.Key, Count = g.Count() }).ToDictionaryAsync(x => x.Key, x => x.Count);
        return (await db.CommissionRuns.AsNoTracking().OrderByDescending(r => r.RunMonth).ToListAsync())
            .Select(r => Row(r, counts.GetValueOrDefault(r.CommissionRunID))).ToList();
    }

    private static CommissionRunRow Row(CommissionRuns r, int lines) =>
        new(r.CommissionRunID, r.RunNumber, r.RunMonth, r.Status, r.TotalAmount, r.PostedAt, lines);

    /// <summary>CommissionsShow / CommissionsTotals: the run, its lines by rep name and their sums.</summary>
    public async Task<CommissionRunView?> RunAsync(int runId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var r = await db.CommissionRuns.AsNoTracking().FirstOrDefaultAsync(x => x.CommissionRunID == runId);
        if (r is null)
        {
            return null;
        }
        var reps = await db.SalesReps.AsNoTracking().ToDictionaryAsync(s => s.SalesRepID, s => s.RepNameEn);
        var lines = (await db.CommissionLines.AsNoTracking().Where(l => l.CommissionRunID == runId).ToListAsync())
            .OrderBy(l => l.RepName, StringComparer.Ordinal)
            .Select(l => new CommissionLineRow(l.CommissionLineID, l.SalesRepID,
                                               english && !string.IsNullOrWhiteSpace(reps.GetValueOrDefault(l.SalesRepID)) ? reps[l.SalesRepID]! : l.RepName ?? "",
                                               l.NetSales, l.Collections, l.CommissionBase, l.BaseAmount, l.CommissionRate, l.Adjustment,
                                               l.Commission, l.Notes)).ToList();
        return new CommissionRunView(Row(r, lines.Count), lines, lines.Sum(l => l.NetSales), lines.Sum(l => l.Collections),
                                     lines.Sum(l => l.Commission));
    }

    /// <summary>RepCommissionBalanceQuery: the posted, paid and payable commissions of every rep (those with any).</summary>
    public async Task<List<RepPayableRow>> PayablesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await SavedQueryRunner.RunAsync(db, "RepCommissionBalanceQuery", new Dictionary<string, object?>(), [], english);
        return rows.Select(r => new RepPayableRow((int)r.Num("SalesRepID"), r.Text("RepName"), r.Num("Posted"), r.Num("Paid"), r.Num("Payable")))
                   .Where(r => r.Posted != 0 || r.Paid != 0).OrderBy(r => r.RepName, StringComparer.Ordinal).ToList();
    }

    /// <summary>modSalesReps.RepPayable: posted commissions not paid yet.</summary>
    public static async Task<decimal> RepPayableAsync(RetailDbContext db, int salesRepId) =>
        (await SavedQueryRunner.RunAsync(db, "RepCommissionBalanceQuery", new Dictionary<string, object?>(),
                                         [new QueryFilter("SalesRepID", "=", salesRepId)], false)).FirstOrDefault()?.Num("Payable") ?? 0;

    /// <summary>modSalesReps.CommissionVoucherProblem: a cash voucher paying a commission: the rep and his payable balance.</summary>
    public static async Task<string> CommissionVoucherProblemAsync(RetailDbContext db, string voucherType, string category, int? salesRepId,
                                                                   decimal amount)
    {
        if (category != "COMMISSION")
        {
            return "";
        }
        if (voucherType != "OUT")
        {
            return "صرف العمولة يكون بسند صرف.";
        }
        if (salesRepId is null)
        {
            return "اختر المندوب.";
        }
        decimal payable = await RepPayableAsync(db, salesRepId.Value);
        return amount > payable
            ? "المبلغ أكبر من عمولات المندوب المستحقة (" + payable.ToString("#,##0.00", CultureInfo.InvariantCulture) + ")."
            : "";
    }

    // ------------------------------------------------------------------ the lines of a month

    /// <summary>modSalesReps.SaveCommissionAmounts: the base and the commission of a line.</summary>
    private static void SaveAmounts(CommissionLines l)
    {
        l.BaseAmount = l.CommissionBase == "COLLECTION" ? l.Collections : l.NetSales;
        l.Commission = CalcCommission(l.BaseAmount, l.CommissionRate, l.Adjustment);
    }

    private static async Task UpdateRunTotalAsync(RetailDbContext db, int runId)
    {
        var run = await db.CommissionRuns.FirstAsync(r => r.CommissionRunID == runId);
        run.TotalAmount = await db.CommissionLines.Where(l => l.CommissionRunID == runId).SumAsync(l => (decimal?)l.Commission) ?? 0;
        await db.SaveChangesAsync();
    }

    /// <summary>RepPerformanceQuery of the month (SetPeriod first day .. month end), read before the transaction of the run.</summary>
    private static async Task<List<ReportRow>> PerformanceAsync(RetailDbContext db, DateTime runMonth)
    {
        var period = new Dictionary<string, object?>
        {
            ["PeriodStart"] = new DateTime(runMonth.Year, runMonth.Month, 1), ["PeriodEnd"] = runMonth.Date.AddDays(1),
        };
        return await SavedQueryRunner.RunAsync(db, "RepPerformanceQuery", period, [], false);
    }

    /// <summary>modSalesReps.AddCommissionLines: a line for each rep with sales or collections in the month (RepPerformanceQuery).</summary>
    private static async Task AddLinesAsync(RetailDbContext db, int runId, List<ReportRow> rows)
    {
        var centers = await db.SalesReps.AsNoTracking().ToDictionaryAsync(s => s.SalesRepID, s => s.CostCenterID);
        foreach (var p in rows.Where(p => p.Num("NetSales") != 0 || p.Num("Collections") != 0)
                              .OrderBy(p => p.Text("RepName"), StringComparer.Ordinal))
        {
            int rep = (int)p.Num("SalesRepID");
            string name = p.Text("RepName");
            string kind = p.Text("CommissionBase");
            var l = new CommissionLines
            {
                CommissionRunID = runId, SalesRepID = rep, RepName = name.Length > 100 ? name[..100] : name,
                CostCenterID = centers.GetValueOrDefault(rep), NetSales = p.Num("NetSales"), Collections = p.Num("Collections"),
                CommissionBase = kind.Length > 0 ? kind : "SALES", CommissionRate = p.Num("CommissionRate"), Adjustment = 0,
            };
            SaveAmounts(l);
            db.CommissionLines.Add(l);
        }
        await db.SaveChangesAsync();
        await UpdateRunTotalAsync(db, runId);
    }

    // ------------------------------------------------------------------ draft, posting

    /// <summary>modSalesReps.CreateCommissionRun.</summary>
    public async Task<StockResult> CreateAsync(ActingUser user, DateTime anyDayOfMonth)
    {
        string msg = await CanCommissionsAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        var m = MonthEnd(anyDayOfMonth.Date);
        await using var db = await factory.CreateDbContextAsync();
        if (await db.CommissionRuns.AnyAsync(r => r.RunMonth == m))
        {
            return StockResult.Refused("يوجد مسير عمولات لشهر " + Month(m) + " بالفعل.");
        }
        if (new DateTime(m.Year, m.Month, 1) > DateTime.Today)
        {
            return StockResult.Refused("لا يُنشأ مسير لشهر لم يبدأ.");
        }
        msg = StockService.ClosedPeriodProblem(m, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        var rows = await PerformanceAsync(db, m);
        await using var tx = await db.Database.BeginTransactionAsync();
        var run = new CommissionRuns
        {
            RunNumber = await NumberSequences.NextNumberAsync(db, "COMMISSION_RUN"), RunMonth = m, Status = "DRAFT", TotalAmount = 0,
            EmployeeID = user.EmployeeID,
        };
        db.CommissionRuns.Add(run);
        await db.SaveChangesAsync();
        await AddLinesAsync(db, run.CommissionRunID, rows);
        Audit.LogAction(db, user, "COMMISSION_CREATE", "CommissionRuns", m.ToString("yyyy-MM", CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", run.CommissionRunID, run.RunNumber);
    }

    private static async Task<string?> StatusAsync(RetailDbContext db, int runId) =>
        await db.CommissionRuns.Where(r => r.CommissionRunID == runId).Select(r => r.Status).FirstOrDefaultAsync();

    /// <summary>modSalesReps.RebuildCommissionRun: the draft again from the documents of the month (the adjustments are lost).</summary>
    public async Task<StockResult> RebuildAsync(ActingUser user, int runId)
    {
        string msg = await CanCommissionsAsync(user.EmployeeID, ScreenAction.Edit);
        await using var db = await factory.CreateDbContextAsync();
        if (msg.Length == 0 && await StatusAsync(db, runId) != "DRAFT")
        {
            msg = "المسير ليس مسودة.";
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        var month = (await db.CommissionRuns.AsNoTracking().FirstAsync(r => r.CommissionRunID == runId)).RunMonth;
        var rows = await PerformanceAsync(db, month);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.CommissionLines.RemoveRange(await db.CommissionLines.Where(l => l.CommissionRunID == runId).ToListAsync());
        await db.SaveChangesAsync();
        await AddLinesAsync(db, runId, rows);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", runId);
    }

    /// <summary>frmCommissionLines + CommissionLineChanged: the rate, adjustment and notes of the lines of a draft (each edit audited
    /// as the bound grid of Access), then the commission of every line and the total of the run (RecalcCommissionRun).</summary>
    public async Task<StockResult> SaveLinesAsync(ActingUser user, int runId, IReadOnlyList<CommissionLineEdit> edits)
    {
        string msg = await CanCommissionsAsync(user.EmployeeID, ScreenAction.Edit);
        await using var db = await factory.CreateDbContextAsync();
        if (msg.Length == 0 && await StatusAsync(db, runId) != "DRAFT")
        {
            msg = "المسير ليس مسودة.";
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var lines = await db.CommissionLines.Where(l => l.CommissionRunID == runId).ToListAsync();
        foreach (var e in edits)
        {
            var l = lines.FirstOrDefault(x => x.CommissionLineID == e.CommissionLineID);
            if (l is null)
            {
                continue;
            }
            string notes = (e.Notes ?? "").Trim();
            string? newNotes = notes.Length == 0 ? null : notes.Length > 150 ? notes[..150] : notes;
            if (l.CommissionRate == e.CommissionRate && l.Adjustment == e.Adjustment && l.Notes == newNotes)
            {
                continue;
            }
            var before = Audit.Snapshot("CommissionLines", l);
            l.CommissionRate = e.CommissionRate;
            l.Adjustment = e.Adjustment;
            l.Notes = newNotes;
            SaveAmounts(l);
            await db.SaveChangesAsync();
            await LineAudit.EditedAsync(db, user, "EDIT", "CommissionLines", l.CommissionLineID, before, l);
        }
        foreach (var l in lines)
        {
            SaveAmounts(l);
        }
        await db.SaveChangesAsync();
        await UpdateRunTotalAsync(db, runId);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", runId);
    }

    /// <summary>modSalesReps.PostCommissionRun: the lines recalculated, then the checks, POSTED, the audit row and SyncJournal.</summary>
    public async Task<StockResult> PostAsync(ActingUser user, int runId)
    {
        string msg = await CanCommissionsAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var run = await db.CommissionRuns.FirstOrDefaultAsync(r => r.CommissionRunID == runId);
        if (run is null || run.Status != "DRAFT")
        {
            return StockResult.Refused("المسير غير موجود أو مرحَّل.");
        }
        var rm = run.RunMonth;
        var lines = await db.CommissionLines.Where(l => l.CommissionRunID == runId).ToListAsync();
        foreach (var l in lines)
        {
            SaveAmounts(l);
        }
        await db.SaveChangesAsync();
        await UpdateRunTotalAsync(db, runId);
        if (lines.Count == 0)
        {
            msg = "المسير بلا أسطر.";
        }
        else if (lines.Any(l => l.CommissionRate < 0 || l.CommissionRate >= 1))
        {
            msg = "نسبة العمولة بين 0% و 100%.";
        }
        else
        {
            msg = StockService.ClosedPeriodProblem(rm, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        run.Status = "POSTED";
        run.PostedAt = DateTime.Now;
        run.EmployeeID = user.EmployeeID;
        Audit.LogAction(db, user, "COMMISSION_POST", "CommissionRuns", rm.ToString("yyyy-MM", CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), runId, run.RunNumber);
    }

    /// <summary>modSalesReps.UnpostCommissionRun: not when a rep was paid more than what stays posted without this run.</summary>
    public async Task<StockResult> UnpostAsync(ActingUser user, int runId)
    {
        string msg = await CanCommissionsAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var run = await db.CommissionRuns.FirstOrDefaultAsync(r => r.CommissionRunID == runId);
        if (run is null || run.Status != "POSTED")
        {
            return StockResult.Refused("المسير غير مرحَّل.");
        }
        string p = "";
        foreach (var l in await db.CommissionLines.AsNoTracking().Where(l => l.CommissionRunID == runId).ToListAsync())
        {
            if (await RepPayableAsync(db, l.SalesRepID) < l.Commission)
            {
                p = l.RepName + ": صُرف له جزء من هذه العمولات. ألغِ سند الصرف أولًا.";
                break;
            }
        }
        if (p.Length == 0)
        {
            p = StockService.ClosedPeriodProblem(run.RunMonth, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        if (p.Length > 0)
        {
            return StockResult.Refused(p);
        }
        run.Status = "DRAFT";
        run.PostedAt = null;
        Audit.LogAction(db, user, "COMMISSION_UNPOST", "CommissionRuns", runId.ToString(CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), runId, run.RunNumber);
    }

    /// <summary>modSalesReps.DeleteCommissionRun: a draft only; the lines cascade.</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int runId)
    {
        string msg = await CanCommissionsAsync(user.EmployeeID, ScreenAction.Delete);
        await using var db = await factory.CreateDbContextAsync();
        if (msg.Length == 0 && await StatusAsync(db, runId) != "DRAFT")
        {
            msg = "تُحذف المسودة فقط: ألغِ الترحيل أولًا.";
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        var run = await db.CommissionRuns.FirstAsync(r => r.CommissionRunID == runId);
        var snapshot = Audit.Snapshot("CommissionRuns", run);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.CommissionLines.RemoveRange(await db.CommissionLines.Where(l => l.CommissionRunID == runId).ToListAsync());
        db.CommissionRuns.Remove(run);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "COMMISSION_DELETE", "CommissionRuns", runId, snapshot);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", runId);
    }
}
