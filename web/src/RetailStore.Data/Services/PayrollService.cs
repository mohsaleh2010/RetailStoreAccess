using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Domain.Common;

namespace RetailStore.Data.Services;

/// <summary>A payroll run of the list (cboRun of frmPayroll, RUN_ROWS); Stage = DRAFT, POSTED, or PAID once its payment is recorded.</summary>
public sealed record PayrollRunRow(int PayrollRunID, string RunNumber, DateTime PayMonth, string Status, decimal PaidAmount,
                                   DateTime? PaidDate, string? PaidFrom, int? BankID, int? CashBoxID, DateTime CreatedAt,
                                   int LineCount, decimal SumNet)
{
    public string Stage => Status == "POSTED" && PaidAmount != 0 ? "PAID" : Status;
}

/// <summary>A line of a run (frmPayrollLines).</summary>
public sealed record PayrollLineRow(int PayrollLineID, int EmployeeID, string EmployeeName, bool IsSaudi, decimal Basic, decimal Housing,
                                    decimal OtherAllow, decimal Overtime, decimal Additions, decimal AbsenceDeduction,
                                    decimal AdvanceDeduction, decimal OtherDeduction, decimal GosiWage, decimal GosiEmployee,
                                    decimal GosiEmployer, decimal NetPay, string? Notes, decimal InsuredWage = 0,
                                    bool SalaryTaxExempt = false, decimal SalaryTax = 0)
{
    /// <summary>PayrollSheetQuery.Gross.</summary>
    public decimal Gross => Basic + Housing + OtherAllow + Overtime + Additions;
}

/// <summary>What the page edits on a line of a draft (the EDITABLE fields of frmPayrollLines).</summary>
public sealed record PayrollLineEdit(int PayrollLineID, decimal Overtime, decimal Additions, decimal AbsenceDeduction,
                                     decimal AdvanceDeduction, decimal OtherDeduction, string? Notes);

/// <summary>qryPayrollTotals of a run.</summary>
public sealed record PayrollTotals(int LineCount, decimal SumSalaries, decimal SumAllowances, decimal SumGosiER, decimal SumGosi,
                                   decimal SumAdvance, decimal SumOtherDed, decimal SumNet, decimal SumTax = 0)
{
    public static PayrollTotals Of(IReadOnlyCollection<PayrollLineRow> l) =>
        new(l.Count, l.Sum(x => x.Basic + x.Housing - x.AbsenceDeduction), l.Sum(x => x.OtherAllow + x.Overtime + x.Additions),
            l.Sum(x => x.GosiEmployer), l.Sum(x => x.GosiEmployee + x.GosiEmployer), l.Sum(x => x.AdvanceDeduction),
            l.Sum(x => x.OtherDeduction), l.Sum(x => x.NetPay), l.Sum(x => x.SalaryTax));
}

/// <summary>A run with its lines by employee name and their totals.</summary>
public sealed record PayrollRunView(PayrollRunRow Run, List<PayrollLineRow> Lines, PayrollTotals Totals);

/// <summary>The GOSI rates of the settings (Settings.GosiEmployeeRate / GosiEmployerRate / GosiNonSaudiRate / GosiMaxWage /
/// GosiMinWage); FullWage = Egypt (docs/116): the wage without an insured wage is basic + housing + the other allowances.</summary>
/// FullWage = Egypt also takes the salary tax (docs/117) on TaxBrackets (SalaryTaxBrackets) after TaxExemption.</summary>
public sealed record GosiRates(decimal EmployeeRate, decimal EmployerRate, decimal NonSaudiRate, decimal MaxWage, decimal MinWage = 0,
                               bool FullWage = false, decimal TaxExemption = 0, IReadOnlyList<SalaryTaxBracket>? TaxBrackets = null);

/// <summary>A row of SalaryTaxBrackets (docs/117): UpTo 0 = no top; FlatAbove 0 = the brackets before it are never dropped.</summary>
public sealed record SalaryTaxBracket(decimal UpTo, decimal Rate, decimal FlatAbove);

/// <summary>The amounts of a line (CalcPayLine): the net, the GOSI wage, the two shares and the Egyptian salary tax.</summary>
public readonly record struct PayAmounts(decimal Net, decimal Wage, decimal GosiEmployee, decimal GosiEmployer, decimal SalaryTax = 0);

/// <summary>modPayroll on the web (plan 8, batch 8H-2, docs/105): the monthly payroll (PayrollRuns + PayrollLines) made from the
/// employees on payroll with the advance installment, edited as a draft, posted (journal source PAYROLL through SyncJournal),
/// paid from a bank or a cash box (PAYROLL_PAYMENT), each step taken back, and the GOSI rates of the coming payrolls. Same
/// checks, order and Arabic messages as the module.</summary>
public sealed class PayrollService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, TreasuryService treasury,
                                   JournalService? journal = null)
{
    public const string Form = "frmPayroll";

    private async Task<string> SyncJournalAsync(ActingUser user) => journal is null ? "" : (await journal.SyncAsync(user)).Message;

    private static string Month(DateTime m) => m.ToString("yyyy/MM", CultureInfo.InvariantCulture);

    private static string Money(decimal v) => v.ToString("#,##0.00", CultureInfo.InvariantCulture);

    /// <summary>modPayroll.CanPayroll (after the screen opens): PAYROLL, then the action of the button.</summary>
    private async Task<string> CanPayrollAsync(int employeeId, ScreenAction action)
    {
        string open = await permissions.OpenProblemAsync(employeeId, Form);
        if (open.Length > 0)
        {
            return open;
        }
        if (!await permissions.HasPermissionAsync(employeeId, "PAYROLL"))
        {
            return "لا تملك صلاحية مسير الرواتب.";
        }
        if ((await permissions.ActionProblemAsync(employeeId, Form, action)).Length > 0)
        {
            return "لا تملك هذه الصلاحية في شاشة مسير الرواتب.";
        }
        return "";
    }

    // ------------------------------------------------------------------ amounts

    /// <summary>The GOSI rates of the settings.</summary>
    public static GosiRates RatesOf(Settings s) => new(s.GosiEmployeeRate, s.GosiEmployerRate, s.GosiNonSaudiRate, s.GosiMaxWage,
                                                       s.GosiMinWage, CountryRules.Normalize(s.CountryCode) == "EG");

    public async Task<GosiRates> RatesAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await RatesAsync(db);
    }

    /// <summary>The rates with the salary tax brackets and the personal exemption (docs/117).</summary>
    private static async Task<GosiRates> RatesAsync(RetailDbContext db)
    {
        var s = await SettingsReader.ReadAsync(db);
        var brackets = (await db.SalaryTaxBrackets.AsNoTracking().ToListAsync())
            .Select(b => new SalaryTaxBracket(b.UpTo, b.TaxRate, b.FlatAbove)).ToList();
        return RatesOf(s) with { TaxExemption = s.SalaryTaxExemption, TaxBrackets = brackets };
    }

    /// <summary>modPayroll.AnnualSalaryTax (= tools/salary_tax_reference.annual_tax, docs/117): the brackets with a top in order, then
    /// the one with no top; above the FlatAbove of a bracket (the last such one) the income up to its top is taxed at its rate, then
    /// what is above at the following brackets; VBA Round half to even.</summary>
    public static decimal AnnualSalaryTax(decimal income, IReadOnlyList<SalaryTaxBracket>? brackets)
    {
        if (income <= 0 || brackets is null)
        {
            return 0;
        }
        var rows = brackets.Where(b => b.UpTo > 0).OrderBy(b => b.UpTo).Concat(brackets.Where(b => b.UpTo <= 0).Take(1)).ToList();
        int k = -1;
        for (int i = 0; i < rows.Count; i++)
        {
            if (rows[i].FlatAbove > 0 && income > rows[i].FlatAbove)
            {
                k = i;
            }
        }
        decimal tax = 0, lower = 0, upper;
        if (k >= 0)
        {
            upper = rows[k].UpTo > 0 && rows[k].UpTo < income ? rows[k].UpTo : income;
            tax = upper * rows[k].Rate;
            lower = upper;
        }
        for (int i = k + 1; i < rows.Count; i++)
        {
            if (income > lower)
            {
                upper = rows[i].UpTo > 0 && rows[i].UpTo < income ? rows[i].UpTo : income;
                if (upper > lower)
                {
                    tax += (upper - lower) * rows[i].Rate;
                    lower = upper;
                }
            }
        }
        return Math.Round(tax, 2, MidpointRounding.ToEven);
    }

    /// <summary>modPayroll.MonthlySalaryTax: (the taxable of the month x 12 - the exemption) rounded down to 10, taxed, / 12.</summary>
    public static decimal MonthlySalaryTax(decimal taxable, decimal exemption, IReadOnlyList<SalaryTaxBracket>? brackets)
    {
        decimal annual = taxable * 12 - exemption;
        if (annual <= 0)
        {
            return 0;
        }
        annual = Math.Floor(annual / 10) * 10;
        return Math.Round(AnnualSalaryTax(annual, brackets) / 12, 2, MidpointRounding.ToEven);
    }

    /// <summary>modPayroll.InsuranceWage (= tools/sim.py Store.insurance_wage, docs/116): the insured wage of the employee when
    /// typed, else the salary (Egypt: basic + housing + the other allowances; Saudi Arabia: basic + housing), at least the minimum
    /// (a wage of 0 stays 0), at most the maximum (0 = no limit).</summary>
    public static decimal InsuranceWage(decimal basic, decimal housing, decimal otherAllow, decimal insuredWage, bool fullWage,
                                        decimal minWage, decimal maxWage)
    {
        decimal w;
        if (insuredWage > 0)
        {
            w = insuredWage;
        }
        else if (fullWage)
        {
            w = basic + housing + otherAllow;
        }
        else
        {
            w = basic + housing;
        }
        if (minWage > 0 && w > 0 && w < minWage)
        {
            w = minWage;
        }
        if (maxWage > 0 && w > maxWage)
        {
            w = maxWage;
        }
        return w;
    }

    /// <summary>modPayroll.CalcPayLine (= tools/sim.py Store.payroll_line): the GOSI wage = InsuranceWage; a citizen (IsSaudi) pays the employee rate and the employer the employer rate, another only the employer the non-Saudi
    /// rate (VBA Round: half to even); in Egypt the salary tax of an employee not exempt (docs/117) on gross - absence - the
    /// employee's share; net = gross - absence - advance - penalties - the employee's share - the salary tax.</summary>
    public static PayAmounts CalcPayLine(GosiRates rates, decimal basic, decimal housing, decimal otherAllow, decimal overtime,
                                         decimal additions, decimal absence, decimal advance, decimal otherDed, bool isSaudi,
                                         decimal insuredWage = 0, bool taxExempt = false)
    {
        decimal wage = InsuranceWage(basic, housing, otherAllow, insuredWage, rates.FullWage, rates.MinWage, rates.MaxWage);
        decimal ee = isSaudi ? Math.Round(wage * rates.EmployeeRate, 2, MidpointRounding.ToEven) : 0;
        decimal er = Math.Round(wage * (isSaudi ? rates.EmployerRate : rates.NonSaudiRate), 2, MidpointRounding.ToEven);
        decimal tax = rates.FullWage && !taxExempt
            ? MonthlySalaryTax(basic + housing + otherAllow + overtime + additions - absence - ee, rates.TaxExemption, rates.TaxBrackets)
            : 0;
        decimal net = basic + housing + otherAllow + overtime + additions - absence - advance - otherDed - ee - tax;
        return new PayAmounts(net, wage, ee, er, tax);
    }

    /// <summary>modPayroll.SaveLineAmounts: GOSI and the net of a line.</summary>
    private static void SaveLineAmounts(PayrollLines l, GosiRates rates)
    {
        var a = CalcPayLine(rates, l.Basic, l.Housing, l.OtherAllow, l.Overtime, l.Additions, l.AbsenceDeduction, l.AdvanceDeduction,
                            l.OtherDeduction, l.IsSaudi, l.InsuredWage, l.SalaryTaxExempt);
        l.NetPay = a.Net;
        l.SalaryTax = a.SalaryTax;
        l.GosiWage = a.Wage;
        l.GosiEmployee = a.GosiEmployee;
        l.GosiEmployer = a.GosiEmployer;
    }

    // ------------------------------------------------------------------ lists

    public async Task<List<PayrollRunRow>> RunsAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var sums = await db.PayrollLines.AsNoTracking().GroupBy(l => l.PayrollRunID)
            .Select(g => new { g.Key, Count = g.Count(), Net = g.Sum(l => l.NetPay) }).ToListAsync();
        var byRun = sums.ToDictionary(x => x.Key);
        return (await db.PayrollRuns.AsNoTracking().OrderByDescending(r => r.PayMonth).ToListAsync())
            .Select(r => Row(r, byRun.TryGetValue(r.PayrollRunID, out var s) ? s.Count : 0, byRun.TryGetValue(r.PayrollRunID, out var t) ? t.Net : 0))
            .ToList();
    }

    private static PayrollRunRow Row(PayrollRuns r, int lines, decimal net) =>
        new(r.PayrollRunID, r.RunNumber, r.PayMonth, r.Status, r.PaidAmount, r.PaidDate, r.PaidFrom, r.BankID, r.CashBoxID, r.CreatedAt,
            lines, net);

    /// <summary>PayrollShow / PayrollTotals: the run, its lines by employee name and qryPayrollTotals.</summary>
    public async Task<PayrollRunView?> RunAsync(int runId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var r = await db.PayrollRuns.AsNoTracking().FirstOrDefaultAsync(x => x.PayrollRunID == runId);
        if (r is null)
        {
            return null;
        }
        var lines = (await db.PayrollLines.AsNoTracking().Where(l => l.PayrollRunID == runId).ToListAsync())
            .OrderBy(l => l.EmployeeName, StringComparer.Ordinal)
            .Select(l => new PayrollLineRow(l.PayrollLineID, l.EmployeeID, l.EmployeeName ?? "", l.IsSaudi, l.Basic, l.Housing, l.OtherAllow,
                                            l.Overtime, l.Additions, l.AbsenceDeduction, l.AdvanceDeduction, l.OtherDeduction, l.GosiWage,
                                            l.GosiEmployee, l.GosiEmployer, l.NetPay, l.Notes, l.InsuredWage, l.SalaryTaxExempt,
                                            l.SalaryTax)).ToList();
        return new PayrollRunView(Row(r, lines.Count, lines.Sum(l => l.NetPay)), lines, PayrollTotals.Of(lines));
    }

    /// <summary>The advance balance of each employee of a run (what the advance deduction may reach, PayrollProblem).</summary>
    public async Task<Dictionary<int, decimal>> AdvanceBalancesAsync(int runId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var ids = await db.PayrollLines.AsNoTracking().Where(l => l.PayrollRunID == runId).Select(l => l.EmployeeID).Distinct().ToListAsync();
        var d = new Dictionary<int, decimal>();
        foreach (int id in ids)
        {
            d[id] = await TreasuryService.AdvanceBalanceAsync(db, id);
        }
        return d;
    }

    /// <summary>The active banks and cash boxes of cboBank / cboBox (BANK_ROWS / CASHBOX_ROWS), and DefaultBankID.</summary>
    public async Task<(List<(int Id, string Name)> Banks, List<(int Id, string Name)> Boxes, int? DefaultBank)> ChoicesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        static string N(string ar, string? en, bool e) => e && !string.IsNullOrWhiteSpace(en) ? en : ar;
        var banks = (await db.Banks.AsNoTracking().Where(b => b.IsActive).ToListAsync())
            .Select(b => (b.BankID, N(b.BankName, b.BankNameEn, english))).OrderBy(b => b.Item2, StringComparer.Ordinal).ToList();
        var boxes = (await db.CashBoxes.AsNoTracking().Where(b => b.IsActive).ToListAsync())
            .Select(b => (b.CashBoxID, N(b.BoxName, b.BoxNameEn, english))).OrderBy(b => b.Item2, StringComparer.Ordinal).ToList();
        return (banks, boxes, (await SettingsReader.ReadAsync(db)).DefaultBankID);
    }

    // ------------------------------------------------------------------ the lines of a month

    /// <summary>modPayroll.AddLines: a line for every active employee on payroll (with a basic salary), with the advance installment:
    /// the installment (or all the balance when 0), not more than what the salary leaves.</summary>
    private static async Task AddLinesAsync(RetailDbContext db, int runId)
    {
        var rates = await RatesAsync(db);
        var people = (await db.Employees.AsNoTracking().Where(e => e.OnPayroll && e.IsActive && e.BasicSalary > 0).ToListAsync())
            .OrderBy(e => e.EmployeeName, StringComparer.Ordinal).ToList();
        foreach (var e in people)
        {
            var l = new PayrollLines
            {
                PayrollRunID = runId, EmployeeID = e.EmployeeID,
                EmployeeName = e.EmployeeName.Length > 100 ? e.EmployeeName[..100] : e.EmployeeName, CostCenterID = e.CostCenterID,
                IsSaudi = e.IsSaudi, InsuredWage = e.InsuredWage, SalaryTaxExempt = e.SalaryTaxExempt, Basic = e.BasicSalary, Housing = e.HousingAllowance, OtherAllow = e.TransportAllowance + e.OtherAllowance,
                Overtime = 0, Additions = 0, AbsenceDeduction = 0, OtherDeduction = 0,
            };
            decimal advance = await TreasuryService.AdvanceBalanceAsync(db, e.EmployeeID);
            if (e.AdvanceInstallment > 0 && advance > e.AdvanceInstallment)
            {
                advance = e.AdvanceInstallment;
            }
            decimal room = CalcPayLine(rates, l.Basic, l.Housing, l.OtherAllow, 0, 0, 0, 0, 0, l.IsSaudi, l.InsuredWage,
                                       l.SalaryTaxExempt).Net;
            if (advance > room)
            {
                advance = room;
            }
            if (advance < 0)
            {
                advance = 0;
            }
            l.AdvanceDeduction = advance;
            SaveLineAmounts(l, rates);
            db.PayrollLines.Add(l);
        }
        await db.SaveChangesAsync();
    }

    // ------------------------------------------------------------------ draft, posting, payment

    /// <summary>modPayroll.CreatePayroll.</summary>
    public async Task<StockResult> CreateAsync(ActingUser user, DateTime anyDayOfMonth)
    {
        string msg = await CanPayrollAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        var m = CommissionService.MonthEnd(anyDayOfMonth.Date);
        await using var db = await factory.CreateDbContextAsync();
        if (await db.PayrollRuns.AnyAsync(r => r.PayMonth == m))
        {
            return StockResult.Refused("يوجد مسير لشهر " + Month(m) + " بالفعل.");
        }
        if (new DateTime(m.Year, m.Month, 1) > DateTime.Today)
        {
            return StockResult.Refused("لا يُنشأ مسير لشهر لم يبدأ.");
        }
        if (!await db.Employees.AnyAsync(e => e.OnPayroll && e.IsActive && e.BasicSalary > 0))
        {
            return StockResult.Refused("لا يوجد موظفون في مسير الرواتب: حدّد «في مسير الرواتب» والراتب الأساسي في شاشة المستخدمين.");
        }
        msg = StockService.ClosedPeriodProblem(m, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var run = new PayrollRuns
        {
            RunNumber = await NumberSequences.NextNumberAsync(db, "PAYROLL"), PayMonth = m, Status = "DRAFT", PaidAmount = 0,
            EmployeeID = user.EmployeeID,
        };
        db.PayrollRuns.Add(run);
        await db.SaveChangesAsync();
        await AddLinesAsync(db, run.PayrollRunID);
        Audit.LogAction(db, user, "PAYROLL_CREATE", "PayrollRuns", m.ToString("yyyy-MM", CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", run.PayrollRunID, run.RunNumber);
    }

    private static async Task<PayrollRuns?> FindAsync(RetailDbContext db, int runId) =>
        await db.PayrollRuns.FirstOrDefaultAsync(r => r.PayrollRunID == runId);

    /// <summary>modPayroll.RebuildPayroll: the draft again from the employees' data (the changes made in it are lost).</summary>
    public async Task<StockResult> RebuildAsync(ActingUser user, int runId)
    {
        string msg = await CanPayrollAsync(user.EmployeeID, ScreenAction.Edit);
        await using var db = await factory.CreateDbContextAsync();
        if (msg.Length == 0 && (await FindAsync(db, runId))?.Status != "DRAFT")
        {
            msg = "المسير ليس مسودة.";
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        db.PayrollLines.RemoveRange(await db.PayrollLines.Where(l => l.PayrollRunID == runId).ToListAsync());
        await db.SaveChangesAsync();
        await AddLinesAsync(db, runId);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", runId);
    }

    /// <summary>frmPayrollLines + PayrollLineChanged: the overtime, additions, deductions and notes of the lines of a draft, each
    /// edit audited as the bound grid of Access (AuditFormBefore / AuditFormAfter on PayrollLines), with GOSI and the net of the line
    /// (RecalcPayroll for the rest).</summary>
    public async Task<StockResult> SaveLinesAsync(ActingUser user, int runId, IReadOnlyList<PayrollLineEdit> edits)
    {
        string msg = await CanPayrollAsync(user.EmployeeID, ScreenAction.Edit);
        await using var db = await factory.CreateDbContextAsync();
        if (msg.Length == 0 && (await FindAsync(db, runId))?.Status != "DRAFT")
        {
            msg = "المسير ليس مسودة.";
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        var rates = await RatesAsync(db);
        await using var tx = await db.Database.BeginTransactionAsync();
        var lines = await db.PayrollLines.Where(l => l.PayrollRunID == runId).ToListAsync();
        foreach (var e in edits)
        {
            var l = lines.FirstOrDefault(x => x.PayrollLineID == e.PayrollLineID);
            if (l is null)
            {
                continue;
            }
            string notes = (e.Notes ?? "").Trim();
            string? newNotes = notes.Length == 0 ? null : notes.Length > 150 ? notes[..150] : notes;
            if (l.Overtime == e.Overtime && l.Additions == e.Additions && l.AbsenceDeduction == e.AbsenceDeduction &&
                l.AdvanceDeduction == e.AdvanceDeduction && l.OtherDeduction == e.OtherDeduction && l.Notes == newNotes)
            {
                continue;
            }
            var before = Audit.Snapshot("PayrollLines", l);
            l.Overtime = e.Overtime;
            l.Additions = e.Additions;
            l.AbsenceDeduction = e.AbsenceDeduction;
            l.AdvanceDeduction = e.AdvanceDeduction;
            l.OtherDeduction = e.OtherDeduction;
            l.Notes = newNotes;
            SaveLineAmounts(l, rates);
            await db.SaveChangesAsync();
            await LineAudit.EditedAsync(db, user, "EDIT", "PayrollLines", l.PayrollLineID, before, l);
        }
        foreach (var l in lines)
        {
            SaveLineAmounts(l, rates);
        }
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", runId);
    }

    /// <summary>modPayroll.PayrollProblem: the checks of a draft before posting, line by line by employee name ("" = fine).</summary>
    private static async Task<string> PayrollProblemAsync(RetailDbContext db, int runId)
    {
        var lines = (await db.PayrollLines.AsNoTracking().Where(l => l.PayrollRunID == runId).ToListAsync())
            .OrderBy(l => l.EmployeeName, StringComparer.Ordinal).ToList();
        if (lines.Count == 0)
        {
            return "المسير بلا أسطر.";
        }
        foreach (var l in lines)
        {
            if (l.Overtime < 0 || l.Additions < 0 || l.AbsenceDeduction < 0 || l.AdvanceDeduction < 0 || l.OtherDeduction < 0)
            {
                return l.EmployeeName + ": المبالغ لا تكون سالبة.";
            }
            if (l.AbsenceDeduction > l.Basic + l.Housing)
            {
                return l.EmployeeName + ": خصم الغياب أكبر من الأساسي والسكن.";
            }
            decimal balance = await TreasuryService.AdvanceBalanceAsync(db, l.EmployeeID);
            if (l.AdvanceDeduction > balance)
            {
                return l.EmployeeName + ": خصم السلفة أكبر من رصيد سلفه (" + Money(balance) + ").";
            }
            if (l.NetPay < 0)
            {
                return l.EmployeeName + ": الخصومات أكبر من الراتب.";
            }
        }
        return "";
    }

    /// <summary>modPayroll.PostPayroll: RecalcPayroll, PayrollProblem, the closed period, POSTED, the audit row and SyncJournal.</summary>
    public async Task<StockResult> PostAsync(ActingUser user, int runId)
    {
        string msg = await CanPayrollAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var run = await FindAsync(db, runId);
        if (run is null || run.Status != "DRAFT")
        {
            return StockResult.Refused("المسير غير موجود أو مرحَّل.");
        }
        var pm = run.PayMonth;
        var rates = await RatesAsync(db);
        foreach (var l in await db.PayrollLines.Where(l => l.PayrollRunID == runId).ToListAsync())
        {
            SaveLineAmounts(l, rates);                        // RecalcPayroll
        }
        await db.SaveChangesAsync();
        msg = await PayrollProblemAsync(db, runId);
        if (msg.Length == 0)
        {
            msg = StockService.ClosedPeriodProblem(pm, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        run.Status = "POSTED";
        run.EmployeeID = user.EmployeeID;
        Audit.LogAction(db, user, "PAYROLL_POST", "PayrollRuns", pm.ToString("yyyy-MM", CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), runId, run.RunNumber);
    }

    /// <summary>modPayroll.UnpostPayroll: not a paid run, nor one with a posted run after it (its advance deductions rely on it).</summary>
    public async Task<StockResult> UnpostAsync(ActingUser user, int runId)
    {
        string msg = await CanPayrollAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var run = await FindAsync(db, runId);
        if (run is null || run.Status != "POSTED")
        {
            msg = "المسير غير مرحَّل.";
        }
        else if (run.PaidAmount != 0)
        {
            msg = "المسير مصروف: ألغِ الصرف أولًا.";
        }
        else if (await db.PayrollRuns.AnyAsync(r => r.Status == "POSTED" && r.PayMonth > run.PayMonth))
        {
            msg = "يوجد مسير مرحَّل بعده: خصومات السلف فيه تعتمد على هذا المسير.";
        }
        else
        {
            msg = StockService.ClosedPeriodProblem(run.PayMonth, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        run!.Status = "DRAFT";
        Audit.LogAction(db, user, "PAYROLL_UNPOST", "PayrollRuns", runId.ToString(CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), runId, run.RunNumber);
    }

    /// <summary>modPayroll.DeletePayroll: a draft only; the lines cascade.</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int runId)
    {
        string msg = await CanPayrollAsync(user.EmployeeID, ScreenAction.Delete);
        await using var db = await factory.CreateDbContextAsync();
        var run = await FindAsync(db, runId);
        if (msg.Length == 0 && run?.Status != "DRAFT")
        {
            msg = "تُحذف المسودة فقط: ألغِ الترحيل أولًا.";
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        var snapshot = Audit.Snapshot("PayrollRuns", run!);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.PayrollLines.RemoveRange(await db.PayrollLines.Where(l => l.PayrollRunID == runId).ToListAsync());
        db.PayrollRuns.Remove(run!);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "PAYROLL_DELETE", "PayrollRuns", runId, snapshot);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", runId);
    }

    /// <summary>modPayroll.PayPayroll: the net of a posted run paid on a day of its month or after (not after today) from an active
    /// bank, or from a cash box the user may use whose balance that day covers it; then the closed period, the payment fields, the
    /// audit row and SyncJournal (PAYROLL_PAYMENT: 2310 against the bank or the box).</summary>
    public async Task<StockResult> PayAsync(ActingUser user, int runId, DateTime? paidDate, string? paidFrom, int? bankId, int? cashBoxId)
    {
        string msg = await CanPayrollAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var run = await FindAsync(db, runId);
        if (run is null || run.Status != "POSTED")
        {
            return StockResult.Refused("رحّل المسير أولًا، ثم سجّل صرفه.");
        }
        if (run.PaidAmount != 0)
        {
            return StockResult.Refused("المسير مصروف بالفعل.");
        }
        decimal net = await db.PayrollLines.Where(l => l.PayrollRunID == runId).SumAsync(l => (decimal?)l.NetPay) ?? 0;
        var pm = run.PayMonth;
        string from = paidFrom ?? "";
        if (paidDate is not { } paid)
        {
            msg = "اكتب تاريخ الصرف.";
        }
        else if (paid.Date > DateTime.Today)
        {
            msg = "تاريخ الصرف بعد اليوم.";
        }
        else if (paid.Date < new DateTime(pm.Year, pm.Month, 1))
        {
            msg = "تاريخ الصرف قبل شهر المسير.";
        }
        else if (from == "BANK")
        {
            if (!await db.Banks.AnyAsync(b => b.IsActive && b.BankID == (bankId ?? 0)))
            {
                msg = "اختر البنك.";
            }
        }
        else if (from == "CASHBOX")
        {
            if (cashBoxId is not { } box)
            {
                msg = "اختر الصندوق.";
            }
            else if (!await treasury.CanUseBoxAsync(db, user.EmployeeID, box, user.RepDay))
            {
                msg = await treasury.BoxUseProblemAsync(db, user.EmployeeID, box, user.RepDay);
            }
            else if (await TreasuryService.CashBoxBalanceAsync(db, box, paid.Date.AddDays(1)) < net)
            {
                msg = "رصيد الصندوق في " + StockService.GDate(paid) + " أقل من صافي الرواتب (" + Money(net) + ").";
            }
        }
        else
        {
            msg = "اختر الصرف من بنك أو صندوق.";
        }
        if (msg.Length == 0)
        {
            msg = StockService.ClosedPeriodProblem(paidDate!.Value, (await SettingsReader.ReadAsync(db)).ClosedThrough);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        run.PaidDate = paidDate!.Value.Date;
        run.PaidFrom = from;
        run.BankID = from == "BANK" ? bankId : null;
        run.CashBoxID = from == "CASHBOX" ? cashBoxId : null;
        run.PaidAmount = net;
        Audit.LogAction(db, user, "PAYROLL_PAY", "PayrollRuns", runId.ToString(CultureInfo.InvariantCulture),
                        net.ToString("0.00", CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), runId, run.RunNumber);
    }

    /// <summary>modPayroll.UndoPayrollPayment: not once reconciled in a bank reconciliation, nor in a closed period.</summary>
    public async Task<StockResult> UndoPayAsync(ActingUser user, int runId)
    {
        string msg = await CanPayrollAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var run = await FindAsync(db, runId);
        if (run is null || run.PaidAmount == 0)
        {
            return StockResult.Refused("المسير غير مصروف.");
        }
        if (await db.BankClearings.AnyAsync(c => c.SourceType == "PAYROLL_PAYMENT" && c.SourceID == runId))
        {
            return StockResult.Refused("الصرف مطابق في تسوية بنكية: ألغِ مطابقته أولًا.");
        }
        if (run.PaidDate is { } paid)
        {
            msg = StockService.ClosedPeriodProblem(paid, (await SettingsReader.ReadAsync(db)).ClosedThrough);
            if (msg.Length > 0)
            {
                return StockResult.Refused(msg);
            }
        }
        run.PaidDate = null;
        run.PaidFrom = null;
        run.BankID = null;
        run.CashBoxID = null;
        run.PaidAmount = 0;
        Audit.LogAction(db, user, "PAYROLL_UNPAY", "PayrollRuns", runId.ToString(CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, await SyncJournalAsync(user), runId, run.RunNumber);
    }

    /// <summary>modPayroll.SaveGosiRates: the rates of the coming payrolls (a posted payroll keeps its amounts). The three rates are
    /// fractions (0.0975 = 9.75%), the maximum wage 0 = none; the minimum insured wage (docs/116) 0 = none, null = kept.</summary>
    public async Task<StockResult> SaveGosiRatesAsync(ActingUser user, decimal? employeeRate, decimal? employerRate, decimal? nonSaudiRate,
                                                      decimal? maxWage, decimal? minWage = null, decimal? taxExemption = null)
    {
        string msg = await CanPayrollAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        foreach (var v in new[] { employeeRate, employerRate, nonSaudiRate })
        {
            if (v is null)
            {
                return StockResult.Refused("اكتب النسب الثلاث.");
            }
            if (v < 0 || v >= 1)
            {
                return StockResult.Refused("النسبة بين 0% و 100%.");
            }
        }
        if (maxWage is null || maxWage < 0)
        {
            return StockResult.Refused("اكتب الحد الأعلى للأجر الخاضع (0 = بلا حد).");
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.FirstAsync(x => x.SettingID == 1);
        decimal min = minWage ?? s.GosiMinWage;
        if (min < 0)
        {
            return StockResult.Refused("اكتب الحد الأدنى لأجر الاشتراك (0 = بلا حد).");
        }
        if (maxWage > 0 && min > maxWage)
        {
            return StockResult.Refused("الحد الأدنى لأجر الاشتراك أكبر من الحد الأعلى.");
        }
        decimal exemption = taxExemption ?? s.SalaryTaxExemption;
        if (exemption < 0)
        {
            return StockResult.Refused("اكتب الإعفاء الشخصي السنوي لضريبة كسب العمل.");
        }
        s.GosiEmployeeRate = employeeRate!.Value;
        s.GosiEmployerRate = employerRate!.Value;
        s.GosiNonSaudiRate = nonSaudiRate!.Value;
        s.GosiMaxWage = maxWage.Value;
        s.GosiMinWage = min;
        s.SalaryTaxExemption = exemption;
        Audit.LogAction(db, user, "GOSI_RATES", "Settings");
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "");
    }
}
