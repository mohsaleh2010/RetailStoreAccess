using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;

namespace RetailStore.Data.Services;

/// <summary>A fiscal period of lstPeriods (FiscalPeriodsRefresh): Closed = its year closing exists.</summary>
public sealed record FiscalPeriodRow(int FiscalPeriodID, string PeriodName, DateTime StartDate, DateTime EndDate, bool Closed);

/// <summary>What frmFiscalPeriods proposes for the next period: the start (locked after the first period), the end a year later and
/// the name; First = no period yet.</summary>
public sealed record NextFiscalPeriod(string PeriodName, DateTime StartDate, DateTime EndDate, bool First);

/// <summary>A fiscal year (key) of cboYear of frmPeriodClosing: the key = the year its period ends in.</summary>
public sealed record FiscalYearRow(int FiscalKey, string Name, DateTime StartDate, DateTime EndDate, bool Closed, decimal NetProfit);

/// <summary>A line of lstHistory of frmPeriodClosing (CLOSING_HISTORY).</summary>
public sealed record ClosingHistoryRow(int PeriodClosingID, string ActionType, DateTime? ClosedThrough, int? FiscalYear, string EmployeeName,
                                       DateTime CreatedAt, string Notes);

/// <summary>modFiscal and modClosing (plan 8, batch 8G-1, docs/100): the fiscal periods (FiscalPeriods in order, no overlap, no gap;
/// a closing keyed by the year its period ends in, calendar years before the first period), the closed period (Settings.ClosedThrough,
/// ClosePeriod / ReopenPeriod, PeriodClosings) and the year closing (CloseFiscalYear: every revenue and expense account back to zero,
/// the net to retained earnings 3300, FiscalYearClosings + lines, journal source YEAR_CLOSE; ReopenFiscalYear). Same checks, order and
/// Arabic messages as the modules.</summary>
public sealed class FiscalService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, JournalService? journal = null)
{
    public const string PeriodsForm = "frmFiscalPeriods";
    public const string ClosingForm = "frmPeriodClosing";
    public const int RetainedEarnings = 3300;

    private static string GDate(DateTime d) => StockService.GDate(d);

    private static string Money(decimal v) => v.ToString("#,##0.00", System.Globalization.CultureInfo.InvariantCulture);

    // ------------------------------------------------------------------ the periods and their keys

    /// <summary>modClosing.FirstEntryYear: the year of the first entry (the year closings left out), else this year.</summary>
    public static async Task<int> FirstEntryYearAsync(RetailDbContext db, DateTime today) =>
        (await FirstEntryAsync(db))?.Year ?? today.Year;

    private static async Task<DateTime?> FirstEntryAsync(RetailDbContext db) =>
        await db.JournalEntries.AsNoTracking().Where(e => e.SourceType != "YEAR_CLOSE").MinAsync(e => (DateTime?)e.EntryDate);

    private static Task<List<FiscalPeriods>> PeriodsAsync(RetailDbContext db) =>
        db.FiscalPeriods.AsNoTracking().OrderBy(p => p.StartDate).ToListAsync();

    /// <summary>FiscalYearStart: the first day of the period whose key is the year; 1 January for a calendar year.</summary>
    public static DateTime YearStart(IEnumerable<FiscalPeriods> periods, int key) =>
        periods.FirstOrDefault(p => p.EndDate.Year == key)?.StartDate.Date ?? new DateTime(key, 1, 1);

    /// <summary>FiscalYearEnd: the last day of the period whose key is the year; 31 December for a calendar year.</summary>
    public static DateTime YearEnd(IEnumerable<FiscalPeriods> periods, int key) =>
        periods.FirstOrDefault(p => p.EndDate.Year == key)?.EndDate.Date ?? new DateTime(key, 12, 31);

    /// <summary>FiscalKeyName: the name of the period, else the year.</summary>
    public static string KeyName(IEnumerable<FiscalPeriods> periods, int key) =>
        periods.FirstOrDefault(p => p.EndDate.Year == key)?.PeriodName ?? key.ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>FiscalKeys: the calendar years with entries before the first period (or until last year when there is none), then the
    /// periods, oldest first.</summary>
    public static async Task<List<int>> KeysAsync(RetailDbContext db, DateTime today)
    {
        var periods = await PeriodsAsync(db);
        int lastCalendar = periods.Count > 0 ? periods[0].StartDate.Year - 1 : today.Year - 1;
        var keys = new List<int>();
        for (int y = await FirstEntryYearAsync(db, today); y <= lastCalendar; y++)
        {
            keys.Add(y);
        }
        keys.AddRange(periods.Select(p => p.EndDate.Year));
        return keys;
    }

    // ------------------------------------------------------------------ adding and deleting a period

    /// <summary>modFiscal.CanFiscal.</summary>
    private async Task<string> CanFiscalAsync(int employeeId, ScreenAction action)
    {
        if (!await permissions.HasPermissionAsync(employeeId, "PERIOD_CLOSE"))
        {
            return "لا تملك صلاحية الفترات المالية (إقفال الفترات).";
        }
        if ((await permissions.ActionProblemAsync(employeeId, PeriodsForm, action)).Length > 0)
        {
            return "لا تملك صلاحية " + (action == ScreenAction.Add ? "الإضافة" : "الحذف") + " في شاشة الفترات المالية.";
        }
        return "";
    }

    /// <summary>modFiscal.FiscalPeriodProblem: "" when the period can be added after the last one.</summary>
    public static async Task<string> PeriodProblemAsync(RetailDbContext db, string? name, DateTime? start, DateTime? end)
    {
        name = (name ?? "").Trim();
        if (name.Length == 0)
        {
            return "اكتب اسم الفترة.";
        }
        if (start is null || end is null)
        {
            return "أدخل بداية الفترة ونهايتها.";
        }
        var startDay = start.Value.Date;
        var endDay = end.Value.Date;
        if (endDay < startDay)
        {
            return "نهاية الفترة لا تكون قبل بدايتها.";
        }
        if (startDay.AddMonths(24) <= endDay)
        {
            return "الفترة المالية لا تزيد على 24 شهرًا.";
        }
        if (await db.FiscalPeriods.AnyAsync(p => p.PeriodName == name))
        {
            return "توجد فترة بهذا الاسم.";
        }
        var last = await db.FiscalPeriods.MaxAsync(p => (DateTime?)p.EndDate);
        if (last is { } lastEnd)
        {
            if (startDay != lastEnd.Date.AddDays(1))
            {
                return "تبدأ الفترة الجديدة في " + GDate(lastEnd.Date.AddDays(1)) +
                       "، اليوم التالي لنهاية آخر فترة: لا تداخل ولا فجوة بين الفترات.";
            }
            if (endDay.Year == lastEnd.Year)
            {
                return "لا تنتهي فترتان في سنة ميلادية واحدة: إقفال الفترة يُعرف بسنة نهايتها.";
            }
            return "";
        }
        // the first period: after the last closed year; on 1 January, or before the first entry
        var closedEnd = await db.FiscalYearClosings.MaxAsync(c => (DateTime?)c.ClosingDate);
        if (closedEnd is { } ce && startDay <= ce.Date)
        {
            return "تبدأ الفترة الأولى بعد آخر سنة مقفلة (" + GDate(ce) + ").";
        }
        if (startDay.Day != 1 || startDay.Month != 1)
        {
            var earliest = await FirstEntryAsync(db);
            if (earliest is { } e && e.Date < startDay)
            {
                return "توجد قيود قبل " + GDate(startDay) + " (أولها " + GDate(e) + "). " +
                       "ابدأ الفترة الأولى في 1 يناير، فتبقى السنوات قبلها ميلادية، أو قبل أول قيد.";
            }
        }
        return "";
    }

    /// <summary>modFiscal.AddFiscalPeriod, then FISCAL_PERIOD_ADD.</summary>
    public async Task<string> AddPeriodAsync(ActingUser user, string? name, DateTime? start, DateTime? end, string? notes = null)
    {
        string msg = await CanFiscalAsync(user.EmployeeID, ScreenAction.Add);
        await using var db = await factory.CreateDbContextAsync();
        if (msg.Length == 0)
        {
            msg = await PeriodProblemAsync(db, name, start, end);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        name = name!.Trim();
        db.FiscalPeriods.Add(new FiscalPeriods { PeriodName = name, StartDate = start!.Value.Date, EndDate = end!.Value.Date,
                                                 Notes = (notes ?? "").Trim() });
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "FISCAL_PERIOD_ADD", "FiscalPeriods", name, GDate(start.Value) + " - " + GDate(end.Value));
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>modFiscal.DeleteLastFiscalPeriod: only the last period, and only while it is not closed.</summary>
    public async Task<string> DeleteLastPeriodAsync(ActingUser user)
    {
        string msg = await CanFiscalAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var last = await db.FiscalPeriods.OrderByDescending(p => p.StartDate).FirstOrDefaultAsync();
        if (last is null)
        {
            return "لا توجد فترات.";
        }
        if (await YearIsClosedAsync(db, last.EndDate.Year))
        {
            return "الفترة مقفلة. أعد فتحها أولًا من شاشة إقفال الفترات.";
        }
        var before = Audit.Snapshot("FiscalPeriods", last);
        db.FiscalPeriods.Remove(last);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "FISCAL_PERIOD_DELETE", "FiscalPeriods", last.FiscalPeriodID, before);
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>lstPeriods of FiscalPeriodsRefresh, oldest first.</summary>
    public async Task<List<FiscalPeriodRow>> PeriodsAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var closed = (await db.FiscalYearClosings.AsNoTracking().Select(c => (int)c.FiscalYear).ToListAsync()).ToHashSet();
        return (await PeriodsAsync(db)).Select(p => new FiscalPeriodRow(p.FiscalPeriodID, p.PeriodName, p.StartDate, p.EndDate,
                                                                         closed.Contains(p.EndDate.Year))).ToList();
    }

    /// <summary>The proposal of FiscalPeriodsRefresh: the day after the last period (locked), or 1 January of the first entry (else of
    /// this year); the end a year later; the name = the year, or "start/end".</summary>
    public async Task<NextFiscalPeriod> NextPeriodAsync(DateTime? today = null)
    {
        var now = (today ?? DateTime.Today).Date;
        await using var db = await factory.CreateDbContextAsync();
        var last = await db.FiscalPeriods.MaxAsync(p => (DateTime?)p.EndDate);
        DateTime start;
        if (last is { } l)
        {
            start = l.Date.AddDays(1);
        }
        else
        {
            start = new DateTime((await FirstEntryAsync(db))?.Year ?? now.Year, 1, 1);
        }
        var end = start.AddYears(1).AddDays(-1);
        string name = start.Year == end.Year ? end.Year.ToString(System.Globalization.CultureInfo.InvariantCulture)
                                             : start.Year + "/" + end.Year;
        return new NextFiscalPeriod(name, start, end, last is null);
    }

    // ------------------------------------------------------------------ the closed period

    /// <summary>modClosing.CanClose.</summary>
    private async Task<string> CanCloseAsync(int employeeId) =>
        await permissions.HasPermissionAsync(employeeId, "PERIOD_CLOSE") ? "" : "لا تملك صلاحية إقفال الفترات.";

    /// <summary>modClosing.JournalReady: every operation must have its entry before a period closes.</summary>
    private async Task<string> JournalReadyAsync(ActingUser user)
    {
        string msg = journal is null ? "" : (await journal.SyncAsync(user)).Message;
        return msg.Length > 0 ? "أصلح هذا أولًا، ثم أقفل:\n" + msg : "";
    }

    private async Task<string> SyncJournalAsync(ActingUser user) => journal is null ? "" : (await journal.SyncAsync(user)).Message;

    /// <summary>modClosing.LogClosing: a row of PeriodClosings and the audit line PERIOD_ + the action.</summary>
    private static void LogClosing(RetailDbContext db, ActingUser user, string action, DateTime? through, DateTime? previous, int? fiscalYear,
                                   string? notes)
    {
        notes = (notes ?? "").Trim();
        db.PeriodClosings.Add(new PeriodClosings
        {
            ActionType = action, ClosedThrough = through, PreviousThrough = previous, FiscalYear = (short?)fiscalYear,
            Notes = notes.Length > 0 ? (notes.Length > 255 ? notes[..255] : notes) : null, EmployeeID = user.EmployeeID,
        });
        Audit.LogAction(db, user, "PERIOD_" + action, "Settings", through is { } t ? GDate(t) : "", notes);
    }

    private static async Task SetClosedThroughAsync(RetailDbContext db, DateTime? through)
    {
        var s = await db.Settings.FirstAsync(x => x.SettingID == 1);
        s.ClosedThrough = through?.Date;
    }

    /// <summary>modClosing.ClosePeriod: nothing dated until the day may be added, changed or deleted.</summary>
    public async Task<string> ClosePeriodAsync(ActingUser user, DateTime through, string? notes, DateTime? today = null)
    {
        var now = (today ?? DateTime.Today).Date;
        string msg = await CanCloseAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return msg;
        }
        through = through.Date;
        await using var db = await factory.CreateDbContextAsync();
        var previous = (await SettingsReader.ReadAsync(db)).ClosedThrough?.Date;
        if (through >= now)
        {
            msg = "يُقفل ما قبل اليوم فقط: اختر تاريخًا قبل " + GDate(now) + ".";
        }
        else if (previous is { } p && through <= p)
        {
            msg = "الفترة مقفلة حتى " + GDate(p) + " بالفعل. لإرجاعها استخدم «إعادة الفتح».";
        }
        else
        {
            msg = await JournalReadyAsync(user);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        await SetClosedThroughAsync(db, through);
        LogClosing(db, user, "CLOSE", through, previous, null, notes);
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>modClosing.ReopenPeriod: through = the new last closed day (earlier than now), or null to open everything.</summary>
    public async Task<string> ReopenPeriodAsync(ActingUser user, DateTime? through, string? notes)
    {
        string msg = await CanCloseAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var previous = (await SettingsReader.ReadAsync(db)).ClosedThrough?.Date;
        var lastYearEnd = await db.FiscalYearClosings.MaxAsync(c => (DateTime?)c.ClosingDate);
        if (previous is null)
        {
            msg = "لا توجد فترة مقفلة.";
        }
        else if (through is { } t && t.Date >= previous.Value)
        {
            msg = "اختر تاريخًا قبل " + GDate(previous.Value) + "، أو اترك التاريخ فارغًا لفتح كل الفترات.";
        }
        else if (lastYearEnd is { } ye && (through is null || through.Value < ye))
        {
            msg = "السنة " + ye.Year + " مقفلة بقيد إقفال. أعد فتح السنة أولًا.";
        }
        else if ((notes ?? "").Trim().Length == 0)
        {
            msg = "اكتب سبب إعادة الفتح.";
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        await SetClosedThroughAsync(db, through?.Date);
        LogClosing(db, user, "REOPEN", through?.Date, previous, null, notes);
        await db.SaveChangesAsync();
        return "";
    }

    // ------------------------------------------------------------------ the fiscal year

    public static Task<bool> YearIsClosedAsync(RetailDbContext db, int key) => db.FiscalYearClosings.AnyAsync(c => c.FiscalYear == key);

    /// <summary>modClosing.YearNetProfit: revenue - expenses still open until the last day of the year (credit positive).</summary>
    public static async Task<decimal> YearNetProfitAsync(RetailDbContext db, DateTime yearEnd)
    {
        var next = yearEnd.Date.AddDays(1);
        return await (from l in db.JournalLines.AsNoTracking()
                      join e in db.JournalEntries.AsNoTracking() on l.EntryID equals e.EntryID
                      join a in db.Accounts.AsNoTracking() on l.AccountCode equals a.AccountCode
                      where e.EntryDate < next && (a.AccountType == "REVENUE" || a.AccountType == "EXPENSE")
                      select l.Credit - l.Debit).SumAsync();
    }

    /// <summary>modClosing.YearCloseProblem: the key = the year its fiscal period ends in.</summary>
    private async Task<string> YearCloseProblemAsync(RetailDbContext db, int employeeId, int key, DateTime today)
    {
        string msg = await CanCloseAsync(employeeId);
        if (msg.Length > 0)
        {
            return msg;
        }
        var periods = await PeriodsAsync(db);
        if (await YearIsClosedAsync(db, key))
        {
            return "السنة " + KeyName(periods, key) + " مقفلة بالفعل.";
        }
        if (YearEnd(periods, key) >= today)
        {
            return "تُقفل السنة بعد انتهائها (بعد " + GDate(YearEnd(periods, key)) + ").";
        }
        var keys = await KeysAsync(db, today);
        if (periods.Count > 0 && !keys.Contains(key))
        {
            return "السنة " + key + " ليست في الفترات المالية. أضفها في شاشة «الفترات المالية».";
        }
        foreach (int y in keys.Where(y => y < key))
        {
            if (await YearIsClosedAsync(db, y))
            {
                continue;
            }
            var from = YearStart(periods, y);
            var to = YearEnd(periods, y).AddDays(1);
            if (await db.JournalEntries.AnyAsync(e => e.EntryDate >= from && e.EntryDate < to))
            {
                return "أقفل السنة " + KeyName(periods, y) + " أولًا: السنوات تُقفل بالترتيب.";
            }
        }
        return "";
    }

    /// <summary>modClosing.CloseFiscalYear: the closing entry on the last day of the year, every revenue and expense account back to
    /// zero and the net to 3300; the year closed through its last day; then SyncJournal (YEAR_CLOSE).</summary>
    public async Task<string> CloseYearAsync(ActingUser user, int key, string? notes, DateTime? today = null)
    {
        var now = (today ?? DateTime.Today).Date;
        await using var db = await factory.CreateDbContextAsync();
        string msg = await YearCloseProblemAsync(db, user.EmployeeID, key, now);
        if (msg.Length == 0)
        {
            msg = await JournalReadyAsync(user);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        var periods = await PeriodsAsync(db);
        var yearEnd = YearEnd(periods, key);
        string name = KeyName(periods, key);
        var previous = (await SettingsReader.ReadAsync(db)).ClosedThrough?.Date;
        var next = yearEnd.AddDays(1);
        var nets = await (from l in db.JournalLines.AsNoTracking()
                          join e in db.JournalEntries.AsNoTracking() on l.EntryID equals e.EntryID
                          join a in db.Accounts.AsNoTracking() on l.AccountCode equals a.AccountCode
                          where e.EntryDate < next && (a.AccountType == "REVENUE" || a.AccountType == "EXPENSE")
                          group l by l.AccountCode into g
                          select new { AccountCode = g.Key, Net = g.Sum(x => x.Debit) - g.Sum(x => x.Credit) }).ToListAsync();
        await using var tx = await db.Database.BeginTransactionAsync();
        string text = ("إقفال السنة " + name + ((notes ?? "").Trim().Length > 0 ? " - " + notes!.Trim() : ""));
        var h = new FiscalYearClosings
        {
            FiscalYear = (short)key, ClosingNumber = "FY-" + key, ClosingDate = yearEnd, NetProfit = 0, EmployeeID = user.EmployeeID,
            Notes = text.Length > 255 ? text[..255] : text,
        };
        db.FiscalYearClosings.Add(h);
        await db.SaveChangesAsync();
        short n = 0;
        decimal profit = 0;
        foreach (var r in nets.Where(r => r.Net != 0).OrderBy(r => r.AccountCode))
        {
            n++;
            db.FiscalYearClosingLines.Add(Line(h.YearClosingID, n, r.AccountCode, r.Net < 0 ? -r.Net : 0, r.Net > 0 ? r.Net : 0, "إقفال السنة " + name));
            profit -= r.Net;
        }
        if (n > 0 && profit != 0)
        {
            n++;
            db.FiscalYearClosingLines.Add(Line(h.YearClosingID, n, RetainedEarnings, profit < 0 ? -profit : 0, profit > 0 ? profit : 0,
                                               (profit >= 0 ? "صافي ربح السنة " : "صافي خسارة السنة ") + name));
        }
        h.NetProfit = profit;
        if (previous is null || yearEnd > previous)
        {
            await SetClosedThroughAsync(db, yearEnd);
        }
        LogClosing(db, user, "YEAR_CLOSE", previous is null || yearEnd > previous ? yearEnd : previous, previous, key, notes);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return await SyncJournalAsync(user);
    }

    private static FiscalYearClosingLines Line(int closingId, short number, int account, decimal debit, decimal credit, string text) => new()
    {
        YearClosingID = closingId, LineNumber = number, AccountCode = account, Debit = debit, Credit = credit,
        LineText = text.Length > 150 ? text[..150] : text,
    };

    /// <summary>modClosing.ReopenFiscalYear: removes the last year closing and opens that year; then SyncJournal removes its entry.</summary>
    public async Task<string> ReopenYearAsync(ActingUser user, int key, string? notes)
    {
        string msg = await CanCloseAsync(user.EmployeeID);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        var lastKey = await db.FiscalYearClosings.MaxAsync(c => (int?)c.FiscalYear);
        if (!await YearIsClosedAsync(db, key))
        {
            msg = "السنة " + key + " غير مقفلة.";
        }
        else if (lastKey != key)
        {
            msg = "تُعاد فتح آخر سنة مقفلة فقط (" + lastKey + ").";
        }
        else if ((notes ?? "").Trim().Length == 0)
        {
            msg = "اكتب سبب إعادة فتح السنة.";
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        var periods = await PeriodsAsync(db);
        var previous = (await SettingsReader.ReadAsync(db)).ClosedThrough?.Date;
        var opened = YearStart(periods, key).AddDays(-1);             // the last day of the year before
        var closing = await db.FiscalYearClosings.Where(c => c.FiscalYear == key).ToListAsync();
        var ids = closing.Select(c => c.YearClosingID).ToList();
        db.FiscalYearClosingLines.RemoveRange(db.FiscalYearClosingLines.Where(l => ids.Contains(l.YearClosingID)));
        db.FiscalYearClosings.RemoveRange(closing);
        if (previous is { } p && p > opened)
        {
            await SetClosedThroughAsync(db, opened);
        }
        LogClosing(db, user, "YEAR_OPEN", previous is { } q && q > opened ? opened : previous, previous, key, notes);
        await db.SaveChangesAsync();
        return await SyncJournalAsync(user);
    }

    // ------------------------------------------------------------------ the screen frmPeriodClosing

    /// <summary>The last closed day (lblState), null when nothing is closed.</summary>
    public async Task<DateTime?> ClosedThroughAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await SettingsReader.ReadAsync(db)).ClosedThrough?.Date;
    }

    /// <summary>cboYear of PeriodClosingLoad with lblYearInfo: every key, the latest first, with its days, whether it is closed and its
    /// net profit (the closing's when closed, else YearNetProfit); Pick = the latest that has ended.</summary>
    public async Task<(List<FiscalYearRow> Years, int Pick)> YearsAsync(DateTime? today = null)
    {
        var now = (today ?? DateTime.Today).Date;
        await using var db = await factory.CreateDbContextAsync();
        var periods = await PeriodsAsync(db);
        var keys = await KeysAsync(db, now);
        if (keys.Count == 0)
        {
            keys.Add(now.Year - 1);
        }
        var closings = await db.FiscalYearClosings.AsNoTracking().ToDictionaryAsync(c => (int)c.FiscalYear, c => c.NetProfit);
        var rows = new List<FiscalYearRow>();
        foreach (int y in Enumerable.Reverse(keys))
        {
            var end = YearEnd(periods, y);
            bool closed = closings.TryGetValue(y, out var net);
            rows.Add(new FiscalYearRow(y, KeyName(periods, y), YearStart(periods, y), end, closed,
                                       closed ? net : await YearNetProfitAsync(db, end)));
        }
        int pick = rows.FirstOrDefault(r => r.EndDate < now)?.FiscalKey ?? rows[0].FiscalKey;
        return (rows, pick);
    }

    /// <summary>lstHistory (CLOSING_HISTORY): the closings and reopenings, the latest first.</summary>
    public async Task<List<ClosingHistoryRow>> HistoryAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await (from p in db.PeriodClosings.AsNoTracking()
                          join e in db.Employees.AsNoTracking() on p.EmployeeID equals e.EmployeeID
                          orderby p.PeriodClosingID descending
                          select new { p, e.EmployeeName }).Take(200).ToListAsync();
        return rows.Select(r => new ClosingHistoryRow(r.p.PeriodClosingID, r.p.ActionType, r.p.ClosedThrough, r.p.FiscalYear,
                                                      r.EmployeeName, r.p.CreatedAt,
                                                      r.p.Notes ?? "")).ToList();
    }
}
