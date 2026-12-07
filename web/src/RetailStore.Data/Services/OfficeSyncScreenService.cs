using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Domain.Common;

namespace RetailStore.Data.Services;

/// <summary>A run of the office tasks (a line of lstLog = OfficeSyncLog).</summary>
public sealed record OfficeSyncLogRow(int OfficeSyncLogID, DateTime RunAt, string ComputerName, string RunKind, int JournalAdded,
                                      int JournalUpdated, int JournalRemoved, int EInvoicesSent, int EInvoicesFailed, string Problem);

/// <summary>What frmOfficeSync shows (OfficeSyncShow): the setting, the last run and its problem, the automatic run stopped or on
/// another computer (AutoNote, "" = none), the warning colour (Danger = stale or failed) and the e-invoices waiting.</summary>
public sealed record OfficeSyncScreenState(string Computer, int Minutes, DateTime? LastAt, string LastResult, string AutoNote, bool Danger,
                                           bool EInvoiceEnabled, int Waiting, string ThisComputer);

/// <summary>The office tasks screen of Access on the web (plan 8, batch 8J-1, docs/107): frmOfficeSync and modOfficeSync
/// (OfficeSyncLoad / OfficeSyncShow, OfficeSyncSave, OfficeSyncRunNow) with the same checks and messages. The run itself is
/// OfficeSyncService (plan 7A, docs/85) = RunOfficeSync, written in OfficeSyncLog with the name of the web server.</summary>
public sealed class OfficeSyncScreenService(IDbContextFactory<RetailDbContext> factory, JournalService journal,
                                            Func<ActingUser, EInvoiceService>? sender = null)
{
    public const string Form = "frmOfficeSync";
    public const int MaxLogRows = 200;

    /// <summary>The message of OfficeSyncSave after a save.</summary>
    public const string SavedMessage = "تم حفظ إعداد مهام المكتب.";

    /// <summary>The «way» column of lstLog: IIf(RunKind = 'AUTO', 'تلقائي', 'يدوي').</summary>
    public static string KindName(string kind) => kind == "AUTO" ? "تلقائي" : "يدوي";

    /// <summary>One run at a time from the web (m_running of modOfficeSync): a second «run now» meanwhile is told so.</summary>
    private static readonly SemaphoreSlim Running = new(1, 1);

    private static readonly HttpClient SharedHttp = new(new SocketsHttpHandler { PooledConnectionLifetime = TimeSpan.FromMinutes(10) });

    /// <summary>The name a run from the web writes in OfficeSyncLog.ComputerName: never the name of an Access computer.</summary>
    public static string WebComputerName()
    {
        string name = "WEB-" + Environment.MachineName;
        return name.Length <= 64 ? name : name[..64];
    }

    /// <summary>OfficeSyncShow.</summary>
    public async Task<OfficeSyncScreenState> StateAsync(DateTime now)
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        int minutes = s.OfficeSyncMinutes ?? 0;
        string computer = (s.OfficeSyncComputer ?? "").Trim();
        string lastResult = s.OfficeSyncLastResult ?? "";
        string note = computer.Length == 0 || minutes == 0 ? "(التشغيل التلقائي متوقف)"
                    : OfficeSyncService.IsNamed(computer, WebComputerName()) ? "" : "(تعمل تلقائيًا على جهاز آخر)";
        int waiting = !s.EInvoiceEnabled ? 0
                    : await db.SalesInvoices.CountAsync(h => h.ZatcaStatus == "PENDING") + await db.SalesReturns.CountAsync(r => r.ZatcaStatus == "PENDING");
        bool danger = OfficeSyncRules.IsStale(s.OfficeSyncLastAt, minutes, now) || lastResult.Length > 0;
        return new OfficeSyncScreenState(computer, minutes, s.OfficeSyncLastAt, lastResult, note, danger, s.EInvoiceEnabled, waiting,
                                         WebComputerName());
    }

    /// <summary>lstLog of OfficeSyncShow: the last 200 runs, the latest first.</summary>
    public async Task<List<OfficeSyncLogRow>> LogAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.OfficeSyncLog.AsNoTracking().OrderByDescending(l => l.RunAt).ThenByDescending(l => l.OfficeSyncLogID).Take(MaxLogRows)
                    .ToListAsync())
            .Select(l => new OfficeSyncLogRow(l.OfficeSyncLogID, l.RunAt, l.ComputerName ?? "", l.RunKind ?? "", l.JournalAdded ?? 0,
                                              l.JournalUpdated ?? 0, l.JournalRemoved ?? 0, l.EInvoicesSent ?? 0, l.EInvoicesFailed ?? 0,
                                              l.Problem ?? ""))
            .ToList();
    }

    /// <summary>OfficeSyncSave: the computer that runs the tasks (empty = by hand only) and every how many minutes ("" = saved).</summary>
    public async Task<string> SaveAsync(ActingUser user, string? computer, string? minutesText)
    {
        string text = (minutesText ?? "").Trim();
        if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double minutes))
        {
            return "اكتب عدد الدقائق من 0 إلى 1440.";
        }
        if (minutes < 0 || minutes > 1440 || minutes != Math.Floor(minutes))
        {
            return "اكتب عدد الدقائق من 0 إلى 1440.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.SingleAsync(x => x.SettingID == 1);
        var before = Audit.Snapshot("Settings", s);
        string name = (computer ?? "").Trim();
        s.OfficeSyncComputer = name.Length == 0 ? null : name.Length <= 64 ? name : name[..64];
        s.OfficeSyncMinutes = (short)minutes;
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "OFFICE_SYNC_SETTINGS", "Settings", 1, before, s);
        return "";
    }

    /// <summary>OfficeSyncRunNow: the tasks run once now (MANUAL); the summary, then the problem.</summary>
    public async Task<(OfficeSyncRun Run, ScreenNote Note)> RunNowAsync(ActingUser user)
    {
        if (!await Running.WaitAsync(0))
        {
            return (new OfficeSyncRun(0, 0, 0, 0, 0, 0, "مهام المكتب تعمل الآن.", ""), ScreenNote.Warn("مهام المكتب تعمل الآن."));
        }
        OfficeSyncRun run;
        try
        {
            var einvoices = sender?.Invoke(user) ?? new EInvoiceService(factory, SharedHttp) { User = user };
            run = await new OfficeSyncService(factory, journal, einvoices).RunAsync("MANUAL", WebComputerName(), user);
        }
        finally
        {
            Running.Release();
        }
        return (run, run.Problem.Length > 0 ? ScreenNote.Warn(run.Summary + "\n\n" + run.Problem) : ScreenNote.Info(run.Summary));
    }
}
