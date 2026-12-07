using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Common;
using RetailStore.Domain.EInvoicing;

namespace RetailStore.Data.Services;

/// <summary>A sales document with its e-invoicing status (a line of lstDocs = qryEInvoiceDocs).</summary>
public sealed record EInvoiceDocRow(string DocKind, int DocID, string DocNumber, DateTime DocDate, string DocKindName, string CustomerName,
                                   decimal TotalAmount, string EStatus, string StatusName, int Attempts, string LastError);

/// <summary>A request of a document to the platform and its reply (a line of lstLog = EInvoiceLog).</summary>
public sealed record EInvoiceLogRow(int LogID, DateTime LoggedAt, string Action, string Result, int HttpStatus, string Message);

/// <summary>The head of frmEInvoices: the switch and the environment (Settings), the platform of the country, the documents
/// pending more than 20 hours (EInvoiceOverdueCount) and why the platform cannot send yet (EInvoiceReadyProblem, "" = ready).</summary>
public sealed record EInvoiceScreenState(bool Enabled, string Environment, string Country, string PlatformName, string EnvironmentName,
                                         int Overdue, string ReadyProblem);

/// <summary>The answer of a button of the screen: the message and whether it is a warning (ShowWarning) or an information (ShowInfo).</summary>
public sealed record ScreenNote(string Message, bool Warning)
{
    public static ScreenNote Info(string m) => new(m, false);

    public static ScreenNote Warn(string m) => new(m, true);
}

/// <summary>The e-invoicing screen of Access on the web (plan 8, batch 8J-1, docs/107): frmEInvoices and modEInvoice
/// (EInvoicesLoad / EInvoicesShow / EInvoicesPick, EInvoiceSettingChanged, EInvoicesSendPicked / SendAll, EInvoicesRefresh,
/// EInvoicesCancelPicked) with the same checks, order and messages. The sending itself is EInvoiceService (plan 7A, docs/85),
/// as the user of the screen (EInvoiceLog.EmployeeID).</summary>
public sealed class EInvoiceScreenService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions,
                                          Func<ActingUser, EInvoiceService>? sender = null)
{
    public const string Form = "frmEInvoices";

    private static readonly HttpClient SharedHttp = new(new SocketsHttpHandler { PooledConnectionLifetime = TimeSpan.FromMinutes(10) });

    /// <summary>The choices of cboStatus (forms_einvoice.STATUS_FILTER).</summary>
    public static readonly (string Key, string Name)[] Choices =
    [
        ("ATTENTION", "تحتاج متابعة (بانتظار الإرسال، مرفوضة، تحذير)"), ("SENT", "أُرسلت"), ("NOT_SENT", "قبل التفعيل"), ("ALL", "الكل"),
    ];

    /// <summary>The choices of cboEnvironment (forms_einvoice.ENVIRONMENTS).</summary>
    public static readonly (string Key, string Name)[] Environments =
        [("TEST", "تجريبية"), ("SIMULATION", "محاكاة (السعودية)"), ("PRODUCTION", "فعلية")];

    /// <summary>The names of the statuses (the IIf of qryEInvoiceDocs; any other = «لا يُرسل»).</summary>
    public static readonly IReadOnlyDictionary<string, string> StatusNames = new Dictionary<string, string>
    {
        ["PENDING"] = "بانتظار الإرسال", ["REPORTED"] = "مُبلَّغ", ["CLEARED"] = "معتمد", ["WARNING"] = "مقبول مع تحذير",
        ["REJECTED"] = "مرفوض", ["SUBMITTED"] = "مُرسل", ["VALID"] = "صالح", ["INVALID"] = "غير صالح", ["CANCELLED"] = "ملغى",
    };

    public static string StatusName(string? status) => StatusNames.TryGetValue(status ?? "", out var n) ? n : "لا يُرسل";

    /// <summary>EInvoiceStatusWhere: the statuses of a choice of the screen (null = every document).</summary>
    public static string[]? StatusesOf(string? choice) => choice switch
    {
        "ATTENTION" => ["PENDING", "REJECTED", "INVALID", "WARNING"],
        "SENT" => ["REPORTED", "CLEARED", "SUBMITTED", "VALID"],
        "NOT_SENT" => ["NOT_SENT"],
        _ => null,
    };

    /// <summary>modEInvoice.EnvironmentName.</summary>
    public static string EnvironmentName(string? environment) => environment switch
    {
        "PRODUCTION" => "البيئة الفعلية",
        "SIMULATION" => "بيئة المحاكاة",
        _ => "البيئة التجريبية",
    };

    /// <summary>modEInvoice.EInvoicePlatformName.</summary>
    public static string PlatformName(string country) =>
        country == "EG" ? "منظومة مصلحة الضرائب المصرية" : "منصة فاتورة (هيئة الزكاة والضريبة والجمارك)";

    private EInvoiceService Sender(ActingUser user) => sender?.Invoke(user) ?? new EInvoiceService(factory, SharedHttp) { User = user };

    private static async Task<string> CountryAsync(RetailDbContext db) => CountryRules.Normalize((await SettingsReader.ReadAsync(db)).CountryCode);

    /// <summary>EInvoicesLoad / EInvoicesShow: the head of the screen.</summary>
    public async Task<EInvoiceScreenState> StateAsync(DateTime now)
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        string country = CountryRules.Normalize(s.CountryCode);
        return new EInvoiceScreenState(s.EInvoiceEnabled, string.IsNullOrEmpty(s.EInvoiceEnvironment) ? "TEST" : s.EInvoiceEnvironment, country,
                                       PlatformName(country), EnvironmentName(s.EInvoiceEnvironment), await OverdueCountAsync(db, now),
                                       await Sender(ActingUser.Nobody).ReadyProblemAsync());
    }

    /// <summary>EInvoiceOverdueCount: the documents still PENDING 20 hours after their date.</summary>
    private static async Task<int> OverdueCountAsync(RetailDbContext db, DateTime now)
    {
        DateTime limit = now.AddHours(-20);
        return await db.SalesInvoices.CountAsync(h => h.ZatcaStatus == "PENDING" && h.InvoiceDate < limit) +
               await db.SalesReturns.CountAsync(r => r.ZatcaStatus == "PENDING" && r.ReturnDate < limit);
    }

    /// <summary>EInvoicesShow: the documents of the period and the choice, the latest first.</summary>
    public async Task<List<EInvoiceDocRow>> DocsAsync(DateTime? from, DateTime? to, string? choice, bool english = false)
    {
        await using var db = await factory.CreateDbContextAsync();
        var statuses = StatusesOf(choice);
        var sales = db.SalesInvoices.AsNoTracking().AsQueryable();
        var returns = db.SalesReturns.AsNoTracking().AsQueryable();
        if (statuses is not null)
        {
            sales = sales.Where(h => statuses.Contains(h.ZatcaStatus));
            returns = returns.Where(r => statuses.Contains(r.ZatcaStatus));
        }
        if (from is { } f)
        {
            sales = sales.Where(h => h.InvoiceDate >= f.Date);
            returns = returns.Where(r => r.ReturnDate >= f.Date);
        }
        if (to is { } t)
        {
            DateTime end = t.Date.AddDays(1);
            sales = sales.Where(h => h.InvoiceDate < end);
            returns = returns.Where(r => r.ReturnDate < end);
        }
        var rows = await (from h in sales
                          join c in db.Customers on h.CustomerID equals c.CustomerID
                          select new { Kind = "SALE", Id = h.SalesInvoiceID, Number = h.InvoiceNumber, Date = h.InvoiceDate, c.CustomerName,
                                       c.CustomerNameEn, h.TotalAmount, h.ZatcaStatus, h.EInvoiceAttempts, h.EInvoiceError }).ToListAsync();
        rows.AddRange(await (from r in returns
                             join c in db.Customers on r.CustomerID equals c.CustomerID
                             select new { Kind = "RETURN", Id = r.SalesReturnID, Number = r.ReturnNumber, Date = r.ReturnDate, c.CustomerName,
                                          c.CustomerNameEn, r.TotalAmount, r.ZatcaStatus, r.EInvoiceAttempts, r.EInvoiceError }).ToListAsync());
        return rows.OrderByDescending(r => r.Date).ThenByDescending(r => r.Id)
            .Select(r => new EInvoiceDocRow(r.Kind, r.Id, r.Number, r.Date, r.Kind == "RETURN" ? "مرتجع بيع" : "فاتورة بيع",
                                            english && !string.IsNullOrEmpty(r.CustomerNameEn) ? r.CustomerNameEn : r.CustomerName,
                                            r.TotalAmount, r.ZatcaStatus ?? "", StatusName(r.ZatcaStatus), r.EInvoiceAttempts ?? 0, r.EInvoiceError ?? ""))
            .ToList();
    }

    /// <summary>EInvoicesPick: the requests of a document and the replies of the platform, the latest first.</summary>
    public async Task<List<EInvoiceLogRow>> LogAsync(string docKind, int docId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await db.EInvoiceLog.AsNoTracking().Where(l => l.DocKind == docKind && l.DocID == docId).OrderByDescending(l => l.LogID)
                    .Select(l => new { l.LogID, l.LoggedAt, l.Action, l.Result, l.HttpStatus, l.Message }).ToListAsync())
            .Select(l => new EInvoiceLogRow(l.LogID, l.LoggedAt, l.Action ?? "", l.Result ?? "", l.HttpStatus ?? 0, l.Message ?? "")).ToList();
    }

    private static async Task<bool> ExistsAsync(RetailDbContext db, string docKind, int docId) => docKind switch
    {
        "SALE" => await db.SalesInvoices.AnyAsync(h => h.SalesInvoiceID == docId),
        "RETURN" => await db.SalesReturns.AnyAsync(r => r.SalesReturnID == docId),
        _ => false,
    };

    /// <summary>EInvoiceSettingChanged: the environment and the switch, saved at once ("" = saved). The store settings permission;
    /// sending is enabled only when the platform of the country is set up (EInvoiceReadyProblem).</summary>
    public async Task<string> SaveSettingsAsync(ActingUser user, string environment, bool enabled)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "SETTINGS"))
        {
            return "تغيير إعدادات الفاتورة الإلكترونية يحتاج صلاحية إعدادات المحل.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.SingleAsync(x => x.SettingID == 1);
        if (enabled && !s.EInvoiceEnabled)
        {
            string problem = await Sender(user).ReadyProblemAsync();
            if (problem.Length > 0)
            {
                return "لا يمكن تفعيل الفاتورة الإلكترونية الآن:" + "\n" + problem;
            }
        }
        var before = Audit.Snapshot("Settings", s);
        s.EInvoiceEnvironment = Environments.Any(e => e.Key == environment) ? environment : "TEST";
        s.EInvoiceEnabled = enabled;
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "EDIT", "Settings", 1, before, s);
        return "";
    }

    private async Task<string> EditProblemAsync(ActingUser user) =>
        await permissions.ActionProblemAsync(user.EmployeeID, Form, ScreenAction.Edit);

    /// <summary>EInvoicesSendPicked: sends the chosen document again.</summary>
    public async Task<ScreenNote> SendPickedAsync(ActingUser user, string docKind, int docId)
    {
        string problem = await EditProblemAsync(user);
        if (problem.Length > 0)
        {
            return ScreenNote.Warn(problem);
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            if (!await ExistsAsync(db, docKind, docId))
            {
                return ScreenNote.Warn("اختر مستندًا من القائمة.");
            }
        }
        var r = await Sender(user).SendAsync(docKind, docId);
        return r.Result switch
        {
            "OK" => ScreenNote.Info("تم الإرسال."),
            "WARNING" => ScreenNote.Info("تم الإرسال مع تحذير: " + r.Message),
            _ => ScreenNote.Warn("لم يُقبل المستند: " + r.Message),
        };
    }

    /// <summary>EInvoicesSendAll: every pending document, oldest first.</summary>
    public async Task<ScreenNote> SendAllAsync(ActingUser user)
    {
        string problem = await EditProblemAsync(user);
        if (problem.Length > 0)
        {
            return ScreenNote.Warn(problem);
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            if (!(await SettingsReader.ReadAsync(db)).EInvoiceEnabled)
            {
                return ScreenNote.Warn("الفاتورة الإلكترونية غير مفعّلة في الإعدادات.");
            }
        }
        var (sent, failed, msg) = await Sender(user).SendPendingAsync();
        return failed == 0 ? ScreenNote.Info("أُرسل " + sent + " مستند.")
                           : ScreenNote.Warn("أُرسل " + sent + " ولم يُرسل " + failed + "." + "\n" + msg);
    }

    /// <summary>EInvoicesRefresh: Egypt reads the result of every submitted document.</summary>
    public async Task<ScreenNote> RefreshAsync(ActingUser user)
    {
        string problem = await EditProblemAsync(user);
        if (problem.Length > 0)
        {
            return ScreenNote.Warn(problem);
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            if (await CountryAsync(db) != "EG")
            {
                return ScreenNote.Info("منصة فاتورة ترد عند الإرسال، فلا حاجة لتحديث الحالة.");
            }
        }
        var (done, changed, msg) = await Sender(user).RefreshSubmittedAsync();
        return msg.Length > 0 ? ScreenNote.Warn("تعذّر تحديث الحالة: " + msg)
                              : ScreenNote.Info("رُوجع " + done + " إيصال، وتغيّرت حالة " + changed + ".");
    }

    /// <summary>EInvoicesCancelPicked: Egypt cancels the chosen valid document at ETA (EtaCancelDocument). An empty reason does
    /// nothing (the InputBox cancelled): null.</summary>
    public async Task<ScreenNote?> CancelPickedAsync(ActingUser user, string docKind, int docId, string? reason)
    {
        string problem = await EditProblemAsync(user);
        if (problem.Length > 0)
        {
            return ScreenNote.Warn(problem);
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            if (await CountryAsync(db) != "EG")
            {
                return ScreenNote.Info("في السعودية يُصحَّح المستند بإشعار دائن، ولا يُلغى.");
            }
            if (!await ExistsAsync(db, docKind, docId))
            {
                return ScreenNote.Warn("اختر مستندًا من القائمة.");
            }
        }
        string why = (reason ?? "").Trim();
        if (why.Length == 0)
        {
            return null;
        }
        EInvoiceReply r;
        try
        {
            r = await Sender(user).EtaCancelAsync(docKind, docId, why);
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            r = new("ERROR", "", e.Message);
        }
        return r.Result == "OK" ? ScreenNote.Info("أُلغي المستند لدى المصلحة. سجّل مرتجعًا في البرنامج إن لزم.")
                                : ScreenNote.Warn("لم يُلغَ المستند: " + r.Message);
    }
}
