using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Common;
using RetailStore.Domain.EInvoicing;

namespace RetailStore.Data.Services;

/// <summary>Where the web keeps the device keys of the ZATCA onboarding (App_Data/ZATCA of the site: an upload never touches it).</summary>
public sealed record EInvoiceSetupOptions(string KeyFolder);

/// <summary>frmZatcaSetup as the screen shows it (ZatcaSetupLoad, ZatcaSetupShowCert, ZatcaOnboardShow).</summary>
public sealed record ZatcaSetupState(string Country, string Environment, string EnvironmentName, string OpenSslPath, string KeyFile,
                                     bool KeyFileHere, string Certificate, string CertProblem, string CertIssuer, string CertSerial,
                                     string Stage, string StageText, string Branch, string Industry, string DeviceSerial);

/// <summary>A field of frmEtaSetup: its Settings field, its caption and whether it is a secret (a password box in Access).</summary>
public sealed record EtaSetupField(string Field, string Caption, bool Secret);

/// <summary>frmEtaSetup as the screen shows it: the values (a secret is never sent: only whether it is set) and EtaSetupShow.</summary>
public sealed record EtaSetupState(string Country, string EnvironmentName, IReadOnlyDictionary<string, string> Values,
                                   IReadOnlyDictionary<string, bool> SecretsSet, string ReadyProblem);

/// <summary>The answer of a button that may ask first (AskYesNo): the question to confirm, or the note of the screen.</summary>
public sealed record SetupAnswer(ScreenNote? Note, string? Question = null)
{
    public static SetupAnswer Ask(string question) => new(null, question);
}

/// <summary>The two setup screens of e-invoicing on the web (plan 8, batch 8J-2, docs/108): frmZatcaSetup (modZatcaXml
/// ZatcaSetupLoad / ZatcaSetupSave / ZatcaSetupTestCertificate / ZatcaSetupExportXml and modZatcaApi ZatcaOnboardShow /
/// ZatcaOnboardStep, the three steps in C# by EInvoiceService) and frmEtaSetup (modEtaReceipt EtaSetupLoad / EtaSetupShow /
/// EtaSetupSave / EtaSetupTestLogin), with the same checks, order and messages.</summary>
public sealed class EInvoiceSetupService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions,
                                         EInvoiceSetupOptions? options = null, Func<ActingUser, EInvoiceService>? sender = null)
{
    public const string ZatcaForm = "frmZatcaSetup";
    public const string EtaForm = "frmEtaSetup";
    public const string SavedMessage = "تم حفظ إعداد الربط.";
    private const string NoPermission = "إعداد الربط يحتاج صلاحية إعدادات المحل.";

    private static readonly HttpClient SharedHttp = new(new SocketsHttpHandler { PooledConnectionLifetime = TimeSpan.FromMinutes(10) });

    /// <summary>The controls of frmEtaSetup in their order (modEtaReceipt.SetupFields and forms_einvoice.layout_eta_setup).</summary>
    public static readonly EtaSetupField[] EtaFields =
    [
        new("EtaClientId", "Client ID لجهاز نقطة البيع", false), new("EtaClientSecret", "Client Secret", true),
        new("EtaPosSerial", "الرقم التسلسلي للجهاز (POS Serial)", false), new("EtaPosOsVersion", "نظام تشغيل الجهاز (فارغ = Windows)", false),
        new("EtaPreSharedKey", "المفتاح المشترك (إن أعطته المصلحة)", true), new("EtaBranchCode", "كود الفرع (فارغ = 0)", false),
        new("EtaActivityCode", "كود النشاط (4 أرقام)", false), new("EtaGovernate", "المحافظة", false),
        new("EtaErpClientId", "الفاتورة الإلكترونية: Client ID للبرنامج", false),
        new("EtaErpClientSecret", "الفاتورة الإلكترونية: Client Secret", true),
        new("EtaSignerPath", "برنامج التوقيع (فارغ = بلا توقيع، للتجربة فقط)", false),
        new("EtaTokenPin", "الرقم السري لفلاشة التوقيع", true),
        new("EtaSignerArgs", "معاملات برنامج التوقيع: {IN} ملف المستند، {OUT} ملف التوقيع، {PIN} الرقم السري (فارغ = \"{IN}\" \"{OUT}\" \"{PIN}\")", false),
    ];

    public string KeyFolder => options?.KeyFolder ?? Path.Combine(AppContext.BaseDirectory, "App_Data", "ZATCA");

    private EInvoiceService Sender(ActingUser user) =>
        sender?.Invoke(user) ?? new EInvoiceService(factory, SharedHttp) { User = user, KeyFolder = KeyFolder };

    private static string Txt(string? v) => (v ?? "").Trim();

    private async Task<bool> CanAsync(ActingUser user) => await permissions.HasPermissionAsync(user.EmployeeID, "SETTINGS");

    // ================================================================== frmZatcaSetup
    /// <summary>The three steps of frmZatcaSetup (btnStep1..3): number, caption and what the step does.</summary>
    public static readonly (int No, string Title, string Text)[] ZatcaSteps =
    [
        (1, "1. شهادة الامتثال", "مفتاح جديد وطلب شهادة يُرسل مع رمز التحقق، فتصدر الهيئة شهادة الامتثال."),
        (2, "2. فحوص الامتثال", "ست عينات موقّعة: فاتورة وإشعار دائن وإشعار مدين، ضريبية ومبسطة."),
        (3, "3. الشهادة الفعلية", "الشهادة التي توقّع بها الفواتير الحقيقية."),
    ];

    /// <summary>The stage of the onboarding in a word (Settings.ZatcaOnboardStage).</summary>
    public static string StageName(string? stage) => stage switch
    {
        "COMPLIANCE" => "الخطوة 1 تمت",
        "CHECKED" => "الخطوة 2 تمت",
        "PRODUCTION" => "مسجّل لدى الهيئة",
        _ => "غير مسجّل",
    };

    /// <summary>modZatcaApi.ZatcaOnboardShow: the line of the stage of the onboarding.</summary>
    public static string StageText(string? stage, string environmentName) => stage switch
    {
        "COMPLIANCE" => "الخطوة 1 تمت: شهادة الامتثال. التالي: فحوص الامتثال.",
        "CHECKED" => "الخطوة 2 تمت: اجتازت العينات الفحص. التالي: الشهادة الفعلية.",
        "PRODUCTION" => "الجهاز مسجّل لدى الهيئة (" + environmentName + "). فعّل الإرسال من شاشة الفاتورة الإلكترونية.",
        _ => "الجهاز غير مسجّل. اكتب رمز التحقق (OTP) من بوابة فاتورة ثم الخطوة 1.",
    };

    /// <summary>modZatcaXml.ZatcaSetupShowCert: (problem, issuer, serial) of a certificate; «لا توجد شهادة بعد.» when there is none.</summary>
    public static (string Problem, string Issuer, string Serial) CertInfo(string? certificate)
    {
        string body = ZatcaDocument.CertificateBody(certificate);
        if (body.Length == 0)
        {
            return ("لا توجد شهادة بعد.", "", "");
        }
        try
        {
            var info = ZatcaDocument.CertificateInfo(body);
            return ("", info.Issuer, info.Serial);
        }
        catch (Exception e) when (e is FormatException or ArgumentException or IndexOutOfRangeException or InvalidOperationException)
        {
            return ("تعذّرت قراءة الشهادة: " + e.Message, "", "");
        }
    }

    /// <summary>ZatcaSetupLoad + ZatcaOnboardShow.</summary>
    public async Task<ZatcaSetupState> ZatcaStateAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        string env = Txt(s.EInvoiceEnvironment).Length > 0 ? Txt(s.EInvoiceEnvironment) : "TEST";
        string envName = EInvoiceScreenService.EnvironmentName(env);
        var (problem, issuer, serial) = CertInfo(s.ZatcaCertificate);
        string branch = Txt(s.ZatcaBranchName).Length > 0 ? Txt(s.ZatcaBranchName) : "الفرع الرئيسي";
        string industry = Txt(s.ZatcaIndustry).Length > 0 ? Txt(s.ZatcaIndustry) : "Retail";
        return new ZatcaSetupState(CountryRules.Normalize(s.CountryCode), env, envName, Txt(s.OpenSslPath), Txt(s.ZatcaKeyFile),
                                   Txt(s.ZatcaKeyFile).Length > 0 && File.Exists(Txt(s.ZatcaKeyFile)), ZatcaDocument.CertificateBody(s.ZatcaCertificate),
                                   problem, issuer, serial, Txt(s.ZatcaOnboardStage), StageText(Txt(s.ZatcaOnboardStage), envName), branch,
                                   industry, Txt(s.ZatcaDeviceSerial));
    }

    /// <summary>ZatcaSetupSave: OpenSSL, the key file and the certificate of the device. "" = saved (SavedMessage).</summary>
    public async Task<string> ZatcaSaveAsync(ActingUser user, string? openSsl, string? keyFile, string? certificate)
    {
        if (!await CanAsync(user))
        {
            return NoPermission;
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.SingleAsync(x => x.SettingID == 1);
        var before = Audit.Snapshot("Settings", s);
        s.OpenSslPath = Txt(openSsl).Length == 0 ? null : Txt(openSsl);
        s.ZatcaKeyFile = Txt(keyFile).Length == 0 ? null : Txt(keyFile);
        string body = ZatcaDocument.CertificateBody(certificate);
        s.ZatcaCertificate = body.Length == 0 ? null : body;
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "EDIT", "Settings", 1, before, s);
        return "";
    }

    /// <summary>ZatcaSetupTestCertificate: a key and a self-signed certificate in the test environment (ZatcaMakeTestCertificate,
    /// by .NET); a saved certificate is replaced only once confirmed.</summary>
    public async Task<SetupAnswer> ZatcaTestCertificateAsync(ActingUser user, bool confirmed)
    {
        if (!await CanAsync(user))
        {
            return new(ScreenNote.Warn(NoPermission));
        }
        string folder = KeyFolder;
        await using (var db = await factory.CreateDbContextAsync())
        {
            var s = await SettingsReader.ReadAsync(db);
            if ((Txt(s.EInvoiceEnvironment).Length > 0 ? Txt(s.EInvoiceEnvironment) : "TEST") != "TEST")
            {
                return new(ScreenNote.Warn("الشهادة التجريبية للبيئة التجريبية فقط."));
            }
            if (Txt(s.ZatcaCertificate).Length > 0 && !confirmed)
            {
                return SetupAnswer.Ask("توجد شهادة محفوظة. هل تريد استبدالها بشهادة تجريبية؟");
            }
        }
        string keyFile = Path.Combine(folder, "zatca-test-key.pem");
        string cert;
        try
        {
            Directory.CreateDirectory(folder);
            string key;
            (key, cert) = ZatcaOnboarding.TestCertificate(DateTime.Now);
            await File.WriteAllTextAsync(keyFile, key, new System.Text.UTF8Encoding(false));
        }
        catch (Exception e) when (e is System.Security.Cryptography.CryptographicException or IOException or UnauthorizedAccessException
                                      or PlatformNotSupportedException)
        {
            return new(ScreenNote.Warn("تعذّر تشغيل OpenSSL: " + e.Message));
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            await db.Settings.Where(x => x.SettingID == 1)
                .ExecuteUpdateAsync(u => u.SetProperty(x => x.ZatcaKeyFile, keyFile).SetProperty(x => x.ZatcaCertificate, cert));
        }
        return new(ScreenNote.Info("أُنشئ مفتاح وشهادة تجريبية في المجلد:" + "\n" + folder));
    }

    /// <summary>ZatcaOnboardStep: step 1 (compliance CSID), 2 (the six samples) or 3 (production CSID). Step 1 over an earlier
    /// onboarding asks first.</summary>
    public async Task<SetupAnswer> ZatcaStepAsync(ActingUser user, int stepNo, string? otp, string? branch, string? industry, bool confirmed)
    {
        if (!await CanAsync(user))
        {
            return new(ScreenNote.Warn(NoPermission));
        }
        if (stepNo == 1 && !confirmed)
        {
            await using var db = await factory.CreateDbContextAsync();
            if (Txt((await SettingsReader.ReadAsync(db)).ZatcaOnboardStage).Length > 0)
            {
                return SetupAnswer.Ask("سيُنشأ مفتاح جديد ويُعاد تسجيل الجهاز من البداية. هل تريد المتابعة؟");
            }
        }
        string msg = "", report = "";
        var platform = Sender(user);
        switch (stepNo)
        {
            case 1:
                msg = await platform.ZatcaRequestComplianceAsync(otp, branch, industry);
                break;
            case 2:
                (msg, report) = await platform.ZatcaComplianceChecksAsync();
                break;
            case 3:
                msg = await platform.ZatcaRequestProductionAsync();
                break;
        }
        if (msg.Length > 0)
        {
            return new(ScreenNote.Warn(msg + (report.Length > 0 ? "\n\n" + report : "")));
        }
        if (report.Length > 0)
        {
            return new(ScreenNote.Info("اجتازت العينات فحص الامتثال:" + "\n\n" + report));
        }
        return new(ScreenNote.Info("تمت الخطوة " + stepNo + "."));
    }

    /// <summary>ZatcaSetupExportXml: the signed file of a sales invoice by its number (null = no number typed), to check it with
    /// ZATCA's SDK. The chain of hashes and the invoice are not changed.</summary>
    public async Task<(ScreenNote Note, string FileName, string Xml)?> ZatcaExportXmlAsync(string? number)
    {
        string n = Txt(number);
        if (n.Length == 0)
        {
            return null;
        }
        int? id;
        await using (var db = await factory.CreateDbContextAsync())
        {
            id = await db.SalesInvoices.Where(h => h.InvoiceNumber == n).Select(h => (int?)h.SalesInvoiceID).FirstOrDefaultAsync();
        }
        if (id is null)
        {
            return (ScreenNote.Warn("الفاتورة غير موجودة: " + n), "", "");
        }
        var (problem, xml, hash) = await Sender(ActingUser.Nobody).ZatcaSignedCopyAsync(id.Value);
        if (problem.Length > 0)
        {
            return (ScreenNote.Warn(problem), "", "");
        }
        string file = "ZATCA-" + n + ".xml";
        return (ScreenNote.Info("تم إنشاء الملف الموقّع:" + "\n" + file + "\n" + "بصمة الفاتورة: " + hash), file, xml);
    }

    // ================================================================== frmEtaSetup
    private static string? ValueOf(Settings s, string field) =>
        typeof(Settings).GetProperty(field)?.GetValue(s) as string;

    /// <summary>EtaSetupLoad + EtaSetupShow: the values of the screen (never a secret) and the line of the readiness
    /// («الإعداد مكتمل...» when ReadyProblem is "").</summary>
    public async Task<EtaSetupState> EtaStateAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        var values = EtaFields.Where(f => !f.Secret).ToDictionary(f => f.Field, f => ValueOf(s, f.Field) ?? "");
        var secrets = EtaFields.Where(f => f.Secret).ToDictionary(f => f.Field, f => Txt(ValueOf(s, f.Field)).Length > 0);
        return new EtaSetupState(CountryRules.Normalize(s.CountryCode), EInvoiceScreenService.EnvironmentName(s.EInvoiceEnvironment), values,
                                 secrets, EInvoiceService.EtaReadyProblem(s));
    }

    /// <summary>EtaSetupShow when the setup is complete.</summary>
    public const string EtaReadyText = "الإعداد مكتمل. فعّل الإرسال من شاشة الفاتورة الإلكترونية.";

    /// <summary>EtaSetupSave: every field of the screen, trimmed, empty = Null, with the audit trail. A secret that is not sent
    /// (null) keeps its saved value: the web never shows one. "" = saved (SavedMessage).</summary>
    public async Task<string> EtaSaveAsync(ActingUser user, IReadOnlyDictionary<string, string?> values)
    {
        if (!await CanAsync(user))
        {
            return NoPermission;
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.SingleAsync(x => x.SettingID == 1);
        var before = Audit.Snapshot("Settings", s);
        var entry = db.Entry(s);
        foreach (var f in EtaFields)
        {
            values.TryGetValue(f.Field, out var v);
            if (f.Secret && v is null)
            {
                continue;
            }
            entry.Property(f.Field).CurrentValue = Txt(v).Length == 0 ? null : Txt(v);
        }
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "EDIT", "Settings", 1, before, s);
        return "";
    }

    /// <summary>EtaSetupTestLogin: logs in with the saved credentials of the POS and of the program (those that are set); nothing is sent.</summary>
    public async Task<ScreenNote> EtaTestLoginAsync(ActingUser user)
    {
        Settings s;
        await using (var db = await factory.CreateDbContextAsync())
        {
            s = await SettingsReader.ReadAsync(db);
        }
        var platform = Sender(user);
        bool tried = false;
        var report = new System.Text.StringBuilder();
        if (Txt(s.EtaClientId).Length > 0)
        {
            tried = true;
            string reason = await platform.EtaTestLoginAsync(false);
            report.Append(reason.Length == 0 ? "جهاز نقطة البيع (الإيصال): تم الدخول." : "جهاز نقطة البيع (الإيصال): " + reason).Append('\n');
        }
        if (Txt(s.EtaErpClientId).Length > 0)
        {
            tried = true;
            string reason = await platform.EtaTestLoginAsync(true);
            report.Append(reason.Length == 0 ? "البرنامج (الفاتورة الإلكترونية): تم الدخول." : "البرنامج (الفاتورة الإلكترونية): " + reason).Append('\n');
        }
        if (!tried)
        {
            return ScreenNote.Warn("اكتب بيانات الدخول واحفظها أولًا.");
        }
        return ScreenNote.Info(EInvoiceScreenService.EnvironmentName(s.EInvoiceEnvironment) + "\n" + report);
    }
}
