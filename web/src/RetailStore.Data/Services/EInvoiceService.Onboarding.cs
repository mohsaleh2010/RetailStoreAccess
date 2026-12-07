using System.Text;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Common;
using RetailStore.Domain.EInvoicing;

namespace RetailStore.Data.Services;

/// <summary>The onboarding of the device at ZATCA in C# (plan 8, batch 8J-2, docs/108): modZatcaApi.ZatcaRequestCompliance,
/// ZatcaComplianceChecks and ZatcaRequestProduction with the same checks, order, messages, log lines and settings. The key and
/// the certificate request are made by .NET (ZatcaOnboarding) instead of OpenSSL; the key file is written in KeyFolder.</summary>
public sealed partial class EInvoiceService
{
    /// <summary>The folder of the device keys made by the onboarding (Access: the ZATCA folder beside the program).</summary>
    public string KeyFolder { get; init; } = Path.Combine(AppContext.BaseDirectory, "App_Data", "ZATCA");

    private static string EnvOf(Settings s) => Txt(s.EInvoiceEnvironment).Length > 0 ? Txt(s.EInvoiceEnvironment) : "TEST";

    /// <summary>modZatcaApi.ZatcaPost: POST to the API of the current environment.</summary>
    private async Task<(int Status, string Body, long Ms, string Problem)> ZatcaPostAsync(Settings s, string path, string body, string token,
                                                                                         string secret, (string, string)? extra)
    {
        var headers = new List<(string, string)> { ("Accept-Version", "V2"), ("Accept-Language", "ar"), ("Accept", "application/json") };
        if (token.Length > 0)
        {
            headers.Add(("Authorization", "Basic " + Convert.ToBase64String(Encoding.UTF8.GetBytes(token + ":" + secret))));
        }
        if (extra is { } h)
        {
            headers.Add(h);
        }
        return await HttpAsync(HttpMethod.Post, ZatcaReplies.BaseUrl(EnvOf(s)) + path, headers, Json(body), 30);
    }

    /// <summary>modZatcaApi.SaveSettings: (field, value) pairs of the settings, an empty value = Null, with the audit trail.</summary>
    private async Task SaveZatcaSettingsAsync(params (string Field, string? Value)[] pairs)
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.SingleAsync(x => x.SettingID == 1);
        var before = Audit.Snapshot("Settings", s);
        var entry = db.Entry(s);
        foreach (var (field, value) in pairs)
        {
            entry.Property(field).CurrentValue = string.IsNullOrEmpty(value) ? null : value;
        }
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, User, "EDIT", "Settings", 1, before, s);
    }

    /// <summary>Step 1, modZatcaApi.ZatcaRequestCompliance: a new key and certificate request, sent with the OTP of the Fatoora
    /// portal (any value in the test environment); ZATCA answers with the compliance CSID. "" or the problem.</summary>
    public async Task<string> ZatcaRequestComplianceAsync(string? otp, string? branch, string? industry)
    {
        Settings s;
        await using (var db = await factory.CreateDbContextAsync())
        {
            s = await SettingsReader.ReadAsync(db);
        }
        if (CountryRules.Normalize(s.CountryCode) != "SA")
        {
            return "منصة فاتورة للمنشآت في السعودية فقط (دولة التشغيل في الإعدادات).";
        }
        string msg = ZatcaSellerProblem(s);
        if (msg.Length > 0)
        {
            return "بيانات المحل ناقصة:" + "\n" + msg;
        }
        if ((otp ?? "").Trim().Length == 0)
        {
            return "اكتب رمز التحقق (OTP) من بوابة فاتورة.";
        }
        string env = EnvOf(s);
        string serial = Txt(s.ZatcaDeviceSerial);
        if (serial.Length == 0)
        {
            serial = Guid.NewGuid().ToString("D");
        }
        string location = Txt(s.BuildingNo) + " " + Txt(s.StreetName) + ", " + Txt(s.District) + ", " + Txt(s.City);
        // a new file each time: the key of the registered device stays until ZATCA accepts the new request
        string keyFile = Path.Combine(KeyFolder, "zatca-key-" + env.ToLowerInvariant() + "-" +
                                                 _now().ToString("yyyyMMddHHmmss", System.Globalization.CultureInfo.InvariantCulture) + ".pem");
        System.Security.Cryptography.ECDsa key;
        try
        {
            Directory.CreateDirectory(KeyFolder);
            key = ZatcaOnboarding.NewKey();
            await File.WriteAllTextAsync(keyFile, ZatcaOnboarding.KeyPem(key), new UTF8Encoding(false));
        }
        catch (Exception e) when (e is System.Security.Cryptography.CryptographicException or IOException or UnauthorizedAccessException
                                      or PlatformNotSupportedException)
        {
            return "تعذّر إنشاء المفتاح ببرنامج OpenSSL: " + e.Message;
        }
        string csrPem;
        using (key)
        {
            try
            {
                csrPem = ZatcaOnboarding.CsrPem(env, serial, Txt(s.VATNumber), location, industry ?? "", "EGS-" + serial[..Math.Min(8, serial.Length)],
                                                branch ?? "", Txt(s.StoreName), key);
            }
            catch (Exception e) when (e is System.Security.Cryptography.CryptographicException or ArgumentException)
            {
                return "تعذّر إنشاء طلب الشهادة: " + e.Message;
            }
        }
        var (status, reply, ms, problem) = await ZatcaPostAsync(s, "/compliance",
            "{\"csr\": \"" + Convert.ToBase64String(Encoding.UTF8.GetBytes(csrPem)) + "\"}", "", "", ("OTP", (otp ?? "").Trim()));
        string masked = ZatcaOnboarding.MaskSecret(reply);
        await LogAsync("", 0, "COMPLIANCE_CSID", "/compliance", status, status == 200 ? "OK" : "ERROR", Left(problem + masked, 255), "",
                       masked, ms);
        var root = JsonPath.Parse(reply);
        string? token = JsonPath.Text(root, "binarySecurityToken");
        if (status != 200 || token is null)
        {
            return "لم تُصدر الهيئة شهادة الامتثال: " + problem + " " + Left(reply, 300);
        }
        await SaveZatcaSettingsAsync(("ZatcaDeviceSerial", serial), ("ZatcaBranchName", branch), ("ZatcaIndustry", industry),
                                     ("ZatcaKeyFile", keyFile), ("ZatcaCsr", csrPem), ("ZatcaComplianceToken", token),
                                     ("ZatcaComplianceSecret", JsonPath.Text(root, "secret")),
                                     ("ZatcaRequestId", JsonPath.Text(root, "requestID") ?? ""), ("ZatcaProductionToken", null),
                                     ("ZatcaProductionSecret", null), ("ZatcaOnboardEnv", env), ("ZatcaOnboardStage", "COMPLIANCE"));
        return "";
    }

    /// <summary>Step 2, modZatcaApi.ZatcaComplianceChecks: the six document types of "1100" signed with the compliance certificate
    /// and checked by ZATCA. Problem "" when none is rejected; Report has one line per sample.</summary>
    public async Task<(string Problem, string Report)> ZatcaComplianceChecksAsync()
    {
        Settings s;
        await using (var db = await factory.CreateDbContextAsync())
        {
            s = await SettingsReader.ReadAsync(db);
        }
        string token = Txt(s.ZatcaComplianceToken);
        string secret = Txt(s.ZatcaComplianceSecret);
        if (token.Length == 0)
        {
            return ("اطلب شهادة الامتثال أولًا (الخطوة 1).", "");
        }
        string cert = ZatcaOnboarding.TokenCertificate(token);
        var report = new StringBuilder();
        string pih = ZatcaDocument.InitialPih;
        int failed = 0;
        var seller = new ZatcaParty(Txt(s.StoreName), Txt(s.VATNumber), Txt(s.CRNumber), Txt(s.StreetName), Txt(s.BuildingNo),
                                    Txt(s.AdditionalNo), Txt(s.District), Txt(s.City), Txt(s.PostalCode), "SA");
        for (int i = 0; i < ZatcaOnboarding.Samples.Length; i++)
        {
            var (typeCode, subType, caption) = ZatcaOnboarding.Samples[i];
            string uuid = Guid.NewGuid().ToString("D");
            var (xml, totals) = ZatcaOnboarding.SampleInvoice(typeCode, subType, i + 1, pih, uuid, seller, _now());
            var (signProblem, signed, hash) = await SignWithKeyFileAsync(s, xml, cert, totals, _now());
            if (signProblem.Length > 0)
            {
                return (signProblem, report.ToString());
            }
            string body = "{\"invoiceHash\": \"" + hash + "\", \"uuid\": \"" + uuid + "\", \"invoice\": \"" +
                          Convert.ToBase64String(Encoding.UTF8.GetBytes(signed)) + "\"}";
            var (status, reply, ms, msg) = await ZatcaPostAsync(s, "/compliance/invoices", body, token, secret, null);
            string verdict = JsonPath.Text(JsonPath.Parse(reply), "validationResults.status") ?? "";
            if (status == 0 || verdict.Length == 0)
            {
                verdict = "ERROR";
            }
            await LogAsync("", 0, "COMPLIANCE_CHECK", "/compliance/invoices", status, verdict == "ERROR" ? "REJECTED" : "OK",
                           Left(caption + ": " + verdict + " " + msg, 255), "", reply, ms);
            report.Append(caption).Append(": ").Append(verdict);
            if (verdict == "ERROR")
            {
                failed++;
                report.Append(" - ").Append(Left(ZatcaReplies.Messages(reply, "errorMessages") + msg, 200));
            }
            report.Append(NL);
            pih = hash;
        }
        if (failed > 0)
        {
            return ("لم تجتز " + failed + " من العينات فحص الامتثال.", report.ToString());
        }
        await SaveZatcaSettingsAsync(("ZatcaOnboardStage", "CHECKED"));
        return ("", report.ToString());
    }

    /// <summary>modZatcaXml.ZatcaSignXml with the key file of the settings: the problem, or the signed file and its hash.</summary>
    private static async Task<(string Problem, string Signed, string Hash)> SignWithKeyFileAsync(Settings s, string xml, string cert,
        (string Timestamp, decimal Total, decimal Vat, string Seller, string SellerVat) totals, DateTime? at = null)
    {
        try
        {
            ZatcaDocument.CertificateInfo(ZatcaDocument.CertificateBody(cert));
        }
        catch (Exception e) when (e is FormatException or ArgumentException or IndexOutOfRangeException or InvalidOperationException)
        {
            return ("تعذّرت قراءة الشهادة: " + e.Message, "", "");
        }
        string keyFile = Txt(s.ZatcaKeyFile);
        if (keyFile.Length == 0 || !File.Exists(keyFile))
        {
            return ("ملف المفتاح الخاص غير موجود: " + keyFile, "", "");
        }
        try
        {
            var (signed, hash, _) = ZatcaDocument.Sign(xml, cert, await File.ReadAllTextAsync(keyFile),
                                                       ZatcaDocument.SigningTime(at ?? DateTime.Now), totals);
            return ("", signed, hash);
        }
        catch (Exception e) when (e is System.Security.Cryptography.CryptographicException or ArgumentException)
        {
            return ("تعذّر التوقيع ببرنامج OpenSSL: " + e.Message, "", "");
        }
    }

    /// <summary>Step 3, modZatcaApi.ZatcaRequestProduction: the production CSID that signs the real documents. "" or the problem.</summary>
    public async Task<string> ZatcaRequestProductionAsync()
    {
        Settings s;
        await using (var db = await factory.CreateDbContextAsync())
        {
            s = await SettingsReader.ReadAsync(db);
        }
        string token = Txt(s.ZatcaComplianceToken);
        string secret = Txt(s.ZatcaComplianceSecret);
        if (Txt(s.ZatcaOnboardStage) != "CHECKED")
        {
            return "أكمل فحوص الامتثال أولًا (الخطوة 2).";
        }
        var (status, reply, ms, msg) = await ZatcaPostAsync(s, "/production/csids",
            "{\"compliance_request_id\": \"" + Txt(s.ZatcaRequestId) + "\"}", token, secret, null);
        string masked = ZatcaOnboarding.MaskSecret(reply);
        await LogAsync("", 0, "PRODUCTION_CSID", "/production/csids", status, status == 200 ? "OK" : "ERROR", Left(msg + masked, 255), "",
                       masked, ms);
        var root = JsonPath.Parse(reply);
        string? production = JsonPath.Text(root, "binarySecurityToken");
        if (status != 200 || production is null)
        {
            return "لم تُصدر الهيئة الشهادة الفعلية: " + msg + " " + Left(reply, 300);
        }
        await SaveZatcaSettingsAsync(("ZatcaProductionToken", production), ("ZatcaProductionSecret", JsonPath.Text(root, "secret")),
                                     ("ZatcaCertificate", ZatcaOnboarding.TokenCertificate(production)), ("ZatcaOnboardStage", "PRODUCTION"));
        return "";
    }

    /// <summary>modZatcaXml.ZatcaBuildSigned for ZatcaSetupExportXml: the signed file of one sales invoice with the last hash of the
    /// chain, to check it with ZATCA's SDK; the chain and the invoice are not changed. The problem, or the file and its hash.</summary>
    public async Task<(string Problem, string Xml, string Hash)> ZatcaSignedCopyAsync(int salesInvoiceId)
    {
        string problem = await ZatcaDataProblemAsync("SALE", salesInvoiceId);
        if (problem.Length > 0)
        {
            return (problem, "", "");
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await SettingsReader.ReadAsync(db);
        string cert = ZatcaDocument.CertificateBody(s.ZatcaCertificate);
        if (cert.Length == 0)
        {
            return ("لا توجد شهادة الجهاز (CSID) في إعداد الربط.", "", "");
        }
        string pih = string.IsNullOrEmpty(s.LastInvoiceHash) ? ZatcaDocument.InitialPih : s.LastInvoiceHash;
        var (xml, totals) = await ZatcaDocumentXmlAsync(db, "SALE", salesInvoiceId, pih);
        var (signProblem, signed, hash) = await SignWithKeyFileAsync(s, xml, cert, totals, _now());
        return (signProblem, signed, hash);
    }

    /// <summary>EtaSetupTestLogin: logs in afresh with the saved credentials of the POS (erp false) or of the program (erp true);
    /// "" = logged in, else the reason. Nothing is sent.</summary>
    public async Task<string> EtaTestLoginAsync(bool erp)
    {
        Settings s;
        await using (var db = await factory.CreateDbContextAsync())
        {
            s = await SettingsReader.ReadAsync(db);
        }
        ForgetToken(erp);
        var (_, problem) = await TokenAsync(s, erp);
        return problem?.Message ?? "";
    }
}
