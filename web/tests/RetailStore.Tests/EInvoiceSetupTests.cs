using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.Json.Nodes;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Services;
using RetailStore.Domain.EInvoicing;

namespace RetailStore.Tests;

/// <summary>The setup of the e-invoicing platforms on the web (plan 8, batch 8J-2, docs/108): the onboarding of the device at ZATCA
/// in C# (modZatcaApi, the key and the certificate request by .NET instead of OpenSSL) and frmEtaSetup (modEtaReceipt).</summary>
public class EInvoiceSetupTests
{
    private static readonly DateTime T0 = new(2026, 12, 7, 9, 30, 0);

    private static string Token(string cert) => Convert.ToBase64String(Encoding.UTF8.GetBytes(cert));

    [Fact]
    public void The_csr_configuration_and_the_samples_are_those_of_the_python_mirror()
    {
        Assert.Equal(EInvoiceVectors.ZatcaCsrConfig,
                     ZatcaOnboarding.CsrConfig("SIMULATION", "a1b2#c3$d4", "399999999900003", "1234 الملك فهد, العليا, الرياض", "Retail",
                                               "EGS-a1b2c3d4", "الفرع  الرئيسي", "مؤسسة النور & أولاده"));
        var seller = EInvoiceVectors.ZatcaDocs[0].Doc.Seller;
        Assert.Equal(6, ZatcaOnboarding.Samples.Length);
        for (int i = 0; i < 6; i++)
        {
            var (type, sub, caption, hash) = EInvoiceVectors.ZatcaSamples[i];
            Assert.Equal((type, sub, caption), ZatcaOnboarding.Samples[i]);
            var (xml, totals) = ZatcaOnboarding.SampleInvoice(type, sub, i + 1, ZatcaDocument.InitialPih, "00000000-0000-0000-0000-00000000000" + (i + 1),
                                                              seller, T0);
            Assert.Equal(hash, ZatcaDocument.InvoiceHash(xml));
            Assert.Equal(("2026-12-07T09:30:00", 115m, 15m), (totals.Timestamp, totals.Total, totals.Vat));
        }
        Assert.Equal("a b", ZatcaOnboarding.ConfigValue(" a#\t$ b\r\n"));
    }

    [Fact]
    public void The_certificate_request_is_made_by_dotnet_as_openssl_makes_it()
    {
        using var key = ZatcaOnboarding.NewKey();
        Assert.Equal("1.3.132.0.10", key.ExportParameters(false).Curve.Oid.Value);   // secp256k1
        string pem = ZatcaOnboarding.KeyPem(key);
        Assert.StartsWith("-----BEGIN EC PRIVATE KEY-----\n", pem);
        Assert.EndsWith("-----END EC PRIVATE KEY-----\n", pem);
        string hash = Convert.ToBase64String(SHA256.HashData([1, 2, 3]));
        Assert.True(key.VerifyData(Convert.FromBase64String(hash), Convert.FromBase64String(ZatcaDocument.SignHash(hash, pem)),
                                   HashAlgorithmName.SHA256, DSASignatureFormat.Rfc3279DerSequence));

        string csr = ZatcaOnboarding.CsrPem("TEST", "0f8fad5b-d9cb-469f-a165-70867728950e", "399999999900003", "1234 الملك فهد, العليا, الرياض",
                                            "Retail", "EGS-0f8fad5b", "الفرع الرئيسي", "مؤسسة النور", key);
        Assert.StartsWith("-----BEGIN CERTIFICATE REQUEST-----\n", csr);
        Assert.EndsWith("-----END CERTIFICATE REQUEST-----\n", csr);
        Assert.DoesNotContain("\r", csr);
        var req = CertificateRequest.LoadSigningRequestPem(csr, HashAlgorithmName.SHA256, CertificateRequestLoadOptions.UnsafeLoadCertificateExtensions);
        // the subject in the order of the [dn] section: C, OU, O, CN (the string is written the other way round)
        Assert.Equal("CN=EGS-0f8fad5b, O=مؤسسة النور, OU=الفرع الرئيسي, C=SA", req.SubjectName.Name);
        var template = req.CertificateExtensions.Single(e => e.Oid!.Value == "1.3.6.1.4.1.311.20.2");
        Assert.Equal("TSTZATCA-Code-Signing", AsnDecoder.ReadCharacterString(template.RawData, AsnEncodingRules.DER, UniversalTagNumber.UTF8String, out _));
        var san = req.CertificateExtensions.Single(e => e.Oid!.Value == "2.5.29.17");
        var reader = new AsnReader(san.RawData, AsnEncodingRules.DER).ReadSequence();
        var dir = reader.ReadSequence(new Asn1Tag(TagClass.ContextSpecific, 4, true));
        var name = new X500DistinguishedName(dir.ReadEncodedValue().ToArray());
        // the device data in the order of [dir_sect] (EnumerateRelativeDistinguishedNames reads the encoded order backwards)
        Assert.Equal(new[]
        {
            ("2.5.4.4", "1-RetailStoreAccess|2-1.0|3-0f8fad5b-d9cb-469f-a165-70867728950e"), ("0.9.2342.19200300.100.1.1", "399999999900003"),
            ("2.5.4.12", "1100"), ("2.5.4.26", "1234 الملك فهد, العليا, الرياض"), ("2.5.4.15", "Retail"),
        }, name.EnumerateRelativeDistinguishedNames(false).Select(r => (r.GetSingleElementType().Value!, r.GetSingleElementValue()!)).ToArray());
        Assert.Equal(new[] { "2.5.4.6", "2.5.4.11", "2.5.4.10", "2.5.4.3" },
                     req.SubjectName.EnumerateRelativeDistinguishedNames(false).Select(r => r.GetSingleElementType().Value!).ToArray());
        // a request signed by the device key with ECDSA SHA-256
        var der = Convert.FromBase64String(string.Concat(csr.Split('\n').Where(l => l.Length > 0 && !l.StartsWith("-----"))));
        Assert.Contains("06082A8648CE3D040302", Convert.ToHexString(der));            // ecdsa-with-SHA256
    }

    [Fact]
    public void The_test_certificate_signs_and_the_token_gives_its_certificate()
    {
        var (key, cert) = ZatcaOnboarding.TestCertificate(T0);
        var info = ZatcaDocument.CertificateInfo(cert);
        Assert.Contains("CN=TST-EGS-RetailStore", info.Issuer);
        var (xml, totals) = ZatcaOnboarding.SampleInvoice("388", "0200000", 1, ZatcaDocument.InitialPih, Guid.NewGuid().ToString(),
                                                          EInvoiceVectors.ZatcaDocs[0].Doc.Seller, T0);
        var (signed, hash, _) = ZatcaDocument.Sign(xml, cert, key, ZatcaDocument.SigningTime(T0), totals);
        using var x509 = X509CertificateLoader.LoadCertificate(Convert.FromBase64String(cert));
        string sig = signed.Split("<ds:SignatureValue>")[1].Split("</ds:SignatureValue>")[0];
        Assert.True(x509.GetECDsaPublicKey()!.VerifyData(Convert.FromBase64String(hash), Convert.FromBase64String(sig), HashAlgorithmName.SHA256,
                                                         DSASignatureFormat.Rfc3279DerSequence));
        Assert.Equal(EInvoiceVectors.TestCert, ZatcaOnboarding.TokenCertificate(Token(EInvoiceVectors.TestCert)));
        Assert.Equal("", ZatcaOnboarding.TokenCertificate("not base64!"));
        Assert.Equal("{\"secret\": \"***\", \"x\": \"***\"}", ZatcaOnboarding.MaskSecret("{\"secret\": \"S3\", \"x\": \"S3\"}"));
    }

    private static async Task<ActingUser> ManagerAsync(TestDb t)
    {
        var e = await t.Screens.NewAsync(ScreenSpecs.Users);
        (e.EmployeeName, e.Username, e.RoleID, e.IsActive) = ("TEST manager", "test_manager", 2, true);
        var r = await t.Screens.SaveAsync(ScreenSpecs.Users, e, true, TestDb.Admin);
        Assert.True(r.Status == SaveStatus.Saved, r.Message);
        return new ActingUser(r.Key, "TEST");
    }

    [Fact]
    public async Task The_device_is_onboarded_in_three_steps_as_in_modZatcaApi()
    {
        using var store = new EInvoiceServiceTests.Store("SA");
        string folder = Path.Combine(Path.GetTempPath(), "rs-zatca-" + Guid.NewGuid().ToString("N"));
        int checks = 0;
        var platform = new FakePlatform((req, body) => req.RequestUri!.AbsolutePath switch
        {
            "/e-invoicing/developer-portal/compliance" => (200, "{\"requestID\": 1234567890123, \"binarySecurityToken\": \"" +
                                                                Token(EInvoiceVectors.TestCert) + "\", \"secret\": \"C-SECRET\"}"),
            "/e-invoicing/developer-portal/compliance/invoices" => ++checks == 2
                ? (400, "{\"validationResults\": {\"status\": \"ERROR\", \"errorMessages\": [{\"code\": \"BR-KSA-01\", \"message\": \"bad\"}]}}")
                : (200, "{\"validationResults\": {\"status\": \"PASS\"}}"),
            "/e-invoicing/developer-portal/production/csids" => (200, "{\"binarySecurityToken\": \"" + Token(EInvoiceVectors.TestCert) +
                                                                      "\", \"secret\": \"P-SECRET\"}"),
            _ => (404, ""),
        });
        await using (var db = store.Db.CreateDbContext())
        {
            await db.Settings.ExecuteUpdateAsync(u => u.SetProperty(x => x.ZatcaOnboardStage, (string?)null)
                .SetProperty(x => x.ZatcaProductionToken, (string?)null).SetProperty(x => x.ZatcaKeyFile, (string?)null)
                .SetProperty(x => x.ZatcaCertificate, (string?)null).SetProperty(x => x.EInvoiceEnabled, false));
        }
        var setup = new EInvoiceSetupService(store.Db, store.Db.Permissions, new EInvoiceSetupOptions(folder),
                                             u => new EInvoiceService(store.Db, new HttpClient(platform), null, () => T0) { User = u, KeyFolder = folder });
        try
        {
            var state = await setup.ZatcaStateAsync();
            Assert.Equal(("الفرع الرئيسي", "Retail", "لا توجد شهادة بعد."), (state.Branch, state.Industry, state.CertProblem));
            Assert.Equal("الجهاز غير مسجّل. اكتب رمز التحقق (OTP) من بوابة فاتورة ثم الخطوة 1.", state.StageText);

            // the store settings permission first (a manager has none)
            var manager = await ManagerAsync(store.Db);
            Assert.Equal("إعداد الربط يحتاج صلاحية إعدادات المحل.", (await setup.ZatcaStepAsync(manager, 1, "123345", "x", "y", true)).Note!.Message);
            // step 2 and 3 in their order
            Assert.Equal("اطلب شهادة الامتثال أولًا (الخطوة 1).", (await setup.ZatcaStepAsync(TestDb.Admin, 2, null, null, null, false)).Note!.Message);
            Assert.Equal("أكمل فحوص الامتثال أولًا (الخطوة 2).", (await setup.ZatcaStepAsync(TestDb.Admin, 3, null, null, null, false)).Note!.Message);
            Assert.Equal("اكتب رمز التحقق (OTP) من بوابة فاتورة.", (await setup.ZatcaStepAsync(TestDb.Admin, 1, " ", "x", "y", false)).Note!.Message);
            Assert.Empty(platform.Requests);

            // step 1: the key file, the request with the OTP, the compliance CSID; the secret never reaches the log
            var one = await setup.ZatcaStepAsync(TestDb.Admin, 1, "123345", "الفرع الرئيسي", "Retail", false);
            Assert.Equal(("تمت الخطوة 1.", false), (one.Note!.Message, one.Note.Warning));
            var (req1, body1) = platform.Requests.Single();
            Assert.Equal("123345", req1.Headers.GetValues("OTP").Single());
            Assert.Equal("V2", req1.Headers.GetValues("Accept-Version").Single());
            string csr = Encoding.UTF8.GetString(Convert.FromBase64String(JsonNode.Parse(body1)!["csr"]!.GetValue<string>()));
            var request = CertificateRequest.LoadSigningRequestPem(csr, HashAlgorithmName.SHA256, CertificateRequestLoadOptions.UnsafeLoadCertificateExtensions);
            Assert.StartsWith("CN=EGS-", request.SubjectName.Name);
            await using (var db = store.Db.CreateDbContext())
            {
                var s = await db.Settings.AsNoTracking().SingleAsync();
                Assert.Equal(("COMPLIANCE", "TEST", "1234567890123", "C-SECRET", "الفرع الرئيسي"),
                             (s.ZatcaOnboardStage, s.ZatcaOnboardEnv, s.ZatcaRequestId, s.ZatcaComplianceSecret, s.ZatcaBranchName));
                Assert.Equal(csr, s.ZatcaCsr);
                Assert.StartsWith(Path.Combine(folder, "zatca-key-test-20261207093000"), s.ZatcaKeyFile);
                Assert.True(File.Exists(s.ZatcaKeyFile));
                Assert.Equal(36, s.ZatcaDeviceSerial!.Length);
                var log = await db.EInvoiceLog.AsNoTracking().SingleAsync();
                Assert.Equal(("COMPLIANCE_CSID", "/compliance", "OK", 1), (log.Action, log.Endpoint, log.Result, log.EmployeeID));
                Assert.DoesNotContain("C-SECRET", log.ResponseBody);
                Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "EDIT" && a.ObjectName == "Settings"));
            }
            Assert.Equal("الخطوة 1 تمت: شهادة الامتثال. التالي: فحوص الامتثال.", (await setup.ZatcaStateAsync()).StageText);
            // a second step 1 asks first
            Assert.Equal("سيُنشأ مفتاح جديد ويُعاد تسجيل الجهاز من البداية. هل تريد المتابعة؟",
                         (await setup.ZatcaStepAsync(TestDb.Admin, 1, "1", "x", "y", false)).Question);

            // step 2: the six samples in a chain of hashes; one rejected = the stage stays
            var two = await setup.ZatcaStepAsync(TestDb.Admin, 2, null, null, null, false);
            Assert.True(two.Note!.Warning);
            Assert.StartsWith("لم تجتز 1 من العينات فحص الامتثال." + "\n\n" + "فاتورة ضريبية: PASS" + "\r\n" + "إشعار دائن ضريبي: ERROR - BR-KSA-01: bad",
                              two.Note.Message);
            var samples = platform.Requests.Skip(1).Select(r => JsonNode.Parse(r.Body)!).ToList();
            Assert.Equal(6, samples.Count);
            Assert.Equal("Basic " + Convert.ToBase64String(Encoding.UTF8.GetBytes(Token(EInvoiceVectors.TestCert) + ":C-SECRET")),
                         platform.Requests[1].Request.Headers.GetValues("Authorization").Single());
            string first = Encoding.UTF8.GetString(Convert.FromBase64String(samples[0]["invoice"]!.GetValue<string>()));
            Assert.Contains("<cbc:ID>SME00001</cbc:ID>", first);
            Assert.Contains("<ds:X509Certificate>" + EInvoiceVectors.TestCert + "</ds:X509Certificate>", first);
            string second = Encoding.UTF8.GetString(Convert.FromBase64String(samples[1]["invoice"]!.GetValue<string>()));
            Assert.Contains(samples[0]["invoiceHash"]!.GetValue<string>(), second);          // the previous hash of the chain
            Assert.Equal("COMPLIANCE", (await setup.ZatcaStateAsync()).Stage);
            var again = await setup.ZatcaStepAsync(TestDb.Admin, 2, null, null, null, false);
            Assert.StartsWith("اجتازت العينات فحص الامتثال:" + "\n\n" + "فاتورة ضريبية: PASS", again.Note!.Message);
            Assert.Equal("CHECKED", (await setup.ZatcaStateAsync()).Stage);

            // step 3: the production CSID and its certificate
            var three = await setup.ZatcaStepAsync(TestDb.Admin, 3, null, null, null, false);
            Assert.Equal("تمت الخطوة 3.", three.Note!.Message);
            var done = await setup.ZatcaStateAsync();
            Assert.Equal(("PRODUCTION", EInvoiceVectors.TestCert, ""), (done.Stage, done.Certificate, done.CertProblem));
            Assert.Equal("الجهاز مسجّل لدى الهيئة (البيئة التجريبية). فعّل الإرسال من شاشة الفاتورة الإلكترونية.", done.StageText);
            await using (var db = store.Db.CreateDbContext())
            {
                var s = await db.Settings.AsNoTracking().SingleAsync();
                Assert.Equal("P-SECRET", s.ZatcaProductionSecret);
                Assert.Equal("", EInvoiceService.ZatcaReadyProblem(s));
                Assert.DoesNotContain(await db.EInvoiceLog.Select(l => l.ResponseBody).ToListAsync(), b => b != null && b.Contains("P-SECRET"));
            }
        }
        finally
        {
            if (Directory.Exists(folder))
            {
                Directory.Delete(folder, true);
            }
        }
    }

    [Fact]
    public async Task The_setup_screen_saves_makes_a_test_certificate_and_exports_a_signed_copy()
    {
        using var store = new EInvoiceServiceTests.Store("SA");
        string folder = Path.Combine(Path.GetTempPath(), "rs-zatca-" + Guid.NewGuid().ToString("N"));
        var setup = new EInvoiceSetupService(store.Db, store.Db.Permissions, new EInvoiceSetupOptions(folder));
        try
        {
            var manager = await ManagerAsync(store.Db);
            Assert.Equal("إعداد الربط يحتاج صلاحية إعدادات المحل.", await setup.ZatcaSaveAsync(manager, "", "", ""));
            Assert.Equal("", await setup.ZatcaSaveAsync(TestDb.Admin, "  C:\\openssl.exe ", store.KeyFile,
                                                       "-----BEGIN CERTIFICATE-----\n" + EInvoiceVectors.TestCert + "\n-----END CERTIFICATE-----"));
            var state = await setup.ZatcaStateAsync();
            Assert.Equal(("C:\\openssl.exe", EInvoiceVectors.TestCert, EInvoiceVectors.CertIssuer, EInvoiceVectors.CertSerial, true),
                         (state.OpenSslPath, state.Certificate, state.CertIssuer, state.CertSerial, state.KeyFileHere));
            Assert.StartsWith("تعذّرت قراءة الشهادة: ", EInvoiceSetupService.CertInfo("QUJD").Problem);

            // the signed copy of an invoice: nothing changes in the chain or the invoice
            int id = await store.SellAsync(store.Cash, new CartLine(store.Rice, 1, 23, 0));
            string number;
            string? lastHash;
            await using (var db = store.Db.CreateDbContext())
            {
                number = (await db.SalesInvoices.SingleAsync(h => h.SalesInvoiceID == id)).InvoiceNumber;
                lastHash = (await db.Settings.AsNoTracking().SingleAsync()).LastInvoiceHash;
            }
            Assert.Null(await setup.ZatcaExportXmlAsync(" "));
            Assert.Equal("الفاتورة غير موجودة: X-1", (await setup.ZatcaExportXmlAsync("X-1"))!.Value.Note.Message);
            var copy = (await setup.ZatcaExportXmlAsync(number))!.Value;
            Assert.False(copy.Note.Warning, copy.Note.Message);
            Assert.Equal("ZATCA-" + number + ".xml", copy.FileName);
            Assert.Contains("<cbc:ID>" + number + "</cbc:ID>", copy.Xml);
            await using (var db = store.Db.CreateDbContext())
            {
                var h = await db.SalesInvoices.AsNoTracking().SingleAsync(x => x.SalesInvoiceID == id);
                Assert.Null(h.EInvoiceXml);
                Assert.Equal(lastHash, (await db.Settings.AsNoTracking().SingleAsync()).LastInvoiceHash);
            }

            // the test certificate: the test environment only, and a saved certificate is replaced once confirmed
            var ask = await setup.ZatcaTestCertificateAsync(TestDb.Admin, false);
            Assert.Equal("توجد شهادة محفوظة. هل تريد استبدالها بشهادة تجريبية؟", ask.Question);
            var made = await setup.ZatcaTestCertificateAsync(TestDb.Admin, true);
            Assert.Equal("أُنشئ مفتاح وشهادة تجريبية في المجلد:" + "\n" + folder, made.Note!.Message);
            var test = await setup.ZatcaStateAsync();
            Assert.Equal(Path.Combine(folder, "zatca-test-key.pem"), test.KeyFile);
            Assert.Contains("TST-EGS-RetailStore", test.CertIssuer);
            Assert.Equal("", await store.Service(new FakePlatform((_, _) => (500, ""))).CheckSigningAsync());
            await using (var db = store.Db.CreateDbContext())
            {
                await db.Settings.ExecuteUpdateAsync(u => u.SetProperty(x => x.EInvoiceEnvironment, "SIMULATION"));
            }
            Assert.Equal("الشهادة التجريبية للبيئة التجريبية فقط.", (await setup.ZatcaTestCertificateAsync(TestDb.Admin, true)).Note!.Message);
        }
        finally
        {
            if (Directory.Exists(folder))
            {
                Directory.Delete(folder, true);
            }
        }
    }

    [Fact]
    public async Task The_egyptian_setup_saves_keeps_the_secrets_and_tries_the_login()
    {
        using var store = new EInvoiceServiceTests.Store("EG");
        var platform = new FakePlatform((req, body) => body.Contains("client_id=pos-id")
            ? (200, "{\"access_token\": \"T1\", \"expires_in\": 3600}")
            : (401, "{\"error\": \"invalid_client\"}"));
        var setup = new EInvoiceSetupService(store.Db, store.Db.Permissions, null,
                                             u => new EInvoiceService(store.Db, new HttpClient(platform), null, () => T0) { User = u });
        var state = await setup.EtaStateAsync();
        Assert.Equal(13, EInvoiceSetupService.EtaFields.Length);
        Assert.Equal(("pos-id", "POS-0001", "4711"), (state.Values["EtaClientId"], state.Values["EtaPosSerial"], state.Values["EtaActivityCode"]));
        Assert.False(state.Values.ContainsKey("EtaClientSecret"));                    // a secret never leaves the server
        Assert.True(state.SecretsSet["EtaClientSecret"]);
        Assert.False(state.SecretsSet["EtaTokenPin"]);
        Assert.Equal("", state.ReadyProblem);

        var manager = await ManagerAsync(store.Db);
        Assert.Equal("إعداد الربط يحتاج صلاحية إعدادات المحل.", await setup.EtaSaveAsync(manager, new Dictionary<string, string?>()));
        var values = EInvoiceSetupService.EtaFields.ToDictionary(f => f.Field, f => f.Secret ? null : (string?)state.Values[f.Field]);
        values["EtaActivityCode"] = " 47 ";
        values["EtaPosOsVersion"] = "  ";
        values["EtaTokenPin"] = "1234";
        Assert.Equal("", await setup.EtaSaveAsync(TestDb.Admin, values));
        await using (var db = store.Db.CreateDbContext())
        {
            var s = await db.Settings.AsNoTracking().SingleAsync();
            Assert.Equal(("47", null, "1234", "pos-secret", "erp-secret"), (s.EtaActivityCode, s.EtaPosOsVersion, s.EtaTokenPin, s.EtaClientSecret,
                                                                            s.EtaErpClientSecret));
            Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "EDIT" && a.ObjectName == "Settings"));
        }
        Assert.Equal("إعداد الإيصال الإلكتروني ناقص:" + "\r\n" + "- كود النشاط (4 أرقام)" + "\r\n", (await setup.EtaStateAsync()).ReadyProblem);

        var login = await setup.EtaTestLoginAsync(TestDb.Admin);
        Assert.False(login.Warning);
        Assert.StartsWith("البيئة التجريبية" + "\n" + "جهاز نقطة البيع (الإيصال): تم الدخول." + "\n" + "البرنامج (الفاتورة الإلكترونية): " +
                          "رفضت المصلحة بيانات دخول البرنامج (رمز 401): invalid_client", login.Message);
        Assert.Equal(2, platform.Requests.Count);
        await using (var db = store.Db.CreateDbContext())
        {
            await db.Settings.ExecuteUpdateAsync(u => u.SetProperty(x => x.EtaClientId, (string?)null).SetProperty(x => x.EtaErpClientId, (string?)null));
        }
        Assert.Equal(("اكتب بيانات الدخول واحفظها أولًا.", true), ((await setup.EtaTestLoginAsync(TestDb.Admin)).Message,
                                                                  (await setup.EtaTestLoginAsync(TestDb.Admin)).Warning));
    }
}
