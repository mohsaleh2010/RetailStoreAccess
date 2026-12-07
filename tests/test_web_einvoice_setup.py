"""Plan 8, batch 8J-2 (docs/108-Web-EInvoice-Setup.md): the setup of the e-invoicing platforms on the web.
  * EInvoiceService.Onboarding.cs = the three steps of modZatcaApi (ZatcaRequestCompliance, ZatcaComplianceChecks,
    ZatcaRequestProduction) with their checks, order, messages, log lines and settings; the key and the certificate request are
    made by .NET (ZatcaOnboarding) from the configuration of ZatcaCsrConfig;
  * the compliance samples of the Python mirror (zatca_api_reference.sample_invoice) follow ZatcaSampleXml, and their hashes
    reach xUnit (EInvoiceVectors.ZatcaSamples);
  * EInvoiceSetupService = frmZatcaSetup (ZatcaSetupSave / TestCertificate / ExportXml, ZatcaOnboardShow / Step) and
    frmEtaSetup (EtaSetupLoad / Show / Save / TestLogin);
  * the pages start with PageHeader, check the Access form, and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/EInvoiceSetupTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

from test_currency import proc  # noqa: E402
from test_web_cheques import method  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

import zatca_api_reference as ZA  # noqa: E402
import zatca_xml_reference as ZX  # noqa: E402

SERVICES = "web/src/RetailStore.Data/Services/"
SETUP = SERVICES + "EInvoiceSetupService.cs"
ONBOARD = SERVICES + "EInvoiceService.Onboarding.cs"
DOMAIN = "web/src/RetailStore.Domain/EInvoicing/ZatcaOnboarding.cs"
API_VBA = "src/vba/modZatcaApi.bas"
XML_VBA = "src/vba/modZatcaXml.bas"
ETA_VBA = "src/vba/modEtaReceipt.bas"

# the captions of the web page that Access has no room for (the description of each step, the stage in a word)
WEB_ONLY = {"مفتاح جديد وطلب شهادة يُرسل مع رمز التحقق، فتصدر الهيئة شهادة الامتثال.",
            "ست عينات موقّعة: فاتورة وإشعار دائن وإشعار مدين، ضريبية ومبسطة.", "الشهادة التي توقّع بها الفواتير الحقيقية.",
            "الخطوة 1 تمت", "الخطوة 2 تمت", "مسجّل لدى الهيئة", "غير مسجّل"}


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_the_modules(self):
        code = "".join(read(s) for s in (API_VBA, XML_VBA, ETA_VBA, "src/vba/modEInvoice.bas", "tools/forms_einvoice.py"))
        for path, at_least in ((SETUP, 25), (ONBOARD, 15), (DOMAIN, 6)):
            messages = arabic_literals(read(path)) - WEB_ONLY
            self.assertGreaterEqual(len(messages), at_least, path)
            for m in messages:
                if m.endswith("\\"):
                    continue                         # a caption with quotes inside (the signer arguments): checked with the fields
                with self.subTest(path=path, m=m):
                    self.assertIn(m, code)

    def test_the_three_steps_keep_the_order_of_modZatcaApi(self):
        code = read(ONBOARD)
        vba = read(API_VBA)
        for name, sub, steps in (
                ("public async Task<string> ZatcaRequestComplianceAsync", "ZatcaRequestCompliance",
                 ['"SA"', "منصة فاتورة للمنشآت في السعودية فقط", "بيانات المحل ناقصة:", "اكتب رمز التحقق (OTP) من بوابة فاتورة.",
                  "تعذّر إنشاء المفتاح ببرنامج OpenSSL: ", "تعذّر إنشاء طلب الشهادة: ", '"/compliance"', '"COMPLIANCE_CSID"',
                  "لم تُصدر الهيئة شهادة الامتثال: ", '"ZatcaDeviceSerial"', '"ZatcaKeyFile"', '"ZatcaCsr"', '"ZatcaComplianceToken"',
                  '"ZatcaRequestId"', '"ZatcaProductionToken"', '"ZatcaOnboardEnv"', '"COMPLIANCE"']),
                ("public async Task<(string Problem, string Report)> ZatcaComplianceChecksAsync", "ZatcaComplianceChecks",
                 ["اطلب شهادة الامتثال أولًا (الخطوة 1).", '"/compliance/invoices"', "validationResults.status", '"COMPLIANCE_CHECK"',
                  '"errorMessages"', "لم تجتز ", " من العينات فحص الامتثال.", '"CHECKED"']),
                ("public async Task<string> ZatcaRequestProductionAsync", "ZatcaRequestProduction",
                 ['"CHECKED"', "أكمل فحوص الامتثال أولًا (الخطوة 2).", '"/production/csids"', '"PRODUCTION_CSID"',
                  "لم تُصدر الهيئة الشهادة الفعلية: ", '"ZatcaProductionToken"', '"ZatcaCertificate"', '"PRODUCTION"'])):
            with self.subTest(sub):
                in_order(self, method(code, name), steps)
                in_order(self, proc(vba, sub), [s.replace('"ZatcaKeyFile"', '"ZatcaKeyFile"') for s in steps])
        # the secrets never reach the log; the OTP goes in its header
        compliance = method(code, "public async Task<string> ZatcaRequestComplianceAsync")
        self.assertIn('("OTP", ', compliance)
        self.assertIn("ZatcaOnboarding.MaskSecret(reply)", compliance)
        self.assertIn("ZatcaOnboarding.MaskSecret(reply)", method(code, "public async Task<string> ZatcaRequestProductionAsync"))
        self.assertIn("MaskSecret(reply)", proc(vba, "ZatcaRequestCompliance"))

    def test_the_screens_keep_the_order_of_access(self):
        code = read(SETUP)
        xml = read(XML_VBA)
        api = read(API_VBA)
        eta = read(ETA_VBA)
        in_order(self, method(code, "public async Task<SetupAnswer> ZatcaStepAsync"),
                 ["CanAsync(user)", "NoPermission", "stepNo == 1", "سيُنشأ مفتاح جديد ويُعاد تسجيل الجهاز من البداية. هل تريد المتابعة؟",
                  "ZatcaRequestComplianceAsync", "ZatcaComplianceChecksAsync", "ZatcaRequestProductionAsync", "اجتازت العينات فحص الامتثال:",
                  "تمت الخطوة "])
        in_order(self, proc(api, "ZatcaOnboardStep"),
                 ['HasPermission("SETTINGS")', "إعداد الربط يحتاج صلاحية إعدادات المحل.", "StepNo = 1",
                  "سيُنشأ مفتاح جديد ويُعاد تسجيل الجهاز من البداية. هل تريد المتابعة؟", "ZatcaRequestCompliance(", "ZatcaComplianceChecks(",
                  "ZatcaRequestProduction()", "اجتازت العينات فحص الامتثال:", "تمت الخطوة "])
        for stage in ("الخطوة 1 تمت: شهادة الامتثال. التالي: فحوص الامتثال.", "الخطوة 2 تمت: اجتازت العينات الفحص. التالي: الشهادة الفعلية.",
                      "). فعّل الإرسال من شاشة الفاتورة الإلكترونية.", "الجهاز غير مسجّل. اكتب رمز التحقق (OTP) من بوابة فاتورة ثم الخطوة 1."):
            self.assertIn(stage, proc(api, "ZatcaOnboardShow"))
            self.assertIn(stage, method(code, "public static string StageText"))
        in_order(self, method(code, "public async Task<string> ZatcaSaveAsync"),
                 ["CanAsync(user)", "Audit.Snapshot", "OpenSslPath", "ZatcaKeyFile", "ZatcaCertificate", '"EDIT"'])
        in_order(self, proc(xml, "ZatcaSetupSave"),
                 ['HasPermission("SETTINGS")', "AuditSnapshot", "OpenSslPath", "ZatcaKeyFile", "ZatcaCertificate", '"EDIT"', "تم حفظ إعداد الربط."])
        in_order(self, method(code, "public async Task<SetupAnswer> ZatcaTestCertificateAsync"),
                 ["CanAsync(user)", '!= "TEST"', "الشهادة التجريبية للبيئة التجريبية فقط.", "توجد شهادة محفوظة. هل تريد استبدالها بشهادة تجريبية؟",
                  "zatca-test-key.pem", "أُنشئ مفتاح وشهادة تجريبية في المجلد:"])
        in_order(self, proc(xml, "ZatcaSetupTestCertificate"),
                 ['HasPermission("SETTINGS")', '<> "TEST"', "الشهادة التجريبية للبيئة التجريبية فقط.",
                  "توجد شهادة محفوظة. هل تريد استبدالها بشهادة تجريبية؟", "ZatcaMakeTestCertificate", "أُنشئ مفتاح وشهادة تجريبية في المجلد:"])
        self.assertIn('"\\zatca-test-key.pem"', proc(xml, "ZatcaMakeTestCertificate"))
        in_order(self, method(code, "public async Task<(ScreenNote Note, string FileName, string Xml)?> ZatcaExportXmlAsync"),
                 ["return null", "الفاتورة غير موجودة: ", "ZatcaSignedCopyAsync", '"ZATCA-"', "تم إنشاء الملف الموقّع:", "بصمة الفاتورة: "])
        in_order(self, proc(xml, "ZatcaSetupExportXml"),
                 ["Exit Sub", "الفاتورة غير موجودة: ", "ZatcaBuildSigned", '"\\ZATCA-"', "تم إنشاء الملف الموقّع:", "بصمة الفاتورة: "])
        in_order(self, method(read(ONBOARD), "public async Task<(string Problem, string Xml, string Hash)> ZatcaSignedCopyAsync"),
                 ["ZatcaDataProblemAsync", "لا توجد شهادة الجهاز (CSID) في إعداد الربط.", "LastInvoiceHash", "ZatcaDocumentXmlAsync"])
        in_order(self, proc(xml, "ZatcaBuildSigned"), ["ZatcaDataProblem", "لا توجد شهادة الجهاز (CSID) في إعداد الربط.", "ZatcaDocumentXml"])
        # frmEtaSetup
        in_order(self, method(code, "public async Task<string> EtaSaveAsync"), ["CanAsync(user)", "Audit.Snapshot", "foreach (var f in EtaFields)", '"EDIT"'])
        in_order(self, proc(eta, "EtaSetupSave"), ['HasPermission("SETTINGS")', "AuditSnapshot", "rs.Edit", '"EDIT"', "تم حفظ إعداد الربط."])
        login = ["EtaClientId", "جهاز نقطة البيع (الإيصال): تم الدخول.", "جهاز نقطة البيع (الإيصال): ", "EtaErpClientId",
                 "البرنامج (الفاتورة الإلكترونية): تم الدخول.", "البرنامج (الفاتورة الإلكترونية): ", "اكتب بيانات الدخول واحفظها أولًا.",
                 "EnvironmentName"]
        in_order(self, method(code, "public async Task<ScreenNote> EtaTestLoginAsync"), login)
        in_order(self, proc(eta, "EtaSetupTestLogin"), login)
        self.assertIn("الإعداد مكتمل. فعّل الإرسال من شاشة الفاتورة الإلكترونية.", proc(eta, "EtaSetupShow"))

    def test_the_fields_of_the_egyptian_setup_are_those_of_access(self):
        code = read(SETUP)
        fields = re.findall(r'"(\w+)"', re.search(r"SetupFields = Array\(([^)]*)\)", read(ETA_VBA), re.S).group(1))
        self.assertEqual(len(fields), 13)
        web = re.findall(r'new\("(Eta\w+)", "', code)
        self.assertEqual(web, fields)
        import forms_einvoice  # noqa: F401
        layout = read("tools/forms_einvoice.py")
        for field, caption, secret in re.findall(r'new\("(Eta\w+)", "((?:[^"\\]|\\.)*)", (true|false)\)', code):
            with self.subTest(field):
                self.assertIn(caption.replace('\\"', '"'), layout)
                self.assertEqual(secret == "true", field in ("EtaClientSecret", "EtaPreSharedKey", "EtaErpClientSecret", "EtaTokenPin"))
        # a secret is never sent to the browser or by the API
        self.assertIn("Where(f => !f.Secret)", method(code, "public async Task<EtaSetupState> EtaStateAsync"))
        self.assertIn("f.Secret && v is null", method(code, "public async Task<string> EtaSaveAsync"))

    def test_the_certificate_request_follows_zatca_csr_config(self):
        domain = read(DOMAIN)
        vba = proc(read(API_VBA), "ZatcaCsrConfig")
        for part in ("SolutionName", "InvoiceTypes", "1.3.6.1.4.1.311.20.2", '"2.5.29.17"', "TemplateName(env)"):
            self.assertIn(part, domain)
        # the subject C, OU, O, CN and the device data SN, UID, title, registeredAddress, businessCategory, in the order of Access
        in_order(self, vba, ['"C = SA"', '"OU = "', '"O = "', '"CN = "', '"SN = 1-"', '"UID = "', '"title = "', '"registeredAddress = "',
                             '"businessCategory = "'])
        in_order(self, method(domain, "public static string CsrPem"),
                 ['"2.5.4.6", "SA"', '"2.5.4.11"', '"2.5.4.10"', '"2.5.4.3"', '"2.5.4.4"', '"0.9.2342.19200300.100.1.1"', '"2.5.4.12"',
                  '"2.5.4.26"', '"2.5.4.15"', "TemplateOid", '"2.5.29.17"', "CreateSigningRequestPem"])
        self.assertIn('ECCurve.CreateFromFriendlyName("secp256k1")', domain)
        self.assertIn("-name secp256k1 -genkey", proc(read(API_VBA), "ZatcaRequestCompliance"))

    def test_the_samples_follow_zatca_sample_xml(self):
        vba = proc(read(API_VBA), "ZatcaSampleXml")
        for part in ('"Compliance Test Buyer", "399999999800003"', '"Prince Sultan", "2322"', '"Al-Murabba", "Riyadh", "23333"',
                     '"SME00001"', '"Compliance check"', '"Compliance item"', '"0100000"', '"SME" & Format$(Icv, "00000")'):
            self.assertIn(part, vba)
        for part in ("Compliance Test Buyer", "399999999800003", "Prince Sultan", "SME00001", "Compliance check", "Compliance item"):
            self.assertIn(part, read(DOMAIN))
        types = re.findall(r'"(\d{3})", "(\d{7})", "([^"]+)"', re.sub(r'_\s*\n\s*', "", proc(read(API_VBA), "ZatcaComplianceChecks")))
        self.assertEqual([(t, s) for t, s, _ in types], ZA.SAMPLES)
        self.assertEqual([c for _, _, c in types], ZA.SAMPLE_NAMES)
        seller = dict(name="Store", vat="399999999900003", crn="1", street="s", building="1234", plot="", district="d", city="c",
                      postal="12345")
        hashes = set()
        for i, (t, s) in enumerate(ZA.SAMPLES):
            d = ZA.sample_invoice(t, s, i + 1, ZX.INITIAL_PIH, f"u-{i}", seller, "2026-12-07", "09:30:00")
            xml = ZX.invoice_xml(d)
            self.assertIn(f">SME0000{i + 1}<", xml)
            self.assertEqual("<cac:BillingReference>" in xml, t != "388")
            self.assertEqual("Compliance Test Buyer" in xml, s == "0100000")
            hashes.add(ZX.invoice_hash(xml))
        self.assertEqual(len(hashes), 6)
        vectors = read("web/tests/RetailStore.Tests/Generated/EInvoiceVectors.g.cs")
        self.assertIn("ZatcaSamples", vectors)
        self.assertIn("ZatcaCsrConfig", vectors)


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        work = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        for route, form in (("zatca-setup", "frmZatcaSetup"), ("eta-setup", "frmEtaSetup")):
            self.assertIn('("' + route + '", Icons.Material.Outlined.', nav)
            self.assertIn('new("' + route + '", "' + form + '"', work)
        for page, route, calls in (
                ("EInvoicing/ZatcaSetupPage.razor", "/zatca-setup",
                 ("ZatcaStateAsync", "ZatcaSaveAsync", "ZatcaStepAsync", "ZatcaTestCertificateAsync", "ZatcaExportXmlAsync")),
                ("EInvoicing/EtaSetupPage.razor", "/eta-setup", ("EtaStateAsync", "EtaSaveAsync", "EtaTestLoginAsync"))):
            with self.subTest(page):
                text = read("web/src/RetailStore.UI/Pages/" + page)
                self.assertIn('@page "' + route + '"', text)
                self.assertIn("@attribute [Authorize]", text)
                self.assertIn("OpenProblemAsync(", text)
                self.assertIn("<PageHeader", text)
                self.assertIn("<SettingsLayout", text)
                self.assertIn("<FormFooter", text)
                self.assertNotIn("style=", text)
                self.assertNotIn("AutoFocus", text)
                self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
                for call in calls:
                    self.assertIn(call + "(", text)
        api = read("web/src/RetailStore.Web/Api/EInvoiceSetupApi.cs")
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 8)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 8)
        self.assertEqual(len(re.findall(r'\.Needs\("SETTINGS", EInvoiceSetupService\.(Zatca|Eta)Form\)', api)), 8)
        self.assertIn("EInvoiceSetupApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        self.assertIn("services.AddScoped<EInvoiceSetupService>()", read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs"))
        self.assertIn('"App_Data", "ZATCA"', read("web/src/RetailStore.Web/Program.cs"))


if __name__ == "__main__":
    unittest.main()
