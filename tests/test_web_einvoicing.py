"""Plan 8, batch 8J-1 (docs/107-Web-EInvoicing-Office-Names.md): e-invoicing, the office tasks and the English names on the web.
  * EInvoiceScreenService answers with the messages of modEInvoice (frmEInvoices), in their order (EInvoiceSettingChanged,
    EInvoicesSendPicked / SendAll, EInvoicesRefresh, EInvoicesCancelPicked), its choices and names those of forms_einvoice and
    qryEInvoiceDocs;
  * OfficeSyncScreenService answers with the messages of modOfficeSync (OfficeSyncShow, OfficeSyncSave, OfficeSyncRunNow);
  * EnglishNamesService follows modEnglishNames (SaveEnglishNameRows: permission, lengths, then the changes with their audit) and
    Transliteration = Transliterate, its tables generated from tools/translit.py and master_en.names_screen_specs;
  * the pages start with PageHeader, check the Access form, and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/EInvoicingScreenTests.cs), run by tests/test_web.py."""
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

SERVICES = "web/src/RetailStore.Data/Services/"
EINV = SERVICES + "EInvoiceScreenService.cs"
OFFICE = SERVICES + "OfficeSyncScreenService.cs"
NAMES = SERVICES + "EnglishNamesService.cs"
PAGES = "web/src/RetailStore.UI/Pages/"


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_the_modules(self):
        for path, sources, at_least in (
                (EINV, ["src/vba/modEInvoice.bas", "tools/forms_einvoice.py", "tools/queries.py"], 30),
                (OFFICE, ["src/vba/modOfficeSync.bas"], 5),
                (NAMES, ["src/vba/modEnglishNames.bas"], 4)):
            code = "".join(read(s) for s in sources)
            messages = arabic_literals(read(path))
            self.assertGreaterEqual(len(messages), at_least, path)
            for m in messages:
                if m == "السجل غير موجود.":
                    continue                     # the web's own answer to a table or key that is not there (ApiResults.NotFound)
                with self.subTest(path=path, m=m):
                    self.assertIn(m, code)

    def test_the_e_invoice_screen_keeps_the_order_of_access(self):
        code = read(EINV)
        vba = read("src/vba/modEInvoice.bas")
        in_order(self, method(code, "public async Task<string> SaveSettingsAsync"),
                 ['"SETTINGS"', "تغيير إعدادات الفاتورة الإلكترونية يحتاج صلاحية إعدادات المحل.", "ReadyProblemAsync",
                  "لا يمكن تفعيل الفاتورة الإلكترونية الآن:", "Audit.Snapshot", '"EDIT"'])
        in_order(self, proc(vba, "EInvoiceSettingChanged"),
                 ['"SETTINGS"', "تغيير إعدادات الفاتورة الإلكترونية يحتاج صلاحية إعدادات المحل.", "problem = EInvoiceReadyProblem()",
                  "لا يمكن تفعيل الفاتورة الإلكترونية الآن:", "AuditSnapshot", '"EDIT"'])
        for name, sub, steps in (
                ("public async Task<ScreenNote> SendPickedAsync", "EInvoicesSendPicked",
                 ["اختر مستندًا من القائمة.", "تم الإرسال.", "تم الإرسال مع تحذير: ", "لم يُقبل المستند: "]),
                ("public async Task<ScreenNote> SendAllAsync", "EInvoicesSendAll",
                 ["الفاتورة الإلكترونية غير مفعّلة في الإعدادات.", "أُرسل ", " مستند.", " ولم يُرسل "]),
                ("public async Task<ScreenNote> RefreshAsync", "EInvoicesRefresh",
                 ["منصة فاتورة ترد عند الإرسال، فلا حاجة لتحديث الحالة.", "تعذّر تحديث الحالة: ", "رُوجع ", " إيصال، وتغيّرت حالة "]),
                ("public async Task<ScreenNote?> CancelPickedAsync", "EInvoicesCancelPicked",
                 ["في السعودية يُصحَّح المستند بإشعار دائن، ولا يُلغى.", "اختر مستندًا من القائمة.",
                  "أُلغي المستند لدى المصلحة. سجّل مرتجعًا في البرنامج إن لزم.", "لم يُلغَ المستند: "])):
            with self.subTest(sub):
                web = method(code, name)
                self.assertIn("EditProblemAsync(user)", web[:web.index(steps[0])])     # CanScreenAction(frm.Name, "EDIT") first
                in_order(self, web, steps)
                in_order(self, proc(vba, sub), ['CanScreenAction(frm.Name, "EDIT")'] + steps)

    def test_choices_and_names_are_those_of_access(self):
        code = read(EINV)
        forms = read("tools/forms_einvoice.py")
        import forms_einvoice as FE
        for row in (FE.STATUS_FILTER, FE.ENVIRONMENTS):
            parts = row.split(";")
            for key, name in zip(parts[0::2], parts[1::2]):
                with self.subTest(key):
                    self.assertIn('("' + key + '", "' + name + '")', code)
        query = read("tools/queries.py")
        doc = query[query.index('Query("qryEInvoiceDocs"'):query.index('Query("EInvoiceReportQuery"')]
        for status, name in re.findall(r"h\.ZatcaStatus = '(\w+)', '([^']+)'", doc):
            with self.subTest(status):
                self.assertIn('["' + status + '"] = "' + name + '"', code)
        self.assertIn('"لا يُرسل"', code)
        where = proc(read("src/vba/modEInvoice.bas"), "EInvoiceStatusWhere")
        for status in ("PENDING", "REJECTED", "INVALID", "WARNING", "REPORTED", "CLEARED", "SUBMITTED", "VALID"):
            self.assertIn("'" + status + "'", where)
            self.assertIn('"' + status + '"', method(code, "public static string[]? StatusesOf"))
        self.assertIn("AddHours(-20)", code)
        self.assertTrue(forms)

    def test_the_office_tasks_screen(self):
        code = read(OFFICE)
        vba = read("src/vba/modOfficeSync.bas")
        save = method(code, "public async Task<string> SaveAsync")
        in_order(self, save, ["اكتب عدد الدقائق من 0 إلى 1440.", "1440", "Audit.Snapshot", '"OFFICE_SYNC_SETTINGS"'])
        in_order(self, proc(vba, "OfficeSyncSave"), ["اكتب عدد الدقائق من 0 إلى 1440.", "1440", "AuditSnapshot",
                                                     '"OFFICE_SYNC_SETTINGS"', "تم حفظ إعداد مهام المكتب."])
        show = proc(vba, "OfficeSyncShow")
        for m in ("(التشغيل التلقائي متوقف)", "(تعمل تلقائيًا على جهاز آخر)", "TOP 200"):
            self.assertIn(m, show)
        self.assertIn("MaxLogRows = 200", code)
        self.assertIn('RunAsync("MANUAL"', method(code, "public async Task<(OfficeSyncRun Run, ScreenNote Note)> RunNowAsync"))
        self.assertIn('"WEB-" + Environment.MachineName', code)

    def test_the_english_names_follow_modEnglishNames(self):
        code = read(NAMES)
        in_order(self, method(code, "public async Task<(string Problem, int Saved)> SaveAsync"),
                 ["ScreenAction.Edit", "الاسم الإنجليزي أطول من ", " حرفًا: ", "Audit.Snapshot", "LineAudit.EditedAsync", '"EDIT"'])
        in_order(self, proc(read("src/vba/modEnglishNames.bas"), "SaveEnglishNameRows"),
                 ["الاسم الإنجليزي أطول من ", " حرفًا: ", "AuditSnapshot", "AuditEdited", '"EDIT"'])
        import master_en
        import translit
        generated = read("web/src/RetailStore.Domain/Generated/EnglishNames.g.cs")
        for t, k, a, e, size, cap in master_en.names_screen_specs():
            self.assertIn(f'new("{t}", "{k}", "{a}", "{e}", {size}, "{cap}")', generated)
        for table in (translit.LETTERS, translit.WORDS, translit.FIRST_LETTERS):
            for ar, en in table.items():
                self.assertIn(f'["{ar}"] = "{en}"', generated)
        vectors = read("web/tests/RetailStore.Tests/Generated/Vectors.g.cs")
        self.assertIn('("مؤسسة النور للتجارة", "Establishment Al-Nor Trading")', vectors)


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        work = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        for route, form in (("einvoices", "frmEInvoices"), ("office-sync", "frmOfficeSync"), ("english-names", "frmEnglishNames")):
            self.assertIn('("' + route + '", Icons.Material.Outlined.', nav)
            self.assertIn('new("' + route + '", "' + form + '"', work)
        for page, route, calls in (
                ("EInvoicing/EInvoicesPage.razor", "/einvoices",
                 ("StateAsync", "DocsAsync", "LogAsync", "SaveSettingsAsync", "SendAllAsync", "SendPickedAsync", "RefreshAsync")),
                ("Admin/OfficeSyncPage.razor", "/office-sync", ("StateAsync", "LogAsync", "SaveAsync", "RunNowAsync")),
                ("Admin/EnglishNamesPage.razor", "/english-names", ("ListAsync", "Suggest", "SaveAsync"))):
            with self.subTest(page):
                text = read(PAGES + page)
                self.assertIn('@page "' + route + '"', text)
                self.assertIn("@attribute [Authorize]", text)
                self.assertIn("OpenProblemAsync(", text)
                self.assertIn("<PageHeader", text)
                self.assertNotIn("style=", text)
                self.assertNotIn("AutoFocus", text)
                self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
                for call in calls:
                    self.assertIn(call + "(", text)
        self.assertIn("CancelPickedAsync(", read("web/src/RetailStore.UI/Components/EInvoiceCancelDialog.razor"))
        api = read("web/src/RetailStore.Web/Api/EInvoicingApi.cs")
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 15)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 15)
        self.assertIn("EInvoicingApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        services = read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs")
        for s in ("EInvoiceScreenService", "OfficeSyncScreenService", "EnglishNamesService"):
            self.assertIn("services.AddScoped<" + s + ">()", services)


if __name__ == "__main__":
    unittest.main()
