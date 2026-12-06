"""Plan 8, batch 8G-1 (docs/100-Web-Fiscal-Closing.md): the fiscal periods and the closing of periods and years on the web.
  * FiscalService answers with the messages of modFiscal / modClosing, in their order (CanFiscal, FiscalPeriodProblem,
    DeleteLastFiscalPeriod, ClosePeriod, ReopenPeriod, YearCloseProblem, CloseFiscalYear, ReopenFiscalYear);
  * the keys of the years follow FiscalKeys / FiscalYearStart / FiscalYearEnd, the closing entry goes to 3300;
  * the pages /fiscal-periods and /period-closing keep the questions and texts of the screens, and the API names every operation
    with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/FiscalTests.cs), run by tests/test_web.py."""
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

SERVICE = "web/src/RetailStore.Data/Services/FiscalService.cs"
PERIODS = "web/src/RetailStore.UI/Pages/Accounting/FiscalPeriodsPage.razor"
CLOSING = "web/src/RetailStore.UI/Pages/Accounting/PeriodClosingPage.razor"
WORK = "web/src/RetailStore.UI/Services/WorkPages.cs"


def fiscal(name):
    return proc(read("src/vba/modFiscal.bas"), name)


def closing(name):
    return proc(read("src/vba/modClosing.bas"), name)


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_the_modules(self):
        code = read("src/vba/modFiscal.bas") + read("src/vba/modClosing.bas")
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 25)
        for m in messages:
            with self.subTest(m):
                self.assertIn(m, code)

    def test_the_period_rules_keep_their_order(self):
        steps = ["اكتب اسم الفترة.", "أدخل بداية الفترة ونهايتها.", "نهاية الفترة لا تكون قبل بدايتها.",
                 "الفترة المالية لا تزيد على 24 شهرًا.", "توجد فترة بهذا الاسم.", "تبدأ الفترة الجديدة في ",
                 "لا تنتهي فترتان في سنة ميلادية واحدة", "تبدأ الفترة الأولى بعد آخر سنة مقفلة (", "توجد قيود قبل "]
        in_order(self, method(read(SERVICE), "public static async Task<string> PeriodProblemAsync"), steps)
        in_order(self, fiscal("FiscalPeriodProblem"), steps)
        in_order(self, method(read(SERVICE), "public async Task<string> DeleteLastPeriodAsync"),
                 ["CanFiscalAsync", "لا توجد فترات.", "الفترة مقفلة. أعد فتحها أولًا", '"FISCAL_PERIOD_DELETE"'])
        in_order(self, fiscal("DeleteLastFiscalPeriod"),
                 ["CanFiscal", "لا توجد فترات.", "الفترة مقفلة. أعد فتحها أولًا", '"FISCAL_PERIOD_DELETE"'])
        for m in ("لا تملك صلاحية الفترات المالية (إقفال الفترات).", '"PERIOD_CLOSE"', " في شاشة الفترات المالية."):
            self.assertIn(m, method(read(SERVICE), "private async Task<string> CanFiscalAsync"))
            self.assertIn(m, fiscal("CanFiscal"))

    def test_the_closing_rules_keep_their_order(self):
        code = read(SERVICE)
        steps = ["يُقفل ما قبل اليوم فقط", "بالفعل. لإرجاعها استخدم «إعادة الفتح».", "JournalReady", '"CLOSE"']
        in_order(self, method(code, "public async Task<string> ClosePeriodAsync"), ["CanCloseAsync"] + steps)
        in_order(self, closing("ClosePeriod"), ["CanClose"] + steps)
        steps = ["لا توجد فترة مقفلة.", "، أو اترك التاريخ فارغًا لفتح كل الفترات.", " مقفلة بقيد إقفال. أعد فتح السنة أولًا.",
                 "اكتب سبب إعادة الفتح.", '"REOPEN"']
        in_order(self, method(code, "public async Task<string> ReopenPeriodAsync"), ["CanCloseAsync"] + steps)
        in_order(self, closing("ReopenPeriod"), ["CanClose"] + steps)
        steps = [" مقفلة بالفعل.", "تُقفل السنة بعد انتهائها (بعد ", " ليست في الفترات المالية.", " أولًا: السنوات تُقفل بالترتيب."]
        in_order(self, method(code, "private async Task<string> YearCloseProblemAsync"), ["CanCloseAsync"] + steps)
        in_order(self, closing("YearCloseProblem"), ["CanClose"] + steps)
        steps = [" غير مقفلة.", "تُعاد فتح آخر سنة مقفلة فقط (", "اكتب سبب إعادة فتح السنة.", '"YEAR_OPEN"', "SyncJournal"]
        in_order(self, method(code, "public async Task<string> ReopenYearAsync"), ["CanCloseAsync"] + steps)
        in_order(self, closing("ReopenFiscalYear"), ["CanClose"] + steps)
        self.assertIn('"أصلح هذا أولًا، ثم أقفل:\\n"', code)

    def test_the_year_closing_is_that_of_close_fiscal_year(self):
        code = method(read(SERVICE), "public async Task<string> CloseYearAsync")
        in_order(self, code, ["YearCloseProblemAsync", "JournalReadyAsync", "BeginTransactionAsync", "إقفال السنة ", '"FY-" + key',
                              "RetainedEarnings", "صافي ربح السنة ", "صافي خسارة السنة ", '"YEAR_CLOSE"', "CommitAsync",
                              "SyncJournalAsync"])
        in_order(self, closing("CloseFiscalYear"), ["YearCloseProblem", "JournalReady", "BeginTrans", '"FY-" & FiscalYear',
                                                    "RETAINED_EARNINGS", "صافي ربح السنة ", '"YEAR_CLOSE"', "CommitTrans", "SyncJournal"])
        self.assertIn("public const int RetainedEarnings = 3300;", read(SERVICE))
        self.assertIn("Public Const RETAINED_EARNINGS As Long = 3300", read("src/vba/modClosing.bas"))
        for part in ('"REVENUE"', '"EXPENSE"'):
            self.assertIn(part, code)
            self.assertIn(part.replace('"', "'"), closing("CloseFiscalYear"))

    def test_the_screen_texts_are_those_of_the_access_screens(self):
        work = read(WORK)
        block = work[work.index("public const string FirstPeriodHint"):work.index("public static string ClosingActionName")]
        code = re.sub(r'"\s*&\s*_\s*\n\s*"', "", read("src/vba/modFiscal.bas") + read("src/vba/modClosing.bas"))
        block = re.sub(r'"\s*\+\s*\n\s*"', "", block)
        for m in re.findall(r'"([^"]*[؀-ۿ][^"]*)"', block):
            with self.subTest(m):
                self.assertIn(m, code)
        for m in ("إقفال فترة", "إعادة فتح", "إقفال سنة", "إعادة فتح سنة"):
            self.assertIn(f"'{m}'", read("tools/forms_journal.py"))


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        work = read(WORK)
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        for route, form in (("fiscal-periods", "frmFiscalPeriods"), ("period-closing", "frmPeriodClosing")):
            self.assertIn(f'new("{route}", "{form}"', work)
            self.assertIn(f'("{route}", Icons.Material.Outlined.', nav)
        periods, closing_page = read(PERIODS), read(CLOSING)
        self.assertIn('@page "/fiscal-periods"', periods)
        self.assertIn('@page "/period-closing"', closing_page)
        for text in (periods, closing_page):
            self.assertIn("OpenProblemAsync(", text)
            self.assertIn("<PageHeader", text)
            self.assertNotIn("style=", text)
            self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
            self.assertIn("ConfirmDialog.AskAsync(", text)
        for call in ("AddPeriodAsync", "DeleteLastPeriodAsync", "PeriodsAsync", "NextPeriodAsync"):
            self.assertIn("Fiscal." + call + "(", periods)
        for call in ("ClosePeriodAsync", "ReopenPeriodAsync", "CloseYearAsync", "ReopenYearAsync", "YearsAsync", "HistoryAsync"):
            self.assertIn("Fiscal." + call + "(", closing_page)
        api = read("web/src/RetailStore.Web/Api/FiscalApi.cs")
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 10)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 10)
        self.assertIn("FiscalApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        self.assertIn("services.AddScoped<FiscalService>()", read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs"))


if __name__ == "__main__":
    unittest.main()
