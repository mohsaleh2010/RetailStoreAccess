"""Plan 8, batch 8G-4 (docs/103-Web-Budget.md): the budget on the web.
  * BudgetService answers with the messages of modBudget, in their order (CanBudget, BudgetAccountProblem, BudgetLineProblem,
    CreateBudget, SpreadAnnual, FillFromActual, ComparePeriodOK);
  * the months and the texts of the page are those of frmBudget (tools/forms_budget.py, modBudget);
  * the page /budget keeps the questions of the Access screen, and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/BudgetTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms_budget  # noqa: E402
from test_currency import proc  # noqa: E402
from test_web_cheques import method  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SERVICE = "web/src/RetailStore.Data/Services/BudgetService.cs"
PAGE = "web/src/RetailStore.UI/Pages/Accounting/BudgetPage.razor"
WORK = "web/src/RetailStore.UI/Services/WorkPages.cs"
MODULE = "src/vba/modBudget.bas"


def budget(name):
    return proc(read(MODULE), name)


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_the_module(self):
        code = read(MODULE)
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 12)
        for m in messages:
            if m == "السجل غير موجود.":            # the record deleted meanwhile (DataScreenService)
                continue
            with self.subTest(m):
                self.assertIn(m, code)

    def test_the_rules_keep_their_order(self):
        code = read(SERVICE)
        in_order(self, method(code, "public async Task<string> CanBudgetAsync"), ['"BUDGET"', "لا تملك صلاحية الموازنة.",
                                                                                 "لا تملك هذه الصلاحية في شاشة الموازنة."])
        in_order(self, budget("CanBudget"), ['"BUDGET"', "لا تملك صلاحية الموازنة.", "لا تملك هذه الصلاحية في شاشة الموازنة."])
        steps = ["اختر الحساب.", "REVENUE", "الموازنة لحسابات الإيرادات والمصروفات فقط."]
        in_order(self, method(code, "public static async Task<string> AccountProblemAsync"), steps)
        in_order(self, budget("BudgetAccountProblem"), steps)
        steps = ["اكتب السنة.", "توجد موازنة لسنة ", '"BUDGET_CREATE"']
        in_order(self, method(code, "public async Task<(string Message, int BudgetID)> CreateAsync"),
                 ["CanBudgetAsync"] + steps[:2] + ["DefaultName(budgetYear)"] + steps[2:])
        in_order(self, budget("CreateBudget"), ["CanBudget"] + steps[:2] + ['"موازنة " & BudgetYear'] + steps[2:])
        self.assertIn('"موازنة " + N(budgetYear)', method(code, "public static string DefaultName"))
        in_order(self, method(code, "public async Task<string> SaveLineAsync"),
                 ["LineProblemAsync", "مبالغ الموازنة لا تكون سالبة.", "CanBudgetAsync", '"BudgetLines"'])
        in_order(self, budget("BudgetLineCheck"), ["BudgetLineProblem", "مبالغ الموازنة لا تكون سالبة.", "CanBudget"])
        steps = ["المبلغ لا يكون سالبًا.", "/ 12", "اختر سطرًا من الموازنة."]
        in_order(self, method(code, "public async Task<string> SpreadAnnualAsync"), ["CanBudgetAsync"] + steps)
        in_order(self, budget("SpreadAnnual"), ["CanBudget"] + steps)
        in_order(self, method(code, "public async Task<string> FillFromActualAsync"),
                 ["CanBudgetAsync", "ActualOfMonthAsync", "< 0", '"BUDGET_FILL"'])
        in_order(self, budget("FillFromActual"), ["CanBudget", "ActualOfMonth", "< 0", '"BUDGET_FILL"'])
        steps = ["اكتب الفترة.", "نهاية الفترة قبل بدايتها.", "المقارنة داخل سنة واحدة (موازنة السنة)."]
        in_order(self, method(code, "public static string PeriodProblem"), steps)
        in_order(self, budget("ComparePeriodOK"), steps)
        for part in ("YEAR_CLOSE", "Level1Code", "Level5Code"):
            self.assertIn(part, method(code, "public static async Task<decimal> ActualOfMonthAsync"))
            self.assertIn(part.replace("Level1Code", "Level").replace("Level5Code", "Level"), budget("ActualOfMonth"))
        self.assertIn('"BudgetVsActualQuery"', code)
        self.assertIn('"BUDGET_DELETE"', method(code, "public async Task<string> DeleteAsync"))
        self.assertIn('"BUDGET_DELETE"', budget("DeleteBudget"))

    def test_the_screen_texts_are_those_of_the_access_screen(self):
        work = read(WORK)
        block = work[work.index("public const string CreateBudgetFirst"):work.index("public static readonly string[] MonthNames")]
        code = read(MODULE) + read("tools/forms_budget.py")
        for m in re.findall(r'"([^"]*[؀-ۿ][^"]*)"', block):
            with self.subTest(m):
                self.assertIn(m, code)
        months = work[work.index("MonthNames"):]
        months = re.findall(r'"([^"]+)"', months[:months.index("];")])
        self.assertEqual(months, forms_budget.MONTHS)


class PagesTests(unittest.TestCase):
    def test_page_and_api(self):
        work = read(WORK)
        self.assertIn('new("budget", "frmBudget"', work)
        self.assertIn('("budget", Icons.Material.Outlined.', read("web/src/RetailStore.UI/Layout/NavGroups.cs"))
        page = read(PAGE)
        self.assertIn('@page "/budget"', page)
        self.assertIn("OpenProblemAsync(", page)
        self.assertNotIn("style=", page)
        self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", page))
        self.assertIn("<PageHeader", page)
        self.assertIn("ConfirmDialog.AskAsync(", page)
        for call in ("LoadAsync", "BudgetsAsync", "DefaultBudgetAsync", "ShowAsync", "CreateAsync", "AddAllAccountsAsync", "FillFromActualAsync",
                     "DeleteAsync", "SaveLineAsync", "DeleteLineAsync", "SpreadAnnualAsync", "CompareAsync"):
            self.assertIn("Budget." + call + "(", page)
        in_order(self, method(page, "private async Task Create()"), ["Budget.CreateAsync", "Budget.AddAllAccountsAsync", "BudgetCreated"])
        in_order(self, budget("BudgetCreate"), ["CreateBudget", "AddAllAccounts", "أُنشئت الموازنة"])
        in_order(self, method(page, "private async Task Fill()"), ["FillYearMissing", "AskFillBudget", "Budget.FillFromActualAsync"])
        in_order(self, budget("BudgetFill"), ["اكتب السنة التي يُنسخ فعليها.", "ملء كل أشهر الموازنة", "FillFromActual"])
        api = read("web/src/RetailStore.Web/Api/BudgetApi.cs")
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 11)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 11)
        self.assertIn("BudgetApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        self.assertIn("services.AddScoped<BudgetService>()", read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs"))


if __name__ == "__main__":
    unittest.main()
