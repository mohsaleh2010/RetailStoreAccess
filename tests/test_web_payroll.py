"""Plan 8, batch 8H-2 (docs/105-Web-Payroll.md): the payroll and the salary data of the employees on the web.
  * PayrollService answers with the messages of modPayroll, in their order (CanPayroll, CreatePayroll, RebuildPayroll, PayrollProblem,
    PostPayroll, UnpostPayroll, DeletePayroll, PayPayroll, UndoPayrollPayment, SaveGosiRates);
  * the line amounts follow CalcPayLine and its Python mirror (tools/sim.py Store.payroll_line), the advance installment AddLines;
  * frmEmployeePay is a data screen of the web without add or delete (gen_web.WEB_SCREENS, ScreenSpec.AllowAdd / AllowDelete);
  * the texts of the page are those of the Access screen (tools/forms_payroll.py, modPayroll), the page keeps the questions of the
    screen, and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/PayrollTests.cs), run by tests/test_web.py."""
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

SERVICE = "web/src/RetailStore.Data/Services/PayrollService.cs"
PAGE = "web/src/RetailStore.UI/Pages/Accounting/PayrollPage.razor"
WORK = "web/src/RetailStore.UI/Services/WorkPages.cs"
MODULE = "src/vba/modPayroll.bas"


def payroll(name):
    return proc(read(MODULE), name)


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_the_module(self):
        code = read(MODULE)
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 30)
        for m in messages:
            with self.subTest(m):
                self.assertIn(m, code)

    def test_the_rules_keep_their_order(self):
        code = read(SERVICE)
        steps = ['"PAYROLL"', "لا تملك صلاحية مسير الرواتب.", "لا تملك هذه الصلاحية في شاشة مسير الرواتب."]
        in_order(self, method(code, "private async Task<string> CanPayrollAsync"), steps)
        in_order(self, payroll("CanPayroll"), steps)
        steps = ["يوجد مسير لشهر ", "لا يُنشأ مسير لشهر لم يبدأ.", "لا يوجد موظفون في مسير الرواتب", "ClosedPeriodProblem", '"PAYROLL"',
                 '"DRAFT"', "AddLines", '"PAYROLL_CREATE"']
        in_order(self, method(code, "public async Task<StockResult> CreateAsync"), ["CanPayrollAsync"] + steps)
        in_order(self, payroll("CreatePayroll"), ["CanPayroll"] + steps)
        steps = ["المسير بلا أسطر.", ": المبالغ لا تكون سالبة.", ": خصم الغياب أكبر من الأساسي والسكن.", "AdvanceBalance",
                 ": خصم السلفة أكبر من رصيد سلفه (", ": الخصومات أكبر من الراتب."]
        in_order(self, method(code, "private static async Task<string> PayrollProblemAsync"), steps)
        in_order(self, payroll("PayrollProblem"), steps)
        steps = ["المسير غير موجود أو مرحَّل.", "SaveLineAmounts", "PayrollProblem", "ClosedPeriodProblem", '"POSTED"', '"PAYROLL_POST"']
        in_order(self, method(code, "public async Task<StockResult> PostAsync"), ["CanPayrollAsync"] + steps + ["SyncJournalAsync"])
        in_order(self, payroll("PostPayroll"), ["CanPayroll", "المسير غير موجود أو مرحَّل.", "RecalcPayroll", "PayrollProblem",
                                                "ClosedPeriodProblem", "'POSTED'", '"PAYROLL_POST"', "SyncJournal"])
        steps = ["المسير غير مرحَّل.", "المسير مصروف: ألغِ الصرف أولًا.", "يوجد مسير مرحَّل بعده", "ClosedPeriodProblem"]
        in_order(self, method(code, "public async Task<StockResult> UnpostAsync"), ["CanPayrollAsync"] + steps + ['"DRAFT"', '"PAYROLL_UNPOST"',
                                                                                                         "SyncJournalAsync"])
        in_order(self, payroll("UnpostPayroll"), ["CanPayroll"] + steps + ["'DRAFT'", '"PAYROLL_UNPOST"', "SyncJournal"])
        steps = ["تُحذف المسودة فقط: ألغِ الترحيل أولًا.", '"PAYROLL_DELETE"']
        in_order(self, method(code, "public async Task<StockResult> DeleteAsync"), ["CanPayrollAsync"] + steps)
        in_order(self, payroll("DeletePayroll"), ["CanPayroll"] + steps)
        steps = ["رحّل المسير أولًا، ثم سجّل صرفه.", "المسير مصروف بالفعل.", "اكتب تاريخ الصرف.", "تاريخ الصرف بعد اليوم.",
                 "تاريخ الصرف قبل شهر المسير.", '"BANK"', "اختر البنك.", '"CASHBOX"', "اختر الصندوق.", "CanUseBox", "BoxUseProblem",
                 "CashBoxBalance", "رصيد الصندوق في ", "اختر الصرف من بنك أو صندوق.", "ClosedPeriodProblem", '"PAYROLL_PAY"']
        in_order(self, method(code, "public async Task<StockResult> PayAsync"), ["CanPayrollAsync"] + steps + ["SyncJournalAsync"])
        in_order(self, payroll("PayPayroll"), ["CanPayroll"] + steps + ["SyncJournal"])
        steps = ["المسير غير مصروف.", "PAYROLL_PAYMENT", "الصرف مطابق في تسوية بنكية: ألغِ مطابقته أولًا.", "ClosedPeriodProblem",
                 '"PAYROLL_UNPAY"']
        in_order(self, method(code, "public async Task<StockResult> UndoPayAsync"), ["CanPayrollAsync"] + steps + ["SyncJournalAsync"])
        in_order(self, payroll("UndoPayrollPayment"), ["CanPayroll"] + steps + ["SyncJournal"])
        steps = ["اكتب النسب الثلاث.", "النسبة بين 0% و 100%.", "اكتب الحد الأعلى للأجر الخاضع (0 = بلا حد).", '"GOSI_RATES"']
        in_order(self, method(code, "public async Task<StockResult> SaveGosiRatesAsync"), ["CanPayrollAsync"] + steps)
        in_order(self, payroll("SaveGosiRates"), ["CanPayroll"] + steps)

    def test_the_amounts_follow_the_module_and_the_mirror(self):
        code = method(read(SERVICE), "public static PayAmounts CalcPayLine")
        vba = payroll("CalcPayLine")
        for a, b in (("InsuranceWage(basic, housing, otherAllow, insuredWage, rates.FullWage, rates.MinWage, rates.MaxWage)",
                      "InsuranceWage(Basic, Housing, OtherAllow, InsuredWage, IsEgypt()"),       # docs/116: test_insurance_eg
                     ("basic + housing + otherAllow + overtime + additions - absence - advance - otherDed - ee",
                      "Basic + Housing + OtherAllow + Overtime + Additions - Absence - Advance - OtherDed - GosiEE")):
            self.assertIn(a, code)
            self.assertIn(b, vba)
        self.assertEqual(code.count("MidpointRounding.ToEven"), 2)          # VBA Round, Decimal.quantize in tools/sim.py
        import sim
        self.assertIn("quantize", proc_py(sim.Store.payroll_line))
        lines = method(read(SERVICE), "private static async Task AddLinesAsync")
        in_order(self, lines, ["e.OnPayroll && e.IsActive && e.BasicSalary > 0", "TransportAllowance + e.OtherAllowance", "AdvanceBalanceAsync",
                               "e.AdvanceInstallment > 0 && advance > e.AdvanceInstallment", "advance > room", "advance < 0"])
        in_order(self, payroll("AddLines"), ["OnPayroll <> 0 AND IsActive <> 0 AND BasicSalary > 0", "TransportAllowance",
                                             "AdvanceBalance", "AdvanceInstallment", "advance > room", "advance < 0"])


def proc_py(fn):
    import inspect
    return inspect.getsource(fn)


class ScreensTests(unittest.TestCase):
    def test_employee_pay_is_a_data_screen_without_add_or_delete(self):
        import forms as F
        import gen_web
        self.assertIn(("employee-pay", "frmEmployeePay"), gen_web.WEB_SCREENS)
        screen = next(s for s in F.DATA_SCREENS if s.name == "frmEmployeePay")
        self.assertFalse(screen.allow_add or screen.allow_delete)
        spec = read("web/src/RetailStore.Data/Generated/Screens.g.cs")
        block = spec[spec.index('Name = "frmEmployeePay"'):]
        self.assertIn("AllowAdd = false, AllowDelete = false,", block[:block.index("Fields =")])
        self.assertIn('Links = [new("مسير الرواتب", "frmPayroll"), new("شرائح الضريبة", "frmSalaryTaxBrackets")]', block)
        service = read("web/src/RetailStore.Data/Services/DataScreenService.cs")
        self.assertIn("isNew && !spec.AllowAdd", service)
        self.assertIn("!spec.AllowDelete", service)
        page = read("web/src/RetailStore.UI/Components/DataScreen.razor")
        self.assertIn("allowed && Spec.AllowAdd", page)
        self.assertIn("@if (Spec.AllowDelete)", page)
        api = read("web/src/RetailStore.Web/Api/ApiEndpoints.cs")
        self.assertIn('MapScreen(secured, ScreenSpecs.Employees, "PAYROLL", name: "EmployeePay")', api)
        self.assertIn("if (spec.AllowAdd && !spec.Single)", api)

    def test_the_screen_texts_are_those_of_the_access_screen(self):
        work = read(WORK)
        block = work[work.index("public const string AskRebuildPayroll"):work.index("public static string SubTypeName")]
        code = read(MODULE) + read("tools/forms_payroll.py")
        for m in re.findall(r'"([^"]*[؀-ۿ][^"]*)"', block):
            with self.subTest(m):
                self.assertIn(m, code)
        row = re.search(r'new\("payroll", "frmPayroll", "([^"]+)", "([^"]+)"\)', work)
        self.assertIsNotNone(row)
        self.assertIn('"' + row.group(1) + '"', read("tools/forms_payroll.py"))
        self.assertIn('"' + row.group(2) + '"', read("tools/forms_payroll.py"))


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        for route in ("payroll", "employee-pay"):
            self.assertIn('("' + route + '", Icons.Material.Outlined.', nav)
        text = read(PAGE)
        self.assertIn('@page "/payroll"', text)
        self.assertIn("OpenProblemAsync(", text)
        self.assertNotIn("style=", text)
        self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
        self.assertIn("<PageHeader", text)
        self.assertIn("<DocLifecycle", text)
        for call in ("RunsAsync", "RunAsync", "CreateAsync", "SaveLinesAsync", "RebuildAsync", "PostAsync", "UnpostAsync", "DeleteAsync",
                     "PayAsync", "UndoPayAsync", "SaveGosiRatesAsync", "RatesAsync", "ChoicesAsync"):
            self.assertIn("Payroll." + call + "(", text)
        for name, question, call in (("Rebuild", "AskRebuildPayroll", "RebuildAsync"), ("Post", "AskPostPayroll", "PostAsync"),
                                     ("Unpost", "AskUnpostPayroll", "UnpostAsync"), ("Delete", "AskDeletePayroll", "DeleteAsync"),
                                     ("UndoPay", "AskUndoPayrollPay", "UndoPayAsync")):
            in_order(self, method(text, "private async Task " + name + "()"), ["ConfirmDialog.AskAsync(", question, "Payroll." + call])
        in_order(self, payroll("PayrollPost"), ["AskYesNo(\"ترحيل المسير وإنشاء قيد الرواتب؟\")", "PostPayroll"])
        self.assertIn("CalcPayLine(rates", text)                                # PayrollLineChanged: the service's formula
        print_page = read("web/src/RetailStore.UI/Pages/Accounting/PayrollPrintPage.razor")
        self.assertIn('@page "/payroll/{Id:int}/print"', print_page)
        self.assertIn("<PrintSheet", print_page)
        from reports_aging import PAY_COLS
        for title, _, _, _ in PAY_COLS:
            self.assertIn('L.T("' + title + '")', print_page)
        api = read("web/src/RetailStore.Web/Api/PayrollApi.cs")
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 12)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 12)
        self.assertIn("PayrollApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        self.assertIn("services.AddScoped<PayrollService>()", read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs"))


if __name__ == "__main__":
    unittest.main()
