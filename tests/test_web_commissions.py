"""Plan 8, batch 8E-2 (docs/97-Web-Commissions.md): the commissions of the reps on the web.
  * CommissionService answers with the messages of modSalesReps, in their order (create, rebuild, post, unpost, delete);
  * a commission is paid by a cash voucher of category COMMISSION through TreasuryService.PostCommissionVoucherAsync, which
    checks CommissionVoucherProblem before PostCashVoucher, as SaveCashVoucher does (the cash voucher page takes it too since 8F-1);
  * the page follows template G, its print template P, and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/CommissionTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

from test_currency import proc  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SERVICE = "web/src/RetailStore.Data/Services/CommissionService.cs"
TREASURY = "web/src/RetailStore.Data/Services/TreasuryService.cs"
PAGE = "web/src/RetailStore.UI/Pages/Sales/CommissionsPage.razor"
PRINT = "web/src/RetailStore.UI/Pages/Sales/CommissionPrintPage.razor"


def method(code, name, end="\n    }\n"):
    return code[code.index(name):code.index(end, code.index(name) + len(name))]


def vba(name):
    return proc(read("src/vba/modSalesReps.bas"), name)


class MessagesTests(unittest.TestCase):
    def test_the_service_speaks_as_mod_sales_reps(self):
        text = read("src/vba/modSalesReps.bas")
        messages = arabic_literals(read(SERVICE))
        self.assertGreaterEqual(len(messages), 14)
        for m in messages:
            with self.subTest(message=m):
                self.assertIn(m, text)

    def test_the_page_says_what_frm_commissions_says(self):
        text = read("src/vba/modSalesReps.bas")
        pages = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        for const in ("ChooseMonth", "CommissionRebuilt", "CommissionPosted", "CommissionUnposted"):
            m = re.search(const + r' = "([^"]+)"', pages).group(1)
            self.assertIn('"' + m + '"', text)
        page = read(PAGE)
        for ask in ("إعادة إنشاء أسطر المسير من مبيعات وتحصيلات الشهر؟ تضيع التعديلات المكتوبة فيه.",
                    "ترحيل المسير وإنشاء قيد العمولات؟", "إلغاء ترحيل المسير وحذف قيده؟", "حذف مسودة مسير العمولات؟",
                    "اختر الشهر ثم «إنشاء مسير الشهر».", "لا مبيعات ولا تحصيلات للمندوبين في هذا الشهر."):
            with self.subTest(ask=ask):
                self.assertIn(ask, page)
                self.assertIn(ask, text)


class OrderTests(unittest.TestCase):
    def test_create_follows_create_commission_run(self):
        steps = ["يوجد مسير عمولات لشهر ", "لا يُنشأ مسير لشهر لم يبدأ.", "ClosedPeriodProblem", "\"COMMISSION_RUN\"",
                 "\"COMMISSION_CREATE\""]
        in_order(self, method(read(SERVICE), "public async Task<StockResult> CreateAsync"), ["CanCommissionsAsync"] + steps)
        in_order(self, vba("CreateCommissionRun"), ["CanCommissions"] + steps[:2] + ["ClosedPeriodProblem", "NextNumber(\"COMMISSION_RUN\")",
                                                                                   "\"COMMISSION_CREATE\""])

    def test_post_follows_post_commission_run(self):
        steps = ["المسير غير موجود أو مرحَّل.", "المسير بلا أسطر.", "نسبة العمولة بين 0% و 100%.", "ClosedPeriodProblem",
                 "POSTED", "\"COMMISSION_POST\""]
        in_order(self, method(read(SERVICE), "public async Task<StockResult> PostAsync"), steps + ["SyncJournalAsync"])
        in_order(self, vba("PostCommissionRun"), steps + ["SyncJournal"])

    def test_unpost_and_delete_follow_access(self):
        steps = ["المسير غير مرحَّل.", ": صُرف له جزء من هذه العمولات. ألغِ سند الصرف أولًا.", "ClosedPeriodProblem",
                 "\"COMMISSION_UNPOST\""]
        in_order(self, method(read(SERVICE), "public async Task<StockResult> UnpostAsync"), steps + ["SyncJournalAsync"])
        in_order(self, vba("UnpostCommissionRun"), steps + ["SyncJournal"])
        steps = ["CanCommissions", "تُحذف المسودة فقط: ألغِ الترحيل أولًا.", "\"COMMISSION_DELETE\""]
        in_order(self, method(read(SERVICE), "public async Task<StockResult> DeleteAsync"), steps)
        in_order(self, vba("DeleteCommissionRun"), steps)

    def test_the_voucher_problem_and_its_place(self):
        steps = ["صرف العمولة يكون بسند صرف.", "اختر المندوب.", "المبلغ أكبر من عمولات المندوب المستحقة ("]
        in_order(self, method(read(SERVICE), "public static async Task<string> CommissionVoucherProblemAsync"), steps)
        in_order(self, vba("CommissionVoucherProblem"), steps)
        pay = method(read(TREASURY), "public Task<TreasuryResult> PostCommissionVoucherAsync")
        self.assertIn("PostCashVoucherAsync(user, new CashVoucherRequest(\"OUT\", cashBoxId, null, \"COMMISSION\"", pay)
        save = method(read(TREASURY), "public async Task<TreasuryResult> PostCashVoucherAsync")
        in_order(self, save, ["OpenProblemAsync", "ScreenAction.Add", "CommissionVoucherProblemAsync", "PostVoucherAsync"])
        in_order(self, proc(read("src/vba/modCash.bas"), "SaveCashVoucher"),
                 ["CanScreenAction", "CommissionVoucherProblem", "PostCashVoucher", "SalesRepID"])
        self.assertIn('SalesRepID = category == "COMMISSION" ? v.PartyRefID : null', read(TREASURY))

    def test_the_amounts_are_those_of_calc_commission(self):
        code = method(read(SERVICE), "public static decimal CalcCommission", "\n    }\n")
        self.assertIn("RepService.RoundMoney(baseAmount * rate) + adjustment", code)
        self.assertIn("RoundMoney(CDbl(BaseAmount) * CommissionRate) + Adjustment", vba("CalcCommission"))
        self.assertIn("CommissionService.CalcCommission(", read(PAGE))


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        self.assertIn('new("commissions", "frmCommissions"', read("web/src/RetailStore.UI/Services/WorkPages.cs"))
        self.assertIn('("commissions", Icons.Material.Outlined.', read("web/src/RetailStore.UI/Layout/NavGroups.cs"))
        page, sheet = read(PAGE), read(PRINT)
        self.assertIn('@page "/commissions"', page)
        self.assertIn('@page "/commissions/{Id:int}/print"', sheet)
        self.assertIn("<DocLifecycle", page)
        self.assertIn("<PrintSheet", sheet)
        for text in (page, sheet):
            self.assertIn("OpenProblemAsync(", text)
            self.assertNotIn("style=", text)
            self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
        for caption in ("أعدّه", "راجعه", "اعتمده"):
            self.assertIn(f'L.T("{caption}")', sheet)
            self.assertIn(f'"{caption}"', read("tools/reports_aging.py"))
        api = read("web/src/RetailStore.Web/Api/RepOfficeApi.cs")
        for name in ("ListCommissionRuns", "GetCommissionRun", "CreateCommissionRun", "SaveCommissionLines", "RebuildCommissionRun",
                     "PostCommissionRun", "UnpostCommissionRun", "DeleteCommissionRun", "ListCommissionPayables", "PayCommission"):
            self.assertIn(f'.WithName("{name}")', api)
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), len(re.findall(r"\.WithSummary\(", api)))


if __name__ == "__main__":
    unittest.main()
