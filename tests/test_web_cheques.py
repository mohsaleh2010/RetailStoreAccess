"""Plan 8, batch 8F-1 (docs/98-Web-Cheques.md): cheques, transfers in transit and the advance / commission vouchers on the web.
  * ChequeService answers with the messages of modCheque, in their order (ChequeProblem, PostCheque, SetChequeStatus,
    UndoChequeStatus, DeleteCheque);
  * TreasuryService.PostCashVoucherAsync = SaveCashVoucher: AdvanceEmployeeProblem and CommissionVoucherProblem before
    PostCashVoucher, the voucher keeps the employee of an advance (AdvanceEmployeeID) and the rep of a commission;
    AdvanceBalanceAsync reads every branch of qryAdvanceMoves;
  * the pages /cheques (template B) and /cash-transfers (template C) and the API name every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/ChequeTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

from test_currency import proc  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SERVICE = "web/src/RetailStore.Data/Services/ChequeService.cs"
TREASURY = "web/src/RetailStore.Data/Services/TreasuryService.cs"
PAGE = "web/src/RetailStore.UI/Pages/Treasury/ChequesPage.razor"
TRANSFERS = "web/src/RetailStore.UI/Pages/Treasury/CashTransfersPage.razor"
VOUCHERS = "web/src/RetailStore.UI/Pages/Treasury/CashVouchersPage.razor"


def method(code, name, end="\n    }\n"):
    return code[code.index(name):code.index(end, code.index(name) + len(name))]


def vba(name):
    return proc(read("src/vba/modCheque.bas"), name)


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_mod_cheque(self):
        code = read("src/vba/modCheque.bas")
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 25)
        for m in messages:
            with self.subTest(m):
                self.assertIn(m, code)

    def test_the_cheque_problem_and_the_posting_keep_their_order(self):
        steps = ["اختر نوع الشيك: وارد أو صادر.", "اختر العميل.", "لا يُسجَّل شيك على العميل النقدي.", "اكتب رقم الشيك.",
                 "المبلغ يجب أن يكون أكبر من صفر.", " وتاريخ الاستحقاق.", " بعد اليوم.", "تاريخ الاستحقاق قبل تاريخ ",
                 "اختر البنك المسحوب عليه الشيك.", "البنك غير نشط.", "هذا الشيك مسجل من قبل لنفس العميل.", "ClosedPeriodProblem"]
        in_order(self, method(read(SERVICE), "public static async Task<string> ChequeProblemAsync"), steps)
        in_order(self, vba("ChequeProblem"), steps)
        post = method(read(SERVICE), "public async Task<StockResult> PostAsync")
        in_order(self, post, ["ScreenAction.Add", "ChequeProblemAsync", "BeginTransactionAsync", '"CHEQUE"', "MoveBalanceAsync",
                              "CommitAsync", '"CHEQUE_" + c.Direction', "SyncJournalAsync"])
        in_order(self, vba("PostCheque"), ['CanCheques("ADD")', "ChequeProblem", "BeginTrans", 'NextNumber("CHEQUE")', "MoveBalance",
                                           "CommitTrans", '"CHEQUE_" & Direction', "SyncJournal"])
        self.assertIn("-c.Amount);", post)

    def test_the_status_undo_and_delete_keep_their_order(self):
        code = read(SERVICE)
        steps = ["ScreenAction.Edit", "اختر الشيك.", "الشيك ليس تحت التحصيل.", "اكتب تاريخ ", "التاريخ بعد اليوم.",
                 "التاريخ قبل تاريخ الشيك.", ": لا يُحصَّل قبل استحقاقه.", "اختر البنك.", "البنك غير نشط.", "ClosedPeriodProblem",
                 'MoveBalanceAsync', '"CHEQUE_" + newStatus', "SyncJournalAsync"]
        in_order(self, method(code, "public async Task<StockResult> SetStatusAsync"), steps)
        in_order(self, vba("SetChequeStatus"), ['CanCheques("EDIT")'] + steps[1:-3] + ['"BOUNCED" Then MoveBalance',
                                                                                     '"CHEQUE_" & NewStatus', "SyncJournal"])
        steps = ["الشيك تحت التحصيل.", "CHEQUE_STATUS", "حركة الشيك مطابقة في تسوية بنكية: ألغِ مطابقتها أولًا.",
                 "ClosedPeriodProblem", "MoveBalance", '"CHEQUE_UNDO"']
        in_order(self, method(code, "public async Task<StockResult> UndoStatusAsync"), steps)
        in_order(self, vba("UndoChequeStatus"), steps)
        steps = ["الشيك غير موجود.", "يُحذف الشيك تحت التحصيل فقط: ألغِ تحصيله أو ارتداده أولًا.", "ClosedPeriodProblem",
                 "MoveBalance", '"CHEQUE_DELETE"']
        in_order(self, method(code, "public async Task<StockResult> DeleteAsync"), steps)
        in_order(self, vba("DeleteCheque"), steps)

    def test_the_permission_messages_are_those_of_can_cheques(self):
        code = method(read(SERVICE), "private async Task<string> CanChequesAsync")
        for m in ('"CHEQUES"', "لا تملك صلاحية الشيكات.", "تسجيل الشيكات", "تحصيل الشيكات وارتدادها", "حذف الشيكات"):
            self.assertIn(m, code)
            self.assertIn(m, proc(read("src/vba/modCheque.bas"), "CanCheques"))


class VoucherTests(unittest.TestCase):
    def test_the_voucher_follows_save_cash_voucher(self):
        save = method(read(TREASURY), "public async Task<TreasuryResult> PostCashVoucherAsync")
        steps = ["AdvanceEmployeeProblem", "CommissionVoucherProblem", "PostCashVoucher"]
        in_order(self, save, ["AdvanceEmployeeProblemAsync", "CommissionVoucherProblemAsync", "PostVoucherAsync"])
        in_order(self, proc(read("src/vba/modCash.bas"), "SaveCashVoucher"), steps)
        code = read(TREASURY)
        self.assertIn('AdvanceEmployeeID = category == "ADVANCE" ? v.PartyRefID : null', code)
        problem = method(code, "public static async Task<string> AdvanceEmployeeProblemAsync")
        for m in ("اختر الموظف صاحب السلفة.", "المبلغ أكبر من رصيد سلف الموظف ("):
            self.assertIn(m, problem)
            self.assertIn(m, proc(read("src/vba/modPayroll.bas"), "AdvanceEmployeeProblem"))

    def test_the_categories_are_those_of_mod_cash(self):
        cash = read("src/vba/modCash.bas")
        pages = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        for key, caption in (("ADVANCE", "سداد سلفة موظف"), ("ADVANCE", "سلفة موظف"), ("COMMISSION", "صرف عمولة مندوب")):
            self.assertIn(f"{key};{caption}", cash)
            self.assertIn(f'("{key}", "{caption}")', pages)
        self.assertIn('InCategories = ["OTHER", "OWNER", "ADVANCE"]', read(TREASURY))
        self.assertIn('OutCategories = ["EXPENSE", "OWNER", "ADVANCE", "COMMISSION", "OTHER"]', read(TREASURY))

    def test_the_advance_balance_reads_every_branch_of_qry_advance_moves(self):
        import queries as Q
        sql = next(q for q in Q.QUERIES if q.name == "qryAdvanceMoves").sql
        for table in ("CashVouchers", "PayrollLines", "RepDays"):
            self.assertIn(table, sql)
        code = method(read(TREASURY), "public static async Task<decimal> AdvanceBalanceAsync")
        for part in ("db.CashVouchers", '"ADVANCE"', "db.PayrollLines", '"POSTED"', "AdvanceDeduction", "db.RepDays", '"SETTLED"',
                     "GoodsShortage"):
            self.assertIn(part, code)


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        work = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        for route, form in (("cheques", "frmCheques"), ("cash-transfers", "frmCashTransfers")):
            self.assertIn(f'new("{route}", "{form}"', work)
            self.assertIn(f'("{route}", Icons.Material.Outlined.', nav)
        page, transfers, vouchers = read(PAGE), read(TRANSFERS), read(VOUCHERS)
        self.assertIn('@page "/cheques"', page)
        self.assertIn('@page "/cash-transfers"', transfers)
        self.assertIn('"frmCashTransfers"', transfers)
        self.assertIn("ChequeService.Form", page)
        for text in (page, transfers, vouchers):
            self.assertIn("OpenProblemAsync(", text)
            self.assertIn("<PageHeader", text)
            self.assertNotIn("style=", text)
            self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
        for call in ("PostAsync", "SetStatusAsync", "UndoStatusAsync", "DeleteAsync", "ListAsync", "TotalsAsync"):
            self.assertIn("Cheques." + call + "(", page)
        self.assertIn('L.T("الموظف صاحب السلفة")', vouchers)
        self.assertIn("partyRefId", vouchers)
        api = read("web/src/RetailStore.Web/Api/TreasuryApi.cs")
        api = api[api.index("// ------------------------------------------------------------------ cheques"):api.index("// ------------------------------------------------------------------ banks")]
        for name in ("ListCheques", "ChequeTotals", "PostCheque", "SetChequeStatus", "UndoChequeStatus", "DeleteCheque"):
            self.assertIn(f'.WithName("{name}")', api)
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 6)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 6)
        self.assertIn("services.AddScoped<ChequeService>()", read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs"))


if __name__ == "__main__":
    unittest.main()
