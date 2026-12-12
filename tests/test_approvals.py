"""The multi-level approval workflow (modApprovals, frmApprovals, docs/125-Approval-Workflow.md, module 18 of docs/69):
  * the tables ApprovalRules / ApprovalRequests / ApprovalSteps, the permission APPROVALS, the sequence APR-, the screen open to
    every user from the dashboard header, the report; no journal source;
  * the mirror of the rules (tools/approval_reference.py): the levels a request needs, the checks of a level, of a decision and of
    a cancellation, the state after a decision, which request covers a document, the gate;
  * the saved queries on the SQLite mirror: the levels, the requests with the role that waits, the steps, the report;
  * the code: the same checks, order and messages in VBA, C# and Python; the gates of the purchase order, the sale discount and the
    expense voucher, each approval used inside the transaction of its document; the in-Access test;
  * the web: the page /approvals, the service and the API (xUnit: ApprovalTests).
"""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import approval_reference as R
import forms as F
import queries as Q
from access_sqlite import AccessOnSqlite, day
from helpers import VbaModuleChecks
from schema import table
from sim import Store

ROOT = os.path.join(HERE, "..")


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8") as fh:
        return fh.read()


def proc(text, name):
    m = re.search(rf"^(?:Public |Private )?(?:Function|Sub) {name}\(.*?^End (?:Function|Sub)", text, re.M | re.S)
    assert m, name
    return m.group(0)


def cs_method(text, name):
    body = text[text.index(name):]
    return body[:body.index("\n    }\n")]


VBA = read("src", "vba", "modApprovals.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "ApprovalService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "ApprovalsPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "ApprovalApi.cs")
RULES = [dict(DocType="EXPENSE", LevelNo=2, MinAmount=1000, RoleID=1), dict(DocType="EXPENSE", LevelNo=1, MinAmount=100, RoleID=2),
         dict(DocType="EXPENSE", LevelNo=3, MinAmount=0, RoleID=3, IsActive=False), dict(DocType="DISCOUNT", LevelNo=1, MinAmount=0, RoleID=2)]


class MirrorTests(unittest.TestCase):

    def test_levels_needed_by_an_amount(self):
        self.assertEqual(R.levels_for(RULES, "EXPENSE", 50), [])
        self.assertEqual(R.levels_for(RULES, "EXPENSE", 100), [(1, 2)])
        self.assertEqual(R.levels_for(RULES, "EXPENSE", 1500), [(1, 2), (2, 1)])          # in the order of their number
        self.assertEqual(R.levels_for(RULES, "PURCHASE_ORDER", 1500), [])

    def test_the_checks_of_a_level(self):
        self.assertEqual(R.rule_problem(False, "EXPENSE", 1, 0, 2, False), R.MSG_PERMISSION)
        self.assertEqual(R.rule_problem(True, "SALE", 1, 0, 2, False), R.MSG_DOC_TYPE)
        self.assertEqual(R.rule_problem(True, "EXPENSE", 0, 0, 2, False), R.MSG_LEVEL)
        self.assertEqual(R.rule_problem(True, "EXPENSE", 10, 0, 2, False), R.MSG_LEVEL)
        self.assertEqual(R.rule_problem(True, "EXPENSE", 1, -1, 2, False), R.MSG_MIN_AMOUNT)
        self.assertEqual(R.rule_problem(True, "EXPENSE", 1, None, 0, False), R.MSG_ROLE)
        self.assertEqual(R.rule_problem(True, "EXPENSE", 1, 0, 2, True), R.MSG_LEVEL_DUP)
        self.assertEqual(R.rule_problem(True, "PURCHASE_ORDER", 9, 5000, 1, False), "")

    def test_decisions_and_cancellation(self):
        self.assertEqual(R.decide_problem("APPROVED", 5, 6, 2, 2, True, None), R.MSG_NOT_PENDING)
        self.assertEqual(R.decide_problem("PENDING", 5, 5, 2, 2, True, None), R.MSG_OWN)
        self.assertEqual(R.decide_problem("PENDING", 5, 6, 1, 2, True, None), R.MSG_OTHER_ROLE)
        self.assertEqual(R.decide_problem("PENDING", 5, 6, 2, 2, False, " "), R.MSG_REASON)
        self.assertEqual(R.decide_problem("PENDING", 5, 6, 2, 2, False, "السعر مرتفع"), "")
        self.assertEqual(R.after_decision([1, 2], 1, True), ("PENDING", 2))
        self.assertEqual(R.after_decision([1, 2], 2, True), ("APPROVED", 0))
        self.assertEqual(R.after_decision([1, 2], 1, False), ("REJECTED", 0))
        self.assertEqual(R.cancel_problem("USED", 5, 5, True), R.MSG_CANCEL_STATE)
        self.assertEqual(R.cancel_problem("PENDING", 5, 6, False), R.MSG_CANCEL_OWNER)
        self.assertEqual(R.cancel_problem("APPROVED", 5, 6, True), "")

    def test_which_request_covers_a_document(self):
        disc = dict(RequestID=1, DocType="DISCOUNT", Amount=50, DiscountPercent=0.1, RequestedBy=7, CustomerID=None, Status="APPROVED")
        self.assertTrue(R.matches(disc, "DISCOUNT", 7, 40, 0.08, 3))
        self.assertFalse(R.matches(disc, "DISCOUNT", 8, 40, 0.08, 3))                      # another user
        self.assertFalse(R.matches(disc, "DISCOUNT", 7, 60, 0.08, 3))                      # a bigger value
        self.assertFalse(R.matches(disc, "DISCOUNT", 7, 40, 0.12, 3))                      # a bigger rate
        self.assertFalse(R.matches(dict(disc, CustomerID=4), "DISCOUNT", 7, 40, 0.08, 3))  # another customer
        po = dict(RequestID=2, DocType="PURCHASE_ORDER", Amount=900, DocID=12, RequestedBy=7, Status="APPROVED")
        self.assertTrue(R.matches(po, "PURCHASE_ORDER", 9, 900, doc_id=12))                # any user, the same order
        self.assertFalse(R.matches(po, "PURCHASE_ORDER", 9, 900.01, doc_id=12))
        exp = dict(RequestID=3, DocType="EXPENSE", Amount=1500, ExpenseTypeID=2, RequestedBy=7, Status="PENDING")
        self.assertFalse(R.matches(exp, "EXPENSE", 7, 1500, expense_type=3))
        self.assertEqual(R.gate(RULES, [exp], "EXPENSE", 7, 50, expense_type=2), ("", None))
        self.assertEqual(R.gate(RULES, [exp], "EXPENSE", 7, 1500, expense_type=2), ("WAIT", exp))
        self.assertEqual(R.gate(RULES, [exp], "EXPENSE", 7, 1500, expense_type=3), ("SEND", [(1, 2), (2, 1)]))
        approved = dict(exp, RequestID=4, Status="APPROVED")
        self.assertEqual(R.gate(RULES, [exp, approved], "EXPENSE", 7, 1500, expense_type=2), ("", approved))
        self.assertEqual(R.sent_message("APR-000001"), "يحتاج هذا اعتمادًا: أُرسل طلب الاعتماد APR-000001؛ أعد المحاولة بعد اعتماده.")
        self.assertEqual(R.wait_message("APR-000001"), "طلب الاعتماد APR-000001 بانتظار القرار؛ أعد المحاولة بعد اعتماده.")


class QueryTests(unittest.TestCase):
    """Two levels of expense, a request approved at level 1 and waiting for level 2, a discount request used."""

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        s = Store(self.c, now=day(0, 9))
        self.emp = s.insert("Employees", EmployeeName="صاحب الطلب", Username="apr_test", RoleID=3, IsActive=1)
        s.insert("ApprovalRules", DocType="EXPENSE", LevelNo=1, MinAmount=100, RoleID=2, IsActive=1)
        s.insert("ApprovalRules", DocType="EXPENSE", LevelNo=2, MinAmount=1000, RoleID=1, IsActive=1)
        self.r1 = s.insert("ApprovalRequests", RequestNumber="APR-000001", DocType="EXPENSE", Amount=1500, DiscountPercent=0,
                           Status="PENDING", CurrentLevel=2, LevelCount=2, RequestedBy=self.emp, RequestedAt=day(1, 10))
        s.insert("ApprovalSteps", RequestID=self.r1, LevelNo=1, RoleID=2, Decision="APPROVED", DecidedBy=1, DecidedAt=day(1, 11),
                 Comment="موافق")
        s.insert("ApprovalSteps", RequestID=self.r1, LevelNo=2, RoleID=1, Decision="PENDING")
        self.r2 = s.insert("ApprovalRequests", RequestNumber="APR-000002", DocType="DISCOUNT", Amount=40, DiscountPercent=0.1,
                           Status="USED", CurrentLevel=0, LevelCount=1, RequestedBy=self.emp, RequestedAt=day(2, 10),
                           UsedDocNumber="INV-000009")
        s.insert("ApprovalSteps", RequestID=self.r2, LevelNo=1, RoleID=2, Decision="APPROVED", DecidedBy=1)

    def test_the_levels(self):
        rows = self.c.execute("SELECT DocTypeName, LevelNo, MinAmount, RoleName FROM ApprovalRuleQuery").fetchall()
        self.assertEqual(rows, [("مصروف", 1, 100, "مدير"), ("مصروف", 2, 1000, "مدير النظام")])

    def test_requests_with_the_role_that_waits(self):
        rows = self.c.execute("SELECT RequestNumber, DocTypeName, StatusName, RequesterName, WaitingRoleID, WaitingRoleName "
                              "FROM ApprovalListQuery ORDER BY RequestID").fetchall()
        self.assertEqual(rows, [("APR-000001", "مصروف", "معلّق", "صاحب الطلب", 1, "مدير النظام"),
                                ("APR-000002", "خصم", "مستعمل", "صاحب الطلب", None, None)])

    def test_the_steps(self):
        rows = self.c.execute("SELECT LevelNo, RoleName, DecisionName, DeciderName, Comment FROM ApprovalStepQuery WHERE RequestID = ?",
                              (self.r1,)).fetchall()
        self.assertEqual([r[:3] for r in rows], [(1, "مدير", "معتمد"), (2, "مدير النظام", "معلّق")])
        self.assertEqual((rows[0][4], rows[1][3]), ("موافق", None))

    def test_the_report(self):
        self.db.params.update({"PeriodStart": day(1), "PeriodEnd": day(0)})
        rows = self.c.execute("SELECT RequestNumber, WaitingRoleName FROM ApprovalReportQuery").fetchall()
        self.assertEqual(rows, [("APR-000001", "مدير النظام")])


class SchemaAndScreenTests(unittest.TestCase):

    def test_tables_permission_screen_and_report(self):
        self.assertIn("UX_DocType_LevelNo", {i.name for i in table("ApprovalRules").indexes})
        self.assertIn("UX_RequestID_LevelNo", {i.name for i in table("ApprovalSteps").indexes})
        fields = {f.name: f for f in table("ApprovalRequests").fields}
        self.assertIsNone(fields["RequestedBy"].fk)                                   # the 32 indexes of Employees
        self.assertIsNone(fields["CustomerID"].fk)
        self.assertEqual({f.name: f for f in table("ApprovalSteps").fields}["RequestID"].fk, "ApprovalRequests.RequestID")
        self.assertIn("APPROVAL", [r[0] for r in table("Sequences").seed_rows])
        self.assertIn("APPROVALS", [r[0] for r in table("Permissions").seed_rows])
        self.assertNotIn((2, "APPROVALS"), table("RolePermissions").seed_rows)       # the administrator sets the levels
        self.assertEqual(F.SCREEN_PERMISSIONS["frmApprovals"], "")                   # every user: his requests and decisions
        main = {m.name: m for m in F.all_forms()}["frmMain"]
        self.assertIn("btnApprovals", {c.name for c in main.controls})
        self.assertEqual({r.key: r.query for r in F.REPORTS}["APPROVAL_REQUESTS"], "ApprovalReportQuery")
        self.assertFalse([q for q in Q.JOURNAL_SOURCE_QUERIES if "Approval" in q])


class CodeTests(unittest.TestCase):
    ALL = R.RULE_MESSAGES + R.DECIDE_MESSAGES + R.CANCEL_MESSAGES + [R.MSG_SENT_A, R.MSG_SENT_B, R.MSG_WAIT_A, R.MSG_WAIT_B]

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in set(self.ALL) | {"طلب الاعتماد لم يعد معتمدًا."}:
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)

    def test_same_order_of_the_checks(self):
        for vba, cs, messages in (("ApprovalRuleProblem", "Task<string> RuleProblemAsync", R.RULE_MESSAGES),
                                  ("DecideProblem", "Task<string> DecideProblemAsync", R.DECIDE_MESSAGES),
                                  ("CancelProblem", "Task<string> CancelProblemAsync", R.CANCEL_MESSAGES)):
            for body, name in ((proc(VBA, vba), vba), (cs_method(SERVICE, cs), cs)):
                at = [body.index(m) for m in messages]
                self.assertEqual(at, sorted(at), name)

    def test_the_gates_and_their_use_inside_the_transaction(self):
        po = proc(read("src", "vba", "modPurchaseOrders.bas"), "ApprovePurchaseOrder")
        self.assertIn('ApprovalGate("PURCHASE_ORDER", total', po)
        self.assertLess(po.index("ws.BeginTrans"), po.index("MarkApprovalUsed"))
        self.assertLess(po.index("MarkApprovalUsed"), po.index("ws.CommitTrans"))
        cash = proc(read("src", "vba", "modCash.bas"), "PostCashVoucher")
        self.assertLess(cash.index("CashBoxBalance(BoxID)"), cash.index('ApprovalGate("EXPENSE"'))
        self.assertLess(cash.index("ws.BeginTrans"), cash.index("MarkApprovalUsed"))
        self.assertLess(cash.index("MarkApprovalUsed"), cash.index("ws.CommitTrans"))
        sales = read("src", "vba", "modSales.bas")
        self.assertIn('ApprovalGate("DISCOUNT"', proc(sales, "CheckDiscountAllowed"))
        sale = proc(sales, "PostSaleFromCart")
        self.assertLess(sale.index("m_discountApproval = 0"), sale.index("CheckDiscountAllowed("))
        self.assertLess(sale.index("ws.BeginTrans"), sale.index("MarkApprovalUsed db, m_discountApproval, invNo"))
        self.assertLess(sale.index("MarkApprovalUsed db, m_discountApproval, invNo"), sale.index("ws.CommitTrans"))
        for path, gate in ((("Services", "SalesService.cs"), 'GateAsync(db, user, "DISCOUNT"'),
                           (("Services", "TreasuryService.cs"), 'GateAsync(db, user, "EXPENSE"'),
                           (("Services", "PurchaseOrderService.cs"), 'GateAsync(db, user, "PURCHASE_ORDER"')):
            code = read("web", "src", "RetailStore.Data", *path)
            self.assertIn(gate, code, path)
            self.assertLess(code.index("BeginTransactionAsync", code.index(gate)), code.index("ApprovalService.MarkUsedAsync"), path)
        self.assertIn('NextNumber("APPROVAL")', VBA)
        self.assertIn('NextNumberAsync(db, "APPROVAL")', SERVICE)
        self.assertIn('AuditDeleted "APPROVAL_RULE_DELETE"', proc(VBA, "DeleteApprovalRule"))
        self.assertIn('AuditEdited "APPROVAL_CANCEL"', proc(VBA, "CancelApproval"))

    def test_the_alert_after_login_and_the_in_access_test(self):
        self.assertIn("ApprovalAlert", read("src", "vba", "modScreens.bas"))
        self.assertIn('TempVars.Remove "ApprovalAlertShown"', read("src", "vba", "modSecurityScreens.bas"))
        self.assertIn('"TestApprovals"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestApprovals"))


class WebTests(unittest.TestCase):

    def test_page_and_api(self):
        self.assertIn('@page "/approvals"', PAGE)
        self.assertIn("Approvals.OpenProblemAsync(EmployeeId)", PAGE)
        self.assertIn("ConfirmDialog.AskAsync", PAGE)
        for op in ("ApprovalRequests", "ApprovalSteps", "ApproveRequest", "RejectRequest", "CancelRequest", "ApprovalRules",
                   "AddApprovalRule", "ChangeApprovalRule", "DeleteApprovalRule"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count('.Needs("APPROVALS"'), 4)                          # only the levels
        pages = read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs")
        self.assertIn('"approvals", "frmApprovals"', pages)


class Static_modApprovals(VbaModuleChecks, unittest.TestCase):
    module_name = "modApprovals"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
