"""Instalment sales (modInstallments, frmInstallments, docs/115-Installment-Sales.md, module 12 of docs/69):
  * the tables InstallmentPlans / InstallmentLines, the permission INSTALLMENTS and the screen;
  * the mirror of the rules (tools/installment_reference.py): the amounts (the last takes the rest), the due dates
    (VBA DateAdd "m"), the paid part paying the instalments in their order;
  * the saved queries on the SQLite mirror: a plan, a linked payment and a return give the paid part, what is left,
    the late instalments and the status of the plan as the mirror;
  * the code: the same checks, order and messages in VBA, C# and Python; the plan moves the invoice due date and its
    delete puts it back with the audit; collecting = PostCustomerPayment + AllocatePayment; the alert of the dashboard;
  * the web: the page /installments, the service and the API (xUnit: InstallmentTests).
"""
import os
import re
import sys
import unittest
from datetime import date, timedelta
from decimal import Decimal as D

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms as F
import installment_reference as R
import master_en
import queries as Q
from access_sqlite import AccessOnSqlite, TODAY, day
from helpers import VbaModuleChecks
from schema import SCREEN_LIST, table
from sim import Store

ROOT = os.path.join(HERE, "..")


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8") as fh:
        return fh.read()


def proc(text, name):
    m = re.search(rf"^(?:Public |Private )?(?:Function|Sub) {name}\(.*?^End (?:Function|Sub)", text, re.M | re.S)
    assert m, name
    return m.group(0)


VBA = read("src", "vba", "modInstallments.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "InstallmentService.cs")
DOMAIN = read("web", "src", "RetailStore.Domain", "Sales", "InstallmentSchedule.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "Accounting", "InstallmentsPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "InstallmentsApi.cs")


class MirrorTests(unittest.TestCase):

    def test_amounts_the_last_takes_the_rest(self):
        self.assertEqual(R.amounts(D(900), 3), [D(300)] * 3)
        self.assertEqual(R.amounts(D(1000), 3), [D("333.33"), D("333.33"), D("333.34")])
        for financed, count, *_ in R.CASES:
            self.assertEqual(sum(R.amounts(financed, count)), financed)

    def test_due_dates_as_vba_dateadd(self):
        self.assertEqual(R.add_months(date(2026, 1, 31), 1), date(2026, 2, 28))
        self.assertEqual(R.add_months(date(2026, 1, 31), 2), date(2026, 3, 31))       # always from the first date
        self.assertEqual(R.add_months(date(2024, 2, 29), 12), date(2025, 2, 28))

    def test_paid_part_pays_in_order(self):
        self.assertEqual(R.paid_parts([D(300)] * 3, D(400)), [(D(300), D(0)), (D(100), D(200)), (D(0), D(300))])
        self.assertEqual(R.plan_paid(D(500), D(300), D(300)), D(500))
        self.assertTrue(R.late(date(2026, 1, 1), D(1), date(2026, 1, 2)))
        self.assertFalse(R.late(date(2026, 1, 2), D(1), date(2026, 1, 2)))     # due today is not late


class QueryTests(unittest.TestCase):
    """A plan of 3 on a credit invoice of 900 (first instalment 10 days ago, then monthly), 400 linked to it."""

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        self.s = Store(self.c, now=day(0, 9))
        cust = self.db.ids["C2"]
        no = self.s.next_number("SALES_INVOICE")
        self.inv = self.s.insert("SalesInvoices", InvoiceNumber=no, InvoiceDate=day(30, 10), CustomerID=cust, EmployeeID=1,
                                 PaymentType="CREDIT", PaymentMethodID=1, SubTotal=900, Discount=0, TaxableAmount=900, Tax=0,
                                 TotalAmount=900, PaidAmount=0, RemainingAmount=900, AmountTendered=0, ChangeDue=0)
        first = TODAY - timedelta(days=10)
        self.plan = self.s.insert("InstallmentPlans", SalesInvoiceID=self.inv, CustomerID=cust, PlanDate=day(0),
                                  FinancedAmount=900, InstallmentCount=3, FirstDueDate=first.isoformat() + " 00:00:00",
                                  IntervalMonths=1, EmployeeID=1)
        self.lines = R.schedule(D(900), 3, first, 1)
        for no_, due, amount in self.lines:
            self.s.insert("InstallmentLines", PlanID=self.plan, InstallmentNo=no_, DueDate=due.isoformat() + " 00:00:00",
                          Amount=float(amount))
        self.s.customer_payment(cust, 400)
        pay = self.c.execute("SELECT Max(PaymentID) FROM CustomerPayments").fetchone()[0]
        self.s.insert("CustomerAllocations", PaymentID=pay, SalesInvoiceID=self.inv, Amount=400, EmployeeID=1)

    def test_status_of_each_instalment_is_the_mirror(self):
        rows = self.c.execute("SELECT InstallmentNo, PaidPart, LeftPart FROM qryInstallmentStatus WHERE PlanID = ? "
                              "ORDER BY InstallmentNo", (self.plan,)).fetchall()
        want = R.paid_parts([a for _, _, a in self.lines], D(400))
        self.assertEqual([(n, D(str(p)), D(str(l))) for n, p, l in rows],
                         [(i + 1, p, l) for i, (p, l) in enumerate(want)])

    def test_the_plan_its_late_part_and_its_status(self):
        paid, left, late_amount, late_count, status = self.c.execute(
            "SELECT PaidAmount, LeftAmount, LateAmount, LateCount, StatusName FROM InstallmentPlanQuery WHERE PlanID = ?",
            (self.plan,)).fetchone()
        self.assertEqual((paid, left, late_amount, late_count, status), (400, 500, 0, 0, "جارٍ"))   # the first is paid
        # nothing linked: the first instalment is late
        self.c.execute("DELETE FROM CustomerAllocations WHERE SalesInvoiceID = ?", (self.inv,))
        row = self.c.execute("SELECT LateAmount, LateCount, StatusName FROM InstallmentPlanQuery WHERE PlanID = ?",
                             (self.plan,)).fetchone()
        self.assertEqual(row, (300, 1, "متأخر"))
        late = self.c.execute("SELECT InstallmentNo, DaysLate FROM InstallmentLateQuery").fetchall()
        self.assertEqual(late, [(1, 10)])
        left = self.c.execute("SELECT Count(*) FROM InstallmentScheduleQuery").fetchone()[0]
        self.assertEqual(left, 3)

    def test_a_return_counts_as_paid_never_above_the_plan(self):
        self.s.insert("SalesReturns", ReturnNumber="TEST-R", SalesInvoiceID=self.inv, CustomerID=self.db.ids["C2"],
                      ReturnDate=day(0), EmployeeID=1, Reason="TEST", RefundType="CREDIT", SubTotal=800, Discount=0,
                      TaxableAmount=800, Tax=0, TotalAmount=800, RefundedAmount=0, InvoiceSubType="0200000",
                      InvoiceTypeCode="381", ZatcaStatus="NONE", WarehouseID=1)
        paid, status = self.c.execute("SELECT PaidAmount, StatusName FROM InstallmentPlanQuery WHERE PlanID = ?",
                                      (self.plan,)).fetchone()
        self.assertEqual((paid, status), (900, "مكتمل"))


class SchemaAndScreenTests(unittest.TestCase):

    def test_tables(self):
        plan = {f.name: f for f in table("InstallmentPlans").fields}
        self.assertEqual(plan["SalesInvoiceID"].fk, "SalesInvoices.SalesInvoiceID")
        self.assertIn("Between 1 And 120", plan["InstallmentCount"].rule)
        self.assertIn("Between 1 And 12", plan["IntervalMonths"].rule)
        self.assertTrue(any(ix.unique and ix.fields == ["SalesInvoiceID"] for ix in table("InstallmentPlans").indexes))
        lines = {f.name: f for f in table("InstallmentLines").fields}
        self.assertEqual(lines["PlanID"].fk, "InstallmentPlans.PlanID")

    def test_screen_permission_hub_and_reports(self):
        self.assertIn(("frmInstallments", "البيع بالتقسيط", "العملاء", "INSTALLMENTS", True, False, True), SCREEN_LIST)
        self.assertEqual(F.SCREEN_PERMISSIONS["frmInstallments"], "INSTALLMENTS")
        self.assertIn("INSTALLMENTS", master_en.PERMISSION_NAMES if hasattr(master_en, "PERMISSION_NAMES") else
                      read("tools", "master_en.py"))
        hub = {m.name: m for m in F.all_forms()}["frmAccounting"]
        self.assertIn("frmInstallments", {c.props.get("Tag") for c in hub.controls})
        keys = {r.key: r.query for r in F.REPORTS}
        self.assertEqual((keys["INSTALLMENTS"], keys["INSTALLMENTS_LATE"]), ("InstallmentScheduleQuery", "InstallmentLateQuery"))
        self.assertTrue({"INSTALLMENTS", "INSTALLMENTS_LATE"} <= set(dict(F.REPORT_GROUPS)["المبيعات"]))


class CodeTests(unittest.TestCase):

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in R.PLAN_MESSAGES + R.COLLECT_MESSAGES:
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)

    def test_same_order_of_the_plan_checks(self):
        body_vba = proc(VBA, "InstallmentPlanProblem")
        at = [body_vba.index(m) for m in R.PLAN_MESSAGES]
        self.assertEqual(at, sorted(at))
        at = [SERVICE.index(m) for m in R.PLAN_MESSAGES]
        self.assertEqual(at, sorted(at))
        body_vba = proc(VBA, "InstallmentCollectProblem")
        at = [body_vba.index(m) for m in R.COLLECT_MESSAGES]
        self.assertEqual(at, sorted(at))

    def test_plan_moves_the_due_date_and_the_delete_puts_it_back(self):
        create = proc(VBA, "CreateInstallmentPlan")
        self.assertIn("ws.BeginTrans", create)
        self.assertIn('AuditEdited "INSTALLMENT_PLAN"', create)
        delete = proc(VBA, "DeleteInstallmentPlan")
        self.assertIn('AuditSnapshot("InstallmentPlans"', delete)
        self.assertIn('AuditDeleted "INSTALLMENT_DELETE"', delete)
        self.assertIn("OldDueDate", delete)
        self.assertIn("inv.DueDate = plan.OldDueDate", SERVICE)

    def test_collect_is_a_linked_receipt(self):
        collect = proc(VBA, "CollectInstallment")
        self.assertLess(collect.index("PostCustomerPayment"), collect.index("AllocatePayment"))
        self.assertLess(SERVICE.index("Sales.PostPaymentAsync"), SERVICE.index("Aging.AllocateAsync"))

    def test_the_alert_of_the_dashboard(self):
        alert = proc(VBA, "InstallmentsLateAlert")
        self.assertIn('HasPermission("INSTALLMENTS")', alert)
        self.assertIn('OpenScreen "frmInstallments", 0, "LATE"', alert)
        self.assertIn("InstallmentsLateAlert", read("src", "vba", "modScreens.bas"))
        self.assertIn('TempVars.Remove "InstallmentsAlertShown"', read("src", "vba", "modSecurityScreens.bas"))

    def test_the_vba_screen_reads_today_as_a_literal(self):
        self.assertNotIn("Date()", proc(VBA, "InstallmentsPlanPicked"))
        self.assertIn('Replace(frm!lstLines.RowSource, "{TODAY}", SqlDate(Date))', VBA)

    def test_the_in_access_test_is_run(self):
        self.assertIn('"TestInstallments"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestInstallments"))

    def test_the_schedule_of_csharp_is_that_of_vba(self):
        self.assertIn("Math.Floor(financed * 100 / count) / 100", DOMAIN)
        self.assertIn("firstDue.Date.AddMonths((no - 1) * intervalMonths)", DOMAIN)
        self.assertTrue('DateAdd("m", (No - 1) * IntervalMonths, DateValue(FirstDue))' in VBA)


class WebTests(unittest.TestCase):

    def test_page_and_api(self):
        self.assertIn('@page "/installments"', PAGE)
        self.assertIn("Installments.OpenProblemAsync", PAGE)
        self.assertIn("RepDay.Apply(UserInfo.Acting(user))", PAGE)       # a receipt of the web (docs/96)
        self.assertIn("ConfirmDialog.AskAsync", PAGE)
        for op in ("ListInstallmentPlans", "GetInstallmentPlan", "CreateInstallmentPlan", "CollectInstallment",
                   "DeleteInstallmentPlan", "LateInstallments", "InstallmentInvoices"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count(".Needs(\"INSTALLMENTS\""), API.count(".WithSummary("))
        self.assertIn('"installments", "frmInstallments"', read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs"))


class Static_modInstallments(VbaModuleChecks, unittest.TestCase):
    module_name = "modInstallments"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
