"""Human resources (modHR, frmHR, frmAttendance, frmMyAttendance, docs/124-Human-Resources.md, module 14 of docs/69):
  * the tables EmployeeDocuments / EmployeeContracts / Attendance, the settings of the working day, the permission HR, the screens,
    the tile of the accounting hub, the button of the dashboard header and the sequence HRC-; no journal source;
  * the mirror of the rules (tools/hr_reference.py): the state of a document, the checks of a document, a contract, its activation
    and end, the renewal, the minutes of a day (whole seconds, grace), the self check-in and check-out, the settings;
  * the saved queries on the SQLite mirror: the documents with their state, the contracts, the alert list, the attendance and its
    summary;
  * the code: the same checks, order and messages in VBA, C# and Python; the activation in one transaction; the in-Access test;
  * the web: the pages /hr, /attendance, /my-attendance, the service and the API (xUnit: HrTests).
"""
import os
import re
import sys
import unittest
from datetime import date, datetime, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms as F
import hr_reference as R
import queries as Q
from access_sqlite import AccessOnSqlite, day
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


VBA = read("src", "vba", "modHR.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "HrService.cs")
PAGES = read("web", "src", "RetailStore.UI", "Pages", "Accounting", "HrPage.razor") + \
    read("web", "src", "RetailStore.UI", "Pages", "Accounting", "AttendancePage.razor") + \
    read("web", "src", "RetailStore.UI", "Pages", "MyAttendancePage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "HrApi.cs")
D0 = date(2026, 3, 10)


class MirrorTests(unittest.TestCase):

    def test_state_of_a_document(self):
        self.assertEqual(R.doc_state(None, D0, 30), "NONE")
        self.assertEqual(R.doc_state(D0 - timedelta(days=1), D0, 30), "EXPIRED")
        self.assertEqual(R.doc_state(D0, D0, 30), "NEAR")
        self.assertEqual(R.doc_state(D0 + timedelta(days=30), D0, 30), "NEAR")
        self.assertEqual(R.doc_state(D0 + timedelta(days=31), D0, 30), "OK")

    def test_the_checks_of_a_document(self):
        self.assertEqual(R.doc_problem(False, True, "IQAMA", "1", None, None, False), R.MSG_PERMISSION)
        self.assertEqual(R.doc_problem(True, False, "IQAMA", "1", None, None, False), R.MSG_EMPLOYEE)
        self.assertEqual(R.doc_problem(True, True, "VISA", "1", None, None, False), R.MSG_DOC_TYPE)
        self.assertEqual(R.doc_problem(True, True, "IQAMA", " ", None, None, False), R.MSG_DOC_NUMBER)
        self.assertEqual(R.doc_problem(True, True, "IQAMA", "1", D0, D0, False), R.MSG_DOC_DATES)
        self.assertEqual(R.doc_problem(True, True, "IQAMA", "1", D0, None, True), R.MSG_DOC_DUPLICATE)
        self.assertEqual(R.doc_problem(True, True, "OTHER", "1", D0, D0 + timedelta(days=1), False), "")

    def test_the_checks_of_a_contract(self):
        ok = (True, True, "FIXED", D0, D0 + timedelta(days=365), 90, (3000, 750, 0, 0))
        self.assertEqual(R.contract_problem(*ok), "")
        self.assertEqual(R.contract_problem(True, True, "OPEN", D0, None, 0, (0, 0, 0, 0)), "")
        self.assertEqual(R.contract_problem(True, True, "PART", D0, None, 0, ()), R.MSG_CONTRACT_TYPE)
        self.assertEqual(R.contract_problem(True, True, "FIXED", None, None, 0, ()), R.MSG_START)
        self.assertEqual(R.contract_problem(True, True, "FIXED", D0, D0, 0, ()), R.MSG_FIXED_END)
        self.assertEqual(R.contract_problem(True, True, "OPEN", D0, None, 366, ()), R.MSG_PROBATION)
        self.assertEqual(R.contract_problem(True, True, "OPEN", D0, None, 0, (1, -1)), R.MSG_AMOUNTS)

    def test_activation_end_and_renewal(self):
        self.assertEqual(R.activate_problem(True, "ACTIVE", True, "OPEN", None, D0), R.MSG_NOT_DRAFT)
        self.assertEqual(R.activate_problem(True, "DRAFT", False, "OPEN", None, D0), R.MSG_EMPLOYEE_INACTIVE)
        self.assertEqual(R.activate_problem(True, "DRAFT", True, "FIXED", D0 - timedelta(days=1), D0), R.MSG_CONTRACT_OVER)
        self.assertEqual(R.activate_problem(True, "DRAFT", True, "FIXED", D0, D0), "")
        self.assertEqual(R.end_problem(True, "DRAFT", D0, D0), R.MSG_NOT_ACTIVE)
        self.assertEqual(R.end_problem(True, "ACTIVE", D0, None), R.MSG_END_DATE)
        self.assertEqual(R.end_problem(True, "ACTIVE", D0, D0 - timedelta(days=1)), R.MSG_END_BEFORE)
        self.assertEqual(R.end_problem(True, "ACTIVE", D0, D0), "")
        self.assertEqual(R.renewal_end(date(2026, 1, 1), date(2026, 6, 1)), date(2026, 5, 31))
        self.assertEqual(R.renewal_end(date(2026, 6, 1), date(2026, 6, 1)), date(2026, 6, 1))   # never before its own start

    def test_minutes_of_a_day(self):
        self.assertTrue(R.time_ok("08:30") and R.time_ok("23:59"))
        self.assertFalse(R.time_ok("24:00") or R.time_ok("8:30") or R.time_ok("08:60") or R.time_ok("ab:cd"))
        at = lambda h, m, s=0: datetime(2026, 3, 10, h, m, s)
        self.assertEqual(R.minutes(at(8, 0), at(8, 20, 59)), 20)                  # whole minutes on whole seconds
        self.assertEqual(R.minutes(at(9, 0), at(8, 0)), 0)
        self.assertEqual(R.day_figures(D0, at(8, 20), at(16, 30), "08:00", "17:00", 15), (490, 20, 30, 0))
        self.assertEqual(R.day_figures(D0, at(8, 10), at(18, 0), "08:00", "17:00", 15), (590, 0, 0, 60))   # within the grace
        self.assertEqual(R.day_figures(D0, at(8, 15), None, "08:00", "17:00", 15), (0, 0, 0, 0))
        self.assertEqual(R.day_figures(D0, at(8, 16), None, "08:00", "17:00", 15), (0, 16, 0, 0))
        self.assertEqual(R.day_figures(D0, None, None, "08:00", "17:00", 15), (0, 0, 0, 0))

    def test_attendance_and_self_check_in(self):
        at = lambda h, m: datetime(2026, 3, 10, h, m)
        self.assertEqual(R.attendance_problem(True, True, None, "PRESENT", None, None), R.MSG_WORK_DATE)
        self.assertEqual(R.attendance_problem(True, True, D0, "SICK", None, None), R.MSG_DAY_STATUS)
        self.assertEqual(R.attendance_problem(True, True, D0, "PRESENT", None, None), R.MSG_CHECK_IN)
        self.assertEqual(R.attendance_problem(True, True, D0, "PRESENT", at(9, 0), at(8, 0)), R.MSG_CHECK_OUT)
        self.assertEqual(R.attendance_problem(True, True, D0, "PRESENT", at(9, 0), at(9, 0) + timedelta(hours=25)), R.MSG_CHECK_OUT)
        self.assertEqual(R.attendance_problem(True, True, D0, "PRESENT", at(22, 0), at(22, 0) + timedelta(hours=9)), "")  # a night
        self.assertEqual(R.attendance_problem(True, True, D0, "ABSENT", None, None), "")
        self.assertEqual(R.check_in_problem(False, True, False), R.MSG_SELF_OFF)
        self.assertEqual(R.check_in_problem(True, True, True), R.MSG_IN_DONE)
        self.assertEqual(R.check_out_problem(True, True, False, False), R.MSG_NO_IN)
        self.assertEqual(R.check_out_problem(True, True, True, True), R.MSG_OUT_DONE)
        self.assertEqual(R.check_out_problem(True, True, True, False), "")

    def test_the_settings(self):
        self.assertEqual(R.settings_problem(True, "8:00", "17:00", 15, 30), R.MSG_TIME_FORMAT)
        self.assertEqual(R.settings_problem(True, "17:00", "08:00", 15, 30), R.MSG_WORK_END)
        self.assertEqual(R.settings_problem(True, "08:00", "17:00", 241, 30), R.MSG_GRACE)
        self.assertEqual(R.settings_problem(True, "08:00", "17:00", 15, 366), R.MSG_ALERT_DAYS)
        self.assertEqual(R.settings_problem(True, "08:00", "17:00", 0, 0), "")


class QueryTests(unittest.TestCase):
    """An employee with an iqama expiring in 10 days, a passport expired, a health card valid two years, an active fixed-term
    contract ending in 20 days whose probation ends in 5 days, and three days of attendance."""

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        self.s = Store(self.c, now=day(0, 9))
        s = self.s
        self.emp = s.insert("Employees", EmployeeName="موظف الموارد", Username="hr_test", RoleID=3, IsActive=1)
        s.insert("EmployeeDocuments", EmployeeID=self.emp, DocType="IQAMA", DocNumber="2400", ExpiryDate=day(-10))
        s.insert("EmployeeDocuments", EmployeeID=self.emp, DocType="PASSPORT", DocNumber="P1", ExpiryDate=day(3))
        s.insert("EmployeeDocuments", EmployeeID=self.emp, DocType="HEALTH_CARD", DocNumber="H1", ExpiryDate=day(-700))
        s.insert("EmployeeContracts", ContractNumber="HRC-000001", EmployeeID=self.emp, ContractType="FIXED", StartDate=day(85),
                 EndDate=day(-20), ProbationDays=90, BasicSalary=3000, HousingAllowance=750, TransportAllowance=300,
                 OtherAllowance=0, Status="ACTIVE")
        for n, (st, late, extra, worked) in enumerate((("PRESENT", 20, 0, 490), ("PRESENT", 0, 60, 590), ("ABSENT", 0, 0, 0)), 1):
            s.insert("Attendance", EmployeeID=self.emp, WorkDate=day(n), Status=st, LateMinutes=late, OvertimeMinutes=extra,
                     WorkedMinutes=worked, EarlyMinutes=30 if n == 1 else 0, Source="MANUAL")

    def test_documents_and_their_state(self):
        rows = self.c.execute("SELECT DocNumber, DocTypeName, DaysLeft, ExpiryState, StateName FROM EmployeeDocQuery "
                              "WHERE EmployeeID = ? ORDER BY ExpiryDate", (self.emp,)).fetchall()
        self.assertEqual(rows, [("P1", "جواز سفر", -3, "EXPIRED", "منتهية"), ("2400", "إقامة", 10, "NEAR", "قرب الانتهاء"),
                                ("H1", "شهادة صحية", 700, "OK", "سارية")])

    def test_contracts(self):
        row = self.c.execute("SELECT ContractTypeName, TotalSalary, StatusName, DaysLeft FROM ContractListQuery").fetchone()
        self.assertEqual(row, ("محدد المدة", 4050, "ساري", 20))

    def test_the_alert_list(self):
        rows = self.c.execute("SELECT ItemKind, ItemNumber, DaysLeft, DueState FROM HrExpiringQuery").fetchall()
        self.assertEqual(rows, [("DOC", "P1", -3, "منتهية"), ("PROBATION", "HRC-000001", 5, "قرب الانتهاء"),
                                ("DOC", "2400", 10, "قرب الانتهاء"), ("CONTRACT", "HRC-000001", 20, "قرب الانتهاء")])
        self.c.execute("UPDATE Employees SET IsActive = 0 WHERE EmployeeID = ?", (self.emp,))
        self.assertEqual(self.c.execute("SELECT COUNT(*) FROM HrExpiringQuery").fetchone()[0], 0)   # active employees only

    def test_attendance_and_its_summary(self):
        self.assertEqual(self.c.execute("SELECT StatusName, SourceName FROM AttendanceListQuery").fetchall()[0], ("حاضر", "الموارد البشرية"))
        row = self.c.execute("SELECT DaysPresent, DaysAbsent, DaysLeave, TotalLate, TotalEarly, TotalOvertime, WorkedHours "
                             "FROM AttendanceSummaryQuery WHERE EmployeeID = ?", (self.emp,)).fetchone()
        self.assertEqual(row, (2, 1, 0, 20, 30, 60, 18))


class SchemaAndScreenTests(unittest.TestCase):

    def test_tables_settings_and_screens(self):
        for name in ("EmployeeDocuments", "EmployeeContracts", "Attendance"):
            self.assertIsNone({f.name: f for f in table(name).fields}["EmployeeID"].fk, name)   # the 32 indexes of Employees
        self.assertIn("UX_EmployeeID_WorkDate", {i.name for i in table("Attendance").indexes})
        settings = {f.name for f in table("Settings").fields}
        self.assertTrue({"HrWorkStart", "HrWorkEnd", "HrGraceMinutes", "HrAlertDays", "HrSelfAttendance"} <= settings)
        self.assertIn("HR_CONTRACT", [r[0] for r in table("Sequences").seed_rows])
        self.assertIn("HR", [r[0] for r in table("Permissions").seed_rows])
        self.assertIn(("frmHR", "الموارد البشرية: الوثائق والعقود", "الحسابات", "HR", True, True, True), SCREEN_LIST)
        self.assertIn(("frmAttendance", "الحضور والانصراف", "الحسابات", "HR", True, True, True), SCREEN_LIST)
        self.assertEqual((F.SCREEN_PERMISSIONS["frmHR"], F.SCREEN_PERMISSIONS["frmMyAttendance"]), ("HR", ""))
        main = {m.name: m for m in F.all_forms()}["frmMain"]
        self.assertIn("btnMyAttendance", {c.name for c in main.controls})
        keys = {r.key: r.query for r in F.REPORTS}
        self.assertEqual((keys["HR_EXPIRING"], keys["HR_ATTENDANCE"]), ("HrExpiringQuery", "AttendanceSummaryQuery"))
        self.assertFalse([q for q in Q.JOURNAL_SOURCE_QUERIES if "Attendance" in q or "Contract" in q])


class CodeTests(unittest.TestCase):
    ALL = (R.DOC_MESSAGES + R.CONTRACT_MESSAGES + R.ACTIVATE_MESSAGES + R.END_MESSAGES + R.ATTENDANCE_MESSAGES
           + R.CHECK_IN_MESSAGES + R.CHECK_OUT_MESSAGES + R.SETTINGS_MESSAGES)

    def test_same_messages_in_vba_csharp_and_python(self):
        for msg in set(self.ALL) | {R.MSG_DELETE_DRAFT, R.RENEWAL.strip()}:
            self.assertIn(msg, VBA, msg)
            self.assertIn(msg, SERVICE, msg)

    def test_same_order_of_the_checks(self):
        for vba, cs, messages in (("DocumentProblem", "DocumentProblemAsync", R.DOC_MESSAGES),
                                  ("ContractProblem", "ContractProblemAsync", R.CONTRACT_MESSAGES),
                                  ("ActivateProblem", "ActivateProblemAsync", R.ACTIVATE_MESSAGES),
                                  ("EndProblem", "EndProblemAsync", R.END_MESSAGES),
                                  ("CheckInProblem", "CheckInProblemAsync", R.CHECK_IN_MESSAGES),
                                  ("CheckOutProblem", "CheckOutProblemAsync", R.CHECK_OUT_MESSAGES),
                                  ("HrSettingsProblem", "SettingsProblemAsync", R.SETTINGS_MESSAGES),
                                  ("AttendanceProblem", "AttendanceProblemAsync", R.ATTENDANCE_MESSAGES)):
            body = proc(VBA, vba)
            if vba == "AttendanceProblem":
                body += proc(VBA, "HrTimesProblem")        # the times are checked last, in their own function
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), vba)
            body = SERVICE[SERVICE.index(f"Task<string> {cs}"):]
            body = body[:body.index("\n    }\n")]
            at = [body.index(m) for m in messages]
            self.assertEqual(at, sorted(at), cs)

    def test_activation_is_one_transaction(self):
        body = proc(VBA, "ActivateContract")
        self.assertLess(body.index("ActivateProblem"), body.index("ws.BeginTrans"))
        self.assertLess(body.index("ws.BeginTrans"), body.index('"ENDED"'))
        self.assertLess(body.index('"ENDED"'), body.index("emp!BasicSalary"))
        self.assertLess(body.index("emp!BasicSalary"), body.index("ws.CommitTrans"))
        self.assertIn("ws.Rollback", body)
        self.assertIn("HrRenewalEnd", body)
        self.assertIn('AuditDeleted "HR_CONTRACT_DELETE"', proc(VBA, "DeleteContract"))
        self.assertIn('AuditDeleted "HR_DOC_DELETE"', proc(VBA, "DeleteEmployeeDocument"))
        self.assertIn('AuditDeleted "HR_ATTENDANCE_DELETE"', proc(VBA, "DeleteAttendance"))
        self.assertIn('AuditEdited "HR_CONTRACT_END"', proc(VBA, "EndContract"))
        self.assertIn('AuditEdited "HR_SETTINGS"', proc(VBA, "SaveHrSettings"))
        self.assertIn("BeginTransactionAsync", SERVICE[SERVICE.index("Task<StockResult> ActivateAsync"):])
        self.assertIn('NextNumber("HR_CONTRACT")', VBA)
        self.assertIn('NextNumberAsync(db, "HR_CONTRACT")', SERVICE)

    def test_minutes_on_whole_seconds_everywhere(self):
        self.assertIn('DateDiff("s", FromTime, ToTime) / 60', proc(VBA, "HrMinutes"))
        self.assertIn("TrimSeconds", SERVICE)
        self.assertIn("If Late <= grace Then Late = 0", proc(VBA, "HrDayFigures"))

    def test_the_alert_after_login(self):
        self.assertIn("HrExpiryAlert", read("src", "vba", "modScreens.bas"))
        self.assertIn('TempVars.Remove "HrAlertShown"', read("src", "vba", "modSecurityScreens.bas"))

    def test_the_in_access_test_is_run(self):
        self.assertIn('"TestHR"', read("src", "vba", "modTestAll.bas"))
        self.assertIn("ws.Rollback", proc(VBA, "TestHR"))


class WebTests(unittest.TestCase):

    def test_pages_and_api(self):
        for route in ('@page "/hr"', '@page "/attendance"', '@page "/my-attendance"'):
            self.assertIn(route, PAGES)
        self.assertIn("Hr.OpenProblemAsync(EmployeeId, HrService.AttendanceForm)", PAGES)
        self.assertIn("ConfirmDialog.AskAsync", PAGES)
        for op in ("HrEmployees", "HrExpiring", "EmployeeDocuments", "AddEmployeeDocument", "ChangeEmployeeDocument",
                   "DeleteEmployeeDocument", "EmployeeContracts", "AddEmployeeContract", "ChangeEmployeeContract",
                   "ActivateEmployeeContract", "EndEmployeeContract", "DeleteEmployeeContract", "Attendance", "SaveAttendance",
                   "DeleteAttendance", "SaveHrSettings", "MyAttendance", "CheckIn", "CheckOut"):
            self.assertIn(f'WithName("{op}")', API)
        self.assertEqual(API.count('.Needs("HR"'), API.count(".WithSummary(") - 3)   # the user's own three need none
        pages = read("web", "src", "RetailStore.UI", "Services", "WorkPages.cs")
        for row in ('"hr", "frmHR"', '"attendance", "frmAttendance"', '"my-attendance", "frmMyAttendance"'):
            self.assertIn(row, pages)


class Static_modHR(VbaModuleChecks, unittest.TestCase):
    module_name = "modHR"
    vba = VBA


if __name__ == "__main__":
    unittest.main()
