"""Egyptian social insurance in the payroll (docs/116, module 15 of docs/69):
  * the insured wage (modPayroll.InsuranceWage = sim.Store.insurance_wage = PayrollService.InsuranceWage): the wage typed
    for the employee (Employees.InsuredWage), else the salary (Egypt: basic + housing + the other allowances; Saudi
    Arabia: basic + housing), at least Settings.GosiMinWage, at most Settings.GosiMaxWage;
  * the Egyptian shares (employee 11 %, employer 18.75 %) and limits of 2026 set with the country (CountryInsuranceSql);
  * the payroll draft keeps the insured wage of each employee (PayrollLines.InsuredWage);
  * the report INSURANCE (InsuranceContributionsQuery): the contributions of the posted payrolls in a period;
  * the same rule and messages in VBA, C# and the API, the screens, the English texts.
"""
import os
import re
import sys
import unittest
from decimal import Decimal as D

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import country_reference as CR
import forms as F
import reports_catalog
from access_sqlite import AccessOnSqlite, day
from schema import table
from sim import Store

ROOT = os.path.join(HERE, "..")
MODELS = {m.name: m for m in F.all_forms()}


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8") as fh:
        return fh.read()


def proc(text, name):
    m = re.search(rf"^(?:Public |Private )?(?:Function|Sub) {name}\(.*?^End (?:Function|Sub)", text, re.M | re.S)
    assert m, name
    return m.group(0)


PAYROLL = read("src", "vba", "modPayroll.bas")
COUNTRY = read("src", "vba", "modCountry.bas")
SERVICE = read("web", "src", "RetailStore.Data", "Services", "PayrollService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "Accounting", "PayrollPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "PayrollApi.cs")


class InsuranceWageTests(unittest.TestCase):

    def test_the_rule(self):
        w = Store.insurance_wage
        self.assertEqual(w(5000, 1250, 500, 0, False, 0, 45000), D(6250))        # Saudi Arabia: basic + housing
        self.assertEqual(w(5000, 1250, 500, 0, True, 0, 0), D(6750))             # Egypt: every fixed allowance
        self.assertEqual(w(5000, 1250, 500, 4000, True, 2700, 16700), D(4000))   # the wage typed for the employee
        self.assertEqual(w(1500, 0, 0, 0, True, 2700, 16700), D(2700))           # the minimum
        self.assertEqual(w(20000, 0, 0, 0, True, 2700, 16700), D(16700))         # the maximum
        self.assertEqual(w(0, 0, 0, 0, True, 2700, 0), D(0))                     # no wage, no minimum
        self.assertEqual(w(100000, 0, 0, 0, False, 0, 0), D(100000))             # 0 = no limit

    def test_vba_and_csharp_follow_it(self):
        vba = proc(PAYROLL, "InsuranceWage")
        cs = SERVICE[SERVICE.index("public static decimal InsuranceWage"):SERVICE.index("public static PayAmounts CalcPayLine")]
        for part in ("If InsuredWage > 0 Then", "ElseIf FullWage Then", "w = Basic + Housing + OtherAllow",
                     "If MinWage > 0 And w > 0 And w < MinWage Then w = MinWage",
                     "If MaxWage > 0 And w > MaxWage Then w = MaxWage"):
            self.assertIn(part, vba)
        for part in ("if (insuredWage > 0)", "else if (fullWage)", "w = basic + housing + otherAllow;",
                     "if (minWage > 0 && w > 0 && w < minWage)", "if (maxWage > 0 && w > maxWage)"):
            self.assertIn(part, cs)
        calc = proc(PAYROLL, "CalcPayLine")
        self.assertIn('InsuranceWage(Basic, Housing, OtherAllow, InsuredWage, IsEgypt(), Nz(SettingValue("GosiMinWage"), 0)', calc)
        self.assertIn('CountryRules.Normalize(s.CountryCode) == "EG"', SERVICE)
        self.assertIn("InsuranceWage(basic, housing, otherAllow, insuredWage, rates.FullWage, rates.MinWage, rates.MaxWage)",
                      SERVICE)


class EgyptPayrollTests(unittest.TestCase):

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        self.s = Store(self.c, now=day(0, 9))
        ee, er, other, low, high = CR.INSURANCE["EG"]
        self.c.execute("UPDATE Settings SET CountryCode = 'EG', GosiEmployeeRate = ?, GosiEmployerRate = ?, "
                       "GosiNonSaudiRate = ?, GosiMinWage = ?, GosiMaxWage = ?", (ee, er, other, low, high))
        self.c.execute("UPDATE Employees SET OnPayroll = 0")
        self.c.execute("UPDATE Employees SET OnPayroll = 1, IsActive = 1, BasicSalary = 4000, HousingAllowance = 1000, "
                       "TransportAllowance = 400, OtherAllowance = 100, IsSaudi = 1, AdvanceInstallment = 0, "
                       "InsuredWage = 0 WHERE EmployeeID = 1")

    def test_shares(self):
        self.assertEqual(self.s.payroll_line(4000, 1000, 500, saudi=True), (D(4895), D(5500), D(605), D("1031.25")))
        self.assertEqual(self.s.payroll_line(2000, 0, 0, saudi=True)[1:], (D(2700), D(297), D("506.25")))
        self.assertEqual(self.s.payroll_line(20000, 0, 0, saudi=True)[1:], (D(16700), D(1837), D("3131.25")))
        self.assertEqual(self.s.payroll_line(20000, 0, 0, saudi=True, insured=8000)[1:], (D(8000), D(880), D(1500)))
        self.assertEqual(self.s.payroll_line(5000, 0, 0)[1:], (D(5000), D(0), D(0)))     # not insured: no share

    def test_draft_keeps_the_insured_wage_and_the_report(self):
        self.c.execute("UPDATE Employees SET InsuredWage = 6000 WHERE EmployeeID = 1")
        month = day(1)[:8] + "28"
        run = self.s.create_payroll(month)
        row = self.c.execute("SELECT InsuredWage, GosiWage, GosiEmployee, GosiEmployer FROM PayrollLines "
                             "WHERE PayrollRunID = ?", (run,)).fetchone()
        self.assertEqual(tuple(row), (6000, 6000, 660, 1125))
        self.db.params.update({"PeriodStart": day(400), "PeriodEnd": day(-400)})
        self.assertEqual(self.c.execute("SELECT COUNT(*) FROM InsuranceContributionsQuery").fetchone()[0], 0)  # a draft
        self.c.execute("UPDATE PayrollRuns SET Status = 'POSTED' WHERE PayrollRunID = ?", (run,))
        rows = self.c.execute("SELECT EmployeeName, GosiWage, GosiEmployee, GosiEmployer, GosiTotal "
                              "FROM InsuranceContributionsQuery").fetchall()
        self.assertEqual([tuple(r)[1:] for r in rows], [(6000, 660, 1125, 1785)])
        self.s.sync_journal()
        self.assertEqual(self.s.one("SELECT COUNT(*) FROM JournalEntries WHERE TotalDebit <> TotalCredit"), 0)


class CodeTests(unittest.TestCase):

    def test_country_defaults(self):
        sql = proc(COUNTRY, "CountryInsuranceSql")
        for code, block in (("EG", sql.split("Else")[0]), ("SA", sql.split("Else")[1])):
            nums = [float(x) for x in re.findall(r"= ([\d.]+)", block)]
            self.assertEqual(nums, [float(v) for v in CR.INSURANCE[code]], code)
        self.assertIn('db.Execute "UPDATE Settings SET " & CountryInsuranceSql(Country)', proc(COUNTRY, "ApplyCountryData"))
        self.assertIn("ونسب التأمينات", proc(COUNTRY, "SettingsCountryCheck"))

    def test_saving_the_rates(self):
        save = proc(PAYROLL, "SaveGosiRates")
        msgs = ["اكتب الحد الأدنى لأجر الاشتراك (0 = بلا حد).", "الحد الأدنى لأجر الاشتراك أكبر من الحد الأعلى."]
        for m in msgs:
            self.assertIn(m, save)
            self.assertIn(m, SERVICE)
        self.assertIn("GosiMinWage = ", save)
        self.assertIn("s.GosiMinWage = min;", SERVICE)
        self.assertIn('frm!txtGosiMin.Value = SettingValue("GosiMinWage")', proc(PAYROLL, "PayrollLoad"))
        self.assertIn("decimal? MinWage = null", API)
        self.assertIn("body.MaxWage, body.MinWage", API)
        self.assertIn('@bind-Value="gosiMin"', PAGE)
        self.assertIn("l.IsSaudi, l.InsuredWage, l.SalaryTaxExempt)", PAGE)

    def test_lines_carry_the_insured_wage(self):
        self.assertIn("l!InsuredWage = Nz(e!InsuredWage, 0)", proc(PAYROLL, "AddLines"))
        self.assertIn("Nz(rs!InsuredWage, 0)", proc(PAYROLL, "SaveLineAmounts"))
        self.assertIn("Nz(lines!InsuredWage.Value, 0)", proc(PAYROLL, "PayrollLineChanged"))
        self.assertIn("InsuredWage = e.InsuredWage", SERVICE)

    def test_schema_screens_report(self):
        self.assertIn("GosiMinWage", [f.name for f in table("Settings").fields])
        self.assertIn("InsuredWage", [f.name for f in table("Employees").fields])
        self.assertIn("InsuredWage", [f.name for f in table("PayrollLines").fields])
        names = {c.name for c in MODELS["frmPayroll"].controls}
        self.assertIn("txtGosiMin", names)
        self.assertIn("InsuredWage", {c.name for c in MODELS["frmEmployeePay"].controls})
        keys = {r.key: r for r in F.REPORTS}
        self.assertEqual((keys["INSURANCE"].query, keys["INSURANCE"].needs), ("InsuranceContributionsQuery", "P"))
        self.assertIn("INSURANCE", dict(F.REPORT_GROUPS)["الحسابات"])
        self.assertIn("INSURANCE", {s.key for s in reports_catalog.LIST_SPECS})
        self.assertIn('"InsuredWage", "SalaryTaxExempt", "lblPayNote"', read("tools", "gen_web.py"))


if __name__ == "__main__":
    unittest.main()
