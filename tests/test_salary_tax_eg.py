"""The Egyptian salary tax in the payroll (docs/117):
  * the brackets of law 7 of 2024 (SalaryTaxBrackets, seeded) with the dropping of the brackets before a bracket when the
    yearly income is above its FlatAbove (modPayroll.AnnualSalaryTax = salary_tax_reference.annual_tax =
    PayrollService.AnnualSalaryTax);
  * the tax of a month: (gross - absence - the employee's insurance) x 12 - the personal exemption
    (Settings.SalaryTaxExemption), rounded down to 10, taxed, / 12; Egypt only, not for an exempt employee;
  * the line keeps it (PayrollLines.SalaryTax), the net is less by it, the journal credits 2340 by it;
  * the report SALARY_TAX (SalaryTaxQuery), the brackets screen in Access, on the web and in the API.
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
import salary_tax_reference as ST
from access_sqlite import AccessOnSqlite, day
from schema import ACCOUNT_TREE, SCREEN_LIST, table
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
SERVICE = read("web", "src", "RetailStore.Data", "Services", "PayrollService.cs")
PAGE = read("web", "src", "RetailStore.UI", "Pages", "Accounting", "PayrollPage.razor")
API = read("web", "src", "RetailStore.Web", "Api", "PayrollApi.cs")
ENDPOINTS = read("web", "src", "RetailStore.Web", "Api", "ApiEndpoints.cs")


class BracketTests(unittest.TestCase):

    def test_the_law(self):
        t = ST.annual_tax
        self.assertEqual(t(0), D(0))
        self.assertEqual(t(30000), D(0))
        self.assertEqual(t(40000), D(0))
        self.assertEqual(t(55005), D("1500.75"))           # 10 % on 15,000, 15 % on 5
        self.assertEqual(t(100000), D(9750))
        self.assertEqual(t(600000), D(124750))             # still progressive
        self.assertEqual(t(600010), D("128752.50"))        # the 0 % bracket is dropped: the first 55,000 at 10 %
        self.assertEqual(t(650000), D(141250))
        self.assertEqual(t(750000), D(169000))             # the first 70,000 at 15 %
        self.assertEqual(t(850000), D(197500))
        self.assertEqual(t(950000), D(227500))
        self.assertEqual(t(1500000), D(382500))            # the first 1,200,000 at 25 %, the rest at 27.5 %

    def test_the_month(self):
        self.assertEqual(ST.monthly_tax(10000), D("812.50"))
        self.assertEqual(ST.monthly_tax(2000), D(0))
        self.assertEqual(ST.monthly_tax(5000), D(0))       # 60,000 - 20,000 = 40,000: the top of the 0 % bracket
        self.assertEqual(ST.monthly_tax(5005), D("0.50"))  # 40,060: 10 % on 60 = 6, / 12
        self.assertEqual(ST.monthly_tax(5005.5), D("0.50"))  # 40,066 rounded down to 40,060 first
        self.assertEqual(ST.monthly_tax(10000, exemption=0), D("1145.83"))

    def test_order_does_not_matter(self):
        shuffled = list(reversed(ST.BRACKETS))
        for v in (30000, 100000, 650000, 1500000):
            self.assertEqual(ST.annual_tax(v, shuffled), ST.annual_tax(v))

    def test_seed_rows_are_the_law(self):
        t = table("SalaryTaxBrackets")
        rows = [(r[1], D(str(r[2])), r[3]) for r in t.seed_rows]
        self.assertEqual(rows, [(u, D(r), f) for u, r, f in ST.BRACKETS])
        self.assertEqual(next(f.default for f in table("Settings").fields if f.name == "SalaryTaxExemption"),
                         str(ST.EXEMPTION))


class EgyptPayrollTaxTests(unittest.TestCase):

    def setUp(self):
        self.db = AccessOnSqlite()
        self.db.load_fixture()
        self.c = self.db.con
        self.s = Store(self.c, now=day(0, 9))
        ee, er, other, low, high = CR.INSURANCE["EG"]
        self.c.execute("UPDATE Settings SET CountryCode = 'EG', GosiEmployeeRate = ?, GosiEmployerRate = ?, "
                       "GosiNonSaudiRate = ?, GosiMinWage = ?, GosiMaxWage = ?", (ee, er, other, low, high))
        self.c.execute("UPDATE Employees SET OnPayroll = 0")
        self.c.execute("UPDATE Employees SET OnPayroll = 1, IsActive = 1, BasicSalary = 12000, HousingAllowance = 1000, "
                       "TransportAllowance = 400, OtherAllowance = 0, IsSaudi = 1, AdvanceInstallment = 0, "
                       "InsuredWage = 0, SalaryTaxExempt = 0 WHERE EmployeeID = 1")

    def test_line(self):
        net, wage, ee, er, tax = self.s.payroll_line(12000, 1000, 400, saudi=True, with_tax=True)
        self.assertEqual((wage, ee, tax), (D(13400), D(1474), D("1197.67")))
        self.assertEqual(net, D(13400) - D(1474) - D("1197.67"))
        self.assertEqual(self.s.payroll_line(12000, 1000, 400, saudi=True, tax_exempt=True, with_tax=True)[4], D(0))
        # absence and overtime change the taxable; advances and penalties do not
        a = self.s.payroll_line(12000, 1000, 400, overtime=500, absence=200, advance=300, penalties=50, saudi=True,
                                with_tax=True)[4]
        self.assertEqual(a, ST.monthly_tax(D(13400) + 500 - 200 - D(1474)))
        self.c.execute("UPDATE Settings SET CountryCode = 'SA'")
        self.assertEqual(self.s.payroll_line(12000, 1000, 400, saudi=True, with_tax=True)[4], D(0))

    def test_run_journal_and_report(self):
        month = day(1)[:8] + "28"
        run = self.s.create_payroll(month)
        tax, net = self.c.execute("SELECT SalaryTax, NetPay FROM PayrollLines WHERE PayrollRunID = ?", (run,)).fetchone()
        self.assertEqual(D(str(tax)), D("1197.67"))
        self.db.params.update({"PeriodStart": day(400), "PeriodEnd": day(-400)})
        self.assertEqual(self.c.execute("SELECT COUNT(*) FROM SalaryTaxQuery").fetchone()[0], 0)   # a draft
        self.c.execute("UPDATE PayrollRuns SET Status = 'POSTED' WHERE PayrollRunID = ?", (run,))
        rows = self.c.execute("SELECT TaxGross, GosiEmployee, TaxBase, SalaryTax FROM SalaryTaxQuery").fetchall()
        self.assertEqual([tuple(r) for r in rows], [(13400, 1474, 11926, 1197.67)])
        self.assertEqual(self.c.execute("SELECT SumTax FROM qryPayrollTotals WHERE PayrollRunID = ?", (run,)).fetchone()[0],
                         1197.67)
        self.s.sync_journal()
        self.assertEqual(self.s.one("SELECT COUNT(*) FROM JournalEntries WHERE TotalDebit <> TotalCredit"), 0)
        credit = self.s.one("SELECT Sum(l.Credit) FROM JournalLines AS l INNER JOIN JournalEntries AS e ON l.EntryID = e.EntryID "
                            "WHERE e.SourceType = 'PAYROLL' AND l.AccountCode = 2340")
        self.assertAlmostEqual(credit, 1197.67, places=2)

    def test_exempt_employee(self):
        self.c.execute("UPDATE Employees SET SalaryTaxExempt = 1 WHERE EmployeeID = 1")
        run = self.s.create_payroll(day(1)[:8] + "28")
        self.assertEqual(self.c.execute("SELECT SalaryTax, SalaryTaxExempt FROM PayrollLines WHERE PayrollRunID = ?",
                                        (run,)).fetchone()[:], (0, 1))


class CodeTests(unittest.TestCase):

    def test_vba_follows_the_rule(self):
        annual = proc(PAYROLL, "AnnualSalaryTax")
        for part in ("SELECT UpTo, TaxRate, FlatAbove FROM SalaryTaxBrackets ORDER BY UpTo",
                     "If flats(i) > 0 And Income > flats(i) Then k = i", "If tops(k) > 0 And tops(k) < Income Then upper = tops(k)",
                     "tax = tax + (upper - lower) * rates(i)", "AnnualSalaryTax = Round(tax, 2)"):
            self.assertIn(part, annual)
        month = proc(PAYROLL, "MonthlySalaryTax")
        self.assertIn('annual = Taxable * 12 - Nz(SettingValue("SalaryTaxExemption"), 20000)', month)
        self.assertIn("annual = Int(annual / 10) * 10", month)
        calc = proc(PAYROLL, "CalcPayLine")
        self.assertIn("If IsEgypt() And Not TaxExempt Then", calc)
        self.assertIn("Basic + Housing + OtherAllow + Overtime + Additions - Absence - GosiEE)", calc)
        self.assertIn("- GosiEE - SalaryTax", calc)
        self.assertIn("rs!SalaryTax = tax", proc(PAYROLL, "SaveLineAmounts"))
        self.assertIn("l!SalaryTaxExempt = Nz(e!SalaryTaxExempt, False)", proc(PAYROLL, "AddLines"))
        self.assertIn("lines!SalaryTax.Value = tax", proc(PAYROLL, "PayrollLineChanged"))
        self.assertIn("AnnualSalaryTax(650000) = 141250", proc(PAYROLL, "TestPayroll"))

    def test_csharp_follows_it(self):
        for part in ("public static decimal AnnualSalaryTax(decimal income, IReadOnlyList<SalaryTaxBracket>? brackets)",
                     "if (rows[i].FlatAbove > 0 && income > rows[i].FlatAbove)", "annual = Math.Floor(annual / 10) * 10;",
                     "rates.FullWage && !taxExempt", "- otherDed - ee - tax;", "l.SalaryTax = a.SalaryTax;",
                     "SalaryTaxExempt = e.SalaryTaxExempt", "s.SalaryTaxExemption = exemption;"):
            self.assertIn(part, SERVICE)
        msg = "اكتب الإعفاء الشخصي السنوي لضريبة كسب العمل."
        self.assertIn(msg, proc(PAYROLL, "SaveGosiRates"))
        self.assertIn(msg, SERVICE)
        self.assertIn("decimal? TaxExemption = null", API)
        self.assertIn('@bind-Value="taxExemption"', PAGE)
        self.assertIn('MapScreen(secured, ScreenSpecs.SalaryTaxBrackets, "PAYROLL")', ENDPOINTS)

    def test_journal_and_totals(self):
        import queries as Q
        sqls = {q.name: q.sql for q in Q.QUERIES}
        self.assertIn("2340 AS AccountCode", sqls["qryJournalPayroll"])
        self.assertIn("Sum(SalaryTax) AS SumTax", sqls["qryPayrollTotals"])
        self.assertIn("Sum(SalaryTax) AS SumTax", sqls["qryPayrollCenterTotals"])
        self.assertIn("l.SalaryTax", sqls["PayrollSheetQuery"])
        self.assertIn(2340, [a[0] for a in ACCOUNT_TREE])

    def test_schema_screens_report(self):
        self.assertIn("SalaryTaxExemption", [f.name for f in table("Settings").fields])
        self.assertIn("SalaryTaxExempt", [f.name for f in table("Employees").fields])
        self.assertTrue({"SalaryTaxExempt", "SalaryTax"} <= {f.name for f in table("PayrollLines").fields})
        self.assertIn("frmSalaryTaxBrackets", [s[0] for s in SCREEN_LIST])
        self.assertIn("frmSalaryTaxBrackets", MODELS)
        self.assertIn("txtTaxExemption", {c.name for c in MODELS["frmPayroll"].controls})
        self.assertIn("SalaryTax", {c.name for c in MODELS["frmPayrollLines"].controls})
        self.assertIn("SalaryTaxExempt", {c.name for c in MODELS["frmEmployeePay"].controls})
        keys = {r.key: r for r in F.REPORTS}
        self.assertEqual((keys["SALARY_TAX"].query, keys["SALARY_TAX"].needs), ("SalaryTaxQuery", "P"))
        self.assertIn("SALARY_TAX", dict(F.REPORT_GROUPS)["الحسابات"])
        self.assertIn("SALARY_TAX", {s.key for s in reports_catalog.LIST_SPECS})
        self.assertTrue(os.path.exists(os.path.join(ROOT, "web", "src", "RetailStore.UI", "Pages", "SalaryTaxBracketsPage.razor")))


if __name__ == "__main__":
    unittest.main()
