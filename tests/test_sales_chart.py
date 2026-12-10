"""The sales chart of the dashboard (docs/113): the last 30 days and the last 12 months.

  * the Python mirror (tools/sales_chart_reference.py) on the saved queries of the SQLite mirror;
  * the VBA functions of modDashboard run in LibreOffice against the mirror;
  * frmMain: the two panels lie on the area of the screen tiles, follow the window, the bars get their
    heights again after FitControls (Form_Resize), the header button switches the view;
  * the web: HomeReports runs DAILY_SALES through ReportService, the home page shows both periods.

Run:  python3 -m unittest discover -s tests -p "test_sales_chart.py"
"""

import datetime as dt
import os
import re
import unittest

import vba_harness as H
from access_sqlite import AccessOnSqlite, TODAY
from helpers import ROOT
import forms as F
import gen_forms
import sales_chart_reference as R


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8-sig") as fh:
        return fh.read()


def proc(text, name):
    m = re.search(rf"^Public (?:Function|Sub) {name}\b.*?^End (?:Function|Sub)$", text, re.S | re.M)
    assert m, name
    return m.group(0)


class ReferenceTests(unittest.TestCase):

    def test_periods(self):
        today = dt.date(2026, 11, 26)
        self.assertEqual(R.first_day(today), dt.date(2026, 10, 28))       # = HomeReports.LastDays
        self.assertEqual(R.first_month(today), dt.date(2025, 12, 1))      # = HomeReports.Months
        self.assertEqual(R.first_month(dt.date(2026, 1, 31)), dt.date(2025, 2, 1))
        self.assertEqual(R.day_index(today, R.first_day(today)), 30)
        self.assertEqual(R.month_index(2026, 11, R.first_month(today)), 12)
        self.assertEqual(R.month_index(2025, 12, R.first_month(today)), 1)

    def test_bar_heights(self):
        self.assertEqual(R.bar_height(50, 100, 1000), 500)
        self.assertEqual(R.bar_height(100, 100, 1000), 1000)
        self.assertEqual(R.bar_height(0.01, 100, 1000), R.MIN_BAR)
        self.assertEqual(R.bar_height(-46, 100, 1000), 0)                 # a day of returns only: no bar
        self.assertEqual(R.bar_height(10, 0, 1000), 0)
        self.assertEqual(R.bar_height(10, 10, 0), 0)
        self.assertEqual(R.chart_max([-5, 0, 3, 2]), 3)
        self.assertEqual(R.chart_max([-5, 0]), 0)

    def test_series_from_the_saved_queries(self):
        db = AccessOnSqlite()
        db.load_fixture()
        days = [(dt.date.fromisoformat(str(d)[:10]), v) for d, v in
                db.con.execute('SELECT SaleDate, NetSalesTotal FROM "DailySalesQuery"').fetchall()]
        months = db.con.execute('SELECT SalesYear, SalesMonth, NetSalesTotal FROM "MonthlySalesQuery"').fetchall()
        dv = R.daily_values(days, TODAY)
        mv = R.monthly_values(months, TODAY)
        self.assertEqual(len(dv), 30)
        self.assertEqual(len(mv), 12)
        inside = [v for d, v in days if R.first_day(TODAY) <= d <= TODAY]
        self.assertAlmostEqual(sum(dv), sum(inside))
        self.assertAlmostEqual(sum(mv), sum(v for _, _, v in months))     # the fixture is inside the 12 months
        self.assertAlmostEqual(mv[-1], dict(((y, m), v) for y, m, v in months).get((TODAY.year, TODAY.month), 0))
        h = R.heights(dv, 1500)
        self.assertEqual(max(h.values()), 1500 if max(dv) > 0 else 0)


@unittest.skipUnless(H.available(), "LibreOffice (soffice + python3-uno) is not installed")
class VbaRuntimeTests(unittest.TestCase):

    def test_vba_matches_the_reference(self):
        text = read("src", "vba", "modDashboard.bas")
        code = "Option Explicit\n" + "\n".join(proc(text, n) for n in (
            "SalesChartDayIndex", "SalesChartMonthIndex", "SalesChartMax", "SalesChartBarHeight")) + """
Public Function WMax(ByVal a As Double, ByVal b As Double, ByVal c As Double) As Double
    Dim v(1 To 3) As Double
    v(1) = a
    v(2) = b
    v(3) = c
    WMax = SalesChartMax(v)
End Function
Public Function WDay(ByVal y As Long, ByVal m As Long, ByVal d As Long, ByVal fy As Long, ByVal fm As Long, ByVal fd As Long) As Long
    WDay = SalesChartDayIndex(DateSerial(y, m, d), DateSerial(fy, fm, fd))
End Function
Public Function WMonth(ByVal y As Long, ByVal m As Long, ByVal fy As Long, ByVal fm As Long) As Long
    WMonth = SalesChartMonthIndex(y, m, DateSerial(fy, fm, 1))
End Function
"""
        h = H.Harness()
        try:
            h.load({"modChart": code})
            for args in [(50, 100, 1000), (100, 100, 1000), (0.01, 100, 1000), (-46, 100, 1000), (10, 0, 1000),
                         (33.3, 99.9, 1871), (1, 3, 2)]:
                self.assertEqual(h.call("modChart", "SalesChartBarHeight", float(args[0]), float(args[1]), args[2]),
                                 R.bar_height(*args), args)
            for vals in [(-5, 0, 3), (-5, -1, 0), (7, 2, 9)]:
                self.assertEqual(h.call("modChart", "WMax", *map(float, vals)), R.chart_max(vals))
            first = R.first_day(dt.date(2026, 3, 2))
            for d in (dt.date(2026, 3, 2), first, dt.date(2026, 2, 28)):
                self.assertEqual(h.call("modChart", "WDay", d.year, d.month, d.day, first.year, first.month, first.day),
                                 R.day_index(d, first))
            fm = R.first_month(dt.date(2026, 1, 15))
            for y, m in ((2026, 1), (2025, 2), (2025, 12)):
                self.assertEqual(h.call("modChart", "WMonth", y, m, fm.year, fm.month), R.month_index(y, m, fm))
        finally:
            h.close()


class AccessScreenTests(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.m = F.layout_main()
        cls.by = {c.name: c for c in cls.m.controls}
        cls.text = read("src", "vba", "modDashboard.bas")

    def test_two_panels_with_their_bars(self):
        for key, n, _, _, click in F.CHART_PANELS:
            for part in ("", "Axis"):
                self.assertIn(f"boxChart{key}{part}", self.by)
            for part in ("Title", "Total", "First", "Last"):
                self.assertIn(f"lblChart{key}{part}", self.by)
            bars = [self.by[f"box{key}Bar{k}"] for k in range(1, n + 1)]
            self.assertNotIn(f"box{key}Bar{n + 1}", self.by)
            panel = self.by[f"boxChart{key}"]
            for a, b in zip(bars, bars[1:]):
                self.assertGreater(a.x, b.x + b.w - 1, "bar 1 (oldest) on the right, no bar on another")
            for b in bars:
                self.assertTrue(panel.x <= b.x and b.x + b.w <= panel.x + panel.w, b.name)
                self.assertEqual(b.y + b.h, self.by[f"boxChart{key}Axis"].y, "bars stand on the axis")
            self.assertIn(f'DashboardTileClick "{click}"', "\n".join(self.m.code))
            self.assertIn(f'Case "{click}"', self.text)

    def test_the_panels_take_the_place_of_the_tiles(self):
        tiles = [c for c in self.m.controls if c.name.startswith("boxNav")]
        top, bottom = min(c.y for c in tiles), max(c.y + c.h for c in tiles)
        left, right = min(c.x for c in tiles), max(c.x + c.w for c in tiles)
        day, month = self.by["boxChartDay"], self.by["boxChartMonth"]
        for p in (day, month):
            self.assertEqual((p.y, p.y + p.h), (top, bottom))
        self.assertEqual(day.x + day.w, right)
        self.assertEqual(month.x, left)
        self.assertGreater(day.x, month.x + month.w, "the day panel on the right (first in Arabic)")
        self.assertLessEqual(self.m.height, F.cm(17.0), "frmMain still fits a laptop")

    def test_the_parts_follow_the_window(self):
        for dw in (0, F.cm(8)):
            for dh in (0, F.cm(5)):
                placed = {c.name: c for c in WindowPlacement.placed(self.m, dw, dh)}
                for key, n, *_ in F.CHART_PANELS:
                    panel, axis = placed[f"boxChart{key}"], placed[f"boxChart{key}Axis"]
                    self.assertEqual(panel.y + panel.h - axis.y, F.CHART_FOOT, (dw, dh))
                    for k in range(1, n + 1):
                        b = placed[f"box{key}Bar{k}"]
                        self.assertTrue(panel.x - 2 <= b.x and b.x + b.w <= panel.x + panel.w + 2, (b.name, dw, dh))
                        self.assertEqual(b.y + b.h, axis.y)

    def test_resize_draws_the_bars_again(self):
        self.assertEqual(self.m.after_fit, ["SalesChartLayout Me"])
        lines = "\n".join(gen_forms.fit_code_lines(self.m))
        self.assertLess(lines.index("FitControls Me"), lines.index("SalesChartLayout Me"))
        built = read("src", "vba", "modBuildForms.bas")
        self.assertIn('s = s & "    SalesChartLayout Me" & vbCrLf', built)

    def test_header_button_and_view(self):
        self.assertIn('call="DashboardToggleView Me"', read("tools", "forms.py"))
        self.assertIn("btnSalesChart", self.by)
        apply = re.search(r"Private Function ApplyDashboardView.*?End Function", self.text, re.S).group(0)
        self.assertIn('CanOpenScreen("frmReportCenter", True)', apply, "as the web: the chart needs the report centre")
        self.assertIn('Not (nm Like "lblTileTitle*"', apply, "the labels of the cards stay")
        self.assertIn("SalesChartRefresh frm, Date", proc(self.text, "DashboardRefresh"))
        layout = proc(self.text, "SalesChartLayout")
        self.assertIn("On Error Resume Next", layout)

    def test_queries_and_permissions(self):
        refresh = proc(self.text, "SalesChartRefresh")
        self.assertIn("FROM DailySalesQuery WHERE SaleDate >= ", refresh)
        self.assertIn("FROM MonthlySalesQuery WHERE SalesYear * 100 + SalesMonth >= ", refresh)
        self.assertNotIn("Now()", refresh)


class WindowPlacement:
    @staticmethod
    def placed(m, dw, dh):
        out = []
        for c in m.controls:
            mx, mw, my, mh = m.fit.get(c.name, (0, 0, 0, 0))
            out.append(F.Control(c.kind, c.name, c.x + dw * mx // 1000, c.y + dh * my // 1000,
                                 c.w + dw * mw // 1000, c.h + dh * mh // 1000))
        return out


class WebTests(unittest.TestCase):

    def test_home_reports_run_daily_sales(self):
        reports = read("web", "src", "RetailStore.UI", "Services", "HomeReports.cs")
        self.assertIn('reports.RunAsync(user, "DAILY_SALES", new ReportChoices(bFrom, bTo), english)', reports)
        self.assertIn("public static List<(DateTime Day, string Label, double Sales, int Invoices)> DailySeries(", reports)

    def test_home_page_shows_both_periods(self):
        home = read("web", "src", "RetailStore.UI", "Pages", "Home.razor")
        for part in ('ChartType="ChartType.Line"', 'ChartType="ChartType.Bar"', "<MudToggleGroup T=\"string\"",
                     'L.T("آخر 30 يومًا")', 'L.T("آخر 12 شهرًا")', "reports?report=DAILY_SALES",
                     "HomeReports.DailySeries(charts.Daily.Rows, DateTime.Today)", "LineDisplayType.Area"):
            self.assertIn(part, home)
        self.assertNotIn("style=", home)

    def test_xunit_covers_the_daily_series(self):
        self.assertIn("HomeReports.DailySeries(", read("web", "tests", "RetailStore.Tests", "PilotsTests.cs"))


if __name__ == "__main__":
    unittest.main()
