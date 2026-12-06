"""Plan 8, batch 8E-1 (docs/96-Web-Rep-Days.md): the reps from the office on the web.
  * RepDayService answers with the messages of modVanSales, in their order (open, delete, load, unload, count, settle);
  * acting as the rep (StartActingAsRep) is RepDaySession: the POS, the returns, the receipts and the closing run with RepDay,
    which CanUseBox / ClosingAllowed / CurrentCashBoxID / SessionRepID read first, as in Access;
  * the visits of every rep (/rep-visits) use RepService = modRepRoutes; the routes and the rep prices are data screens;
  * the pages follow their templates and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/RepDayTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, HERE)

from test_currency import proc  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SERVICE = "web/src/RetailStore.Data/Services/RepDayService.cs"
TREASURY = "web/src/RetailStore.Data/Services/TreasuryService.cs"
PAGE = "web/src/RetailStore.UI/Pages/Sales/RepDayPage.razor"
VISITS = "web/src/RetailStore.UI/Pages/Sales/RepVisitsPage.razor"
NO_PERMISSION = "ليست لديك صلاحية يوم المندوب."
NOT_OPEN = "يوم المندوب غير مفتوح."


def method(code, name, end="\n    }\n"):
    return code[code.index(name):code.index(end, code.index(name) + len(name))]


def vba(name):
    return proc(read("src/vba/modVanSales.bas"), name)


class MessagesTests(unittest.TestCase):
    def test_the_rep_day_speaks_as_access(self):
        text = read("src/vba/modVanSales.bas")
        messages = [m for m in arabic_literals(read(SERVICE)) if not m.startswith(("البضاعة", "المحمَّل", "المباع", "المرتجع",
                                                                                   "المفرَّغ", "فرق جرد", "الباقي في", "النقدية",
                                                                                   "فواتير البيع", "المقبوض", "التحصيل", "المرتجعات",
                                                                                   "المردود", "رصيد صندوق", "التصفية", "المسلَّم",
                                                                                   "عجز"))]
        self.assertGreater(len(messages), 15)
        for m in messages:
            with self.subTest(message=m):
                self.assertIn(m, text)

    def test_the_summary_lines_are_those_of_access(self):
        summary = vba("RepDaySummaryRows")
        code = method(read(SERVICE), "public async Task<RepDayView?> DayViewAsync")
        captions = re.findall(r'new\("([^"(]+)', code)
        self.assertGreaterEqual(len(captions), 18)
        for c in captions:
            with self.subTest(caption=c):
                self.assertIn(c.strip(), summary)


class OrderTests(unittest.TestCase):
    """The C# side names the two shared messages by their constants (NoPermission, NotOpen); the VBA writes them out."""
    def both(self, service_method, vba_name, steps):
        part = method(read(SERVICE), service_method)
        in_order(self, part, [s.replace(NO_PERMISSION, "NoPermission").replace(NOT_OPEN, "NotOpen") for s in steps])
        in_order(self, vba(vba_name), [s.replace('"SETTLED"', "'SETTLED'").replace("SyncAsync", "SyncJournal") for s in steps])

    def test_the_constants_are_the_access_messages(self):
        code = read(SERVICE)
        self.assertIn('NoPermission = "' + NO_PERMISSION + '"', code)
        self.assertIn('NotOpen = "' + NOT_OPEN + '"', code)

    def test_open_follows_open_rep_day(self):
        self.both("public async Task<StockResult> OpenAsync", "OpenRepDay",
                  [NO_PERMISSION, "اختر المندوب.", "المندوب غير موجود أو غير نشط.", "ليس للمندوب مخزن سيارة نشط.",
                   "ليس للمندوب صندوق عهدة نشط.", "اختر المخزن الذي تُحمَّل منه السيارة.",
                   "المخزن الذي تُحمَّل منه السيارة غير مخزن السيارة.", "للمندوب يوم مفتوح (", '"REP_DAY"', '"REP_DAY_OPEN"'])

    def test_delete_follows_delete_rep_day(self):
        self.both("public async Task<StockResult> DeleteAsync", "DeleteRepDay",
                  [NO_PERMISSION, "يُحذف اليوم المفتوح فقط.", "في هذا اليوم حركة", '"REP_DAY_DELETE"'])

    def test_unload_follows_unload_rep_day(self):
        self.both("public async Task<StockResult> UnloadAsync", "UnloadRepDay",
                  [NOT_OPEN, "للسيارة تحويل مسودة لم يُرسَل.", "السيارة فارغة: لا شيء يُفرَّغ.", '"تفريغ "'])
        self.assertIn('"تحميل "', method(read(SERVICE), "public async Task<StockResult> LoadAsync"))

    def test_settle_follows_settle_rep_day(self):
        self.both("public async Task<StockResult> SettleAsync", "SettleRepDay",
                  [NO_PERMISSION, NOT_OPEN, "للسيارة تحويلات لم تكتمل", "جرد السيارة مفتوح.",
                   "اجرد السيارة ورحّل الجرد قبل إغلاق اليوم", "صفِّ صندوق العهدة قبل إغلاق اليوم", "CountDiffValue",
                   '"SETTLED"', '"REP_DAY_SETTLE"', "SyncAsync"])


class ActingTests(unittest.TestCase):
    def test_the_box_rules_read_the_rep_day_first(self):
        code = read(TREASURY)
        can = method(code, "public async Task<bool> CanUseBoxAsync")
        in_order(self, can, ["CASH_ALL_BOXES", "day.CashBoxID == boxId", "IsBoxCustodianAsync"])
        in_order(self, proc(read("src/vba/modCash.bas"), "CanUseBox"), ["CASH_ALL_BOXES", "ActingCashBoxID()", "IsBoxCustodian"])
        self.assertIn("day?.CashBoxID ?? await Sales.CurrentCashBoxAsync", method(code, "public async Task<bool> ClosingAllowedAsync"))
        self.assertIn("ClosingAllowedAsync(db, user.EmployeeID, c.CashBoxID, user.RepDay)", code)

    def test_the_documents_of_the_office_run_as_the_rep(self):
        for page, call in (("Sales/PosPage.razor", "Sales.PostSaleAsync(RepDay.Apply("),
                           ("Office/SalesReturnsPage.razor", "Sales.PostSalesReturnAsync(RepDay.Apply("),
                           ("Sales/PaymentsPage.razor", "Sales.PostPaymentAsync(RepDay.Apply("),
                           ("Office/CashClosingPage.razor", "Treasury.PostCashClosingAsync(RepDay.Apply(")):
            with self.subTest(page=page):
                self.assertIn(call, read("web/src/RetailStore.UI/Pages/" + page))
        pos = read("web/src/RetailStore.UI/Pages/Sales/PosPage.razor")
        self.assertEqual(pos.count("RepDay.Day)"), 4)          # the price and the search of the rep of the day (SessionPrice)
        self.assertIn("RepDay.Stop", read("web/src/RetailStore.UI/Layout/MainLayout.razor"))


class PagesTests(unittest.TestCase):
    def test_work_pages_api_and_templates(self):
        pages = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        self.assertIn('new("rep-day", "frmRepDay"', pages)
        self.assertIn('new("rep-visits", "frmRepVisits"', pages)
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        for route in ("rep-day", "rep-visits", "route-stops", "rep-prices"):
            self.assertIn(f'("{route}", Icons.Material.Outlined.', nav)
        page, visits = read(PAGE), read(VISITS)
        self.assertIn('@page "/rep-day"', page)
        self.assertIn('@page "/rep-visits"', visits)
        self.assertIn("<DocLifecycle", page)
        self.assertIn("<FilterPanel", visits)
        for text in (page, visits):
            self.assertIn("OpenProblemAsync(", text)
            self.assertNotIn("style=", text)
            self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
        for ask in ("إغلاق يوم المندوب؟ لا يُفتح بعد إغلاقه.", "حذف يوم المندوب؟"):
            self.assertIn(ask, page)
            self.assertIn(ask, read("src/vba/modVanSales.bas"))
        self.assertIn("حذف الزيارة؟", visits)
        api = read("web/src/RetailStore.Web/Api/RepOfficeApi.cs")
        for name in ("ListRepDays", "GetRepDay", "OpenRepDay", "LoadRepDay", "UnloadRepDay", "CountRepDay", "SettleRepDay",
                     "DeleteRepDay", "ListRepVisits", "PlanVisits", "AddVisit", "RecordVisit", "DeleteVisit"):
            self.assertIn(f'.WithName("{name}")', api)
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), len(re.findall(r"\.WithSummary\(", api)))
        endpoints = read("web/src/RetailStore.Web/Api/ApiEndpoints.cs")
        self.assertIn('MapScreen(secured, ScreenSpecs.RouteStops, "REP_ROUTES")', endpoints)
        self.assertIn('MapScreen(secured, ScreenSpecs.RepPrices, "REP_ROUTES")', endpoints)

    def test_a_load_opens_its_transfer_for_its_lines(self):
        transfers = read("web/src/RetailStore.UI/Pages/Stock/TransfersPage.razor")
        self.assertIn('[SupplyParameterFromQuery(Name = "id")]', transfers)
        self.assertIn("Stock.SaveTransferLinesAsync(", transfers)
        self.assertIn('[SupplyParameterFromQuery(Name = "id")]', read("web/src/RetailStore.UI/Pages/Stock/StockCountPage.razor"))


if __name__ == "__main__":
    unittest.main()
