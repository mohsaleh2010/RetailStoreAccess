"""Plan 8, batch 8C-1 (docs/92-Web-Stock-Documents.md): the stock issue and receipt vouchers and the stock count on the web.
  * StockDocService answers with the messages of modStockDocs / modPurchases / modPurchaseScreens, in their order;
  * the two pages are work pages with the permission of their Access form, template G, and their API operations exist;
  * frmStockCount's "refresh the recorded quantities" reads the stock of the counted warehouse in Access too (AvailableQty), as
    PostStockCount and the web do (it read Products.CurrentQuantity, the total of every warehouse).
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/StockDocTests.cs), run by tests/test_web.py."""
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

SERVICE = "web/src/RetailStore.Data/Services/StockDocService.cs"


def method(code, name, end):
    return code[code.index(name):code.index(end, code.index(name) + len(name))]


class MessagesTests(unittest.TestCase):
    def test_the_service_speaks_as_access(self):
        vba = "".join(read(f"src/vba/{m}.bas") for m in ("modStockDocs", "modPurchases", "modPurchaseScreens", "modWarehouses"))
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 20)
        for m in messages:
            with self.subTest(m):
                self.assertIn(m, vba)


class OrderTests(unittest.TestCase):
    def setUp(self):
        self.code = read(SERVICE)

    def test_create_follows_create_stock_document(self):
        part = method(self.code, "public async Task<StockResult> CreateDocumentAsync", "public async Task<StockResult> SaveDocumentLinesAsync")
        in_order(self, part, ["DocPermissionAsync", "اختر نوع السند: صرف أو استلام.", "اختر المخزن.", "اختر الجهة.",
                              "LineProblemAsync", "BeginTransactionAsync", "\"STOCK_ISSUE\" : \"STOCK_RECEIPT\"", "\"STOCK_DOC_NEW\"",
                              "CommitAsync"])

    def test_post_follows_post_stock_document(self):
        part = method(self.code, "public async Task<StockResult> PostDocumentAsync", "public async Task<StockResult> UnpostDocumentAsync")
        in_order(self, part, ["DocPermissionAsync", "السند غير موجود أو تم ترحيله.", "WarehouseProblemAsync",
                              "الجهة غير موجودة أو غير نشطة.", "ClosedPeriodProblem(DateTime.Today", "LineProblemAsync",
                              "أضف الأصناف وكمياتها أولًا.", "CheckStockAsync", "BeginTransactionAsync", "TtPartyIssue",
                              "TtPartyReceipt", "recalcAverage: true", "\"POSTED\"", "\"STOCK_DOC_POST\"", "CommitAsync", "SyncJournalAsync"])
        vba = proc(read("src/vba/modStockDocs.bas"), "PostStockDocument")
        in_order(self, vba, ["HasPermission(\"STOCK_DOCS\")", "السند غير موجود أو تم ترحيله.", "WarehouseProblem(wh)",
                             "الجهة غير موجودة أو غير نشطة.", "ClosedPeriodProblem(Date)", "StockDocLineProblem",
                             "أضف الأصناف وكمياتها أولًا.", "CheckStockAvailable", "ws.BeginTrans", "TT_PARTY_ISSUE",
                             "TT_PARTY_RECEIPT", "'POSTED'", "\"STOCK_DOC_POST\""])

    def test_unpost_follows_unpost_stock_document(self):
        part = method(self.code, "public async Task<StockResult> UnpostDocumentAsync", "public async Task<StockResult> DeleteDocumentAsync")
        in_order(self, part, ["DocPermissionAsync", "السند ليس مُرحَّلًا.", "ClosedPeriodProblem(d.DocDate", "إلغاء ترحيل سند الاستلام",
                              "CheckStockAsync", "Audit.Snapshot", "BeginTransactionAsync", "WeightedAverage(", "RemoveRange(moves)",
                              "\"DRAFT\"", "CommitAsync", "\"STOCK_DOC_UNPOST\""])

    def test_the_count_follows_mod_purchases(self):
        create = method(self.code, "public async Task<StockResult> CreateCountAsync", "public async Task<StockResult> SetCountedAsync")
        in_order(self, create, ["CountPermissionAsync", "WarehouseProblemAsync", "يوجد جرد مفتوح لهذا المخزن (",
                                "لا توجد منتجات نشطة للجرد في هذا الاختيار.", "BeginTransactionAsync", "\"STOCK_COUNT\")",
                                "AvailableQtyAsync", "CommitAsync", "\"STOCK_COUNT_OPEN\""])
        post = method(self.code, "public async Task<StockResult> PostCountAsync", "public async Task<StockResult> CancelCountAsync")
        in_order(self, post, ["CountPermissionAsync", "الجرد غير موجود أو تم ترحيله أو إلغاؤه.", "BeginTransactionAsync",
                              "AvailableQtyAsync", "!uncountedAsZero", "ApplyStockMovementAsync", "TtAdjustment", "\"POSTED\"",
                              "CommitAsync", "\"STOCK_COUNT_POST\""])
        self.assertIn("TT_ADJUSTMENT As Long = 7", read("src/vba/modSales.bas"))
        self.assertIn("TtAdjustment = 7", self.code)
        self.assertIn("TT_PARTY_ISSUE As Long = 11", read("src/vba/modStockDocs.bas"))
        self.assertIn("TtPartyIssue = 11", self.code)

    def test_the_refresh_of_a_count_reads_its_warehouse_in_access_too(self):
        vba = proc(read("src/vba/modPurchaseScreens.bas"), "CountRefreshSystem")
        self.assertIn("sysQty = AvailableQty(rs!ProductID, warehouse)", vba)
        self.assertIn("SELECT WarehouseID FROM StockCounts WHERE StockCountID = ", vba)
        self.assertNotIn("CurrentQuantity", vba)
        refresh = method(self.code, "public async Task<StockResult> RefreshCountAsync", "public async Task<StockResult> PostCountAsync")
        self.assertIn("AvailableQtyAsync(db, d.ProductID, c.WarehouseID)", refresh)


class PagesTests(unittest.TestCase):
    def test_work_pages_and_api(self):
        pages = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        self.assertIn('new("stock-documents", "frmStockDocument"', pages)
        self.assertIn('new("stock-count", "frmStockCount"', pages)
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        self.assertIn('("stock-documents", Icons.Material.Outlined.', nav)
        self.assertIn('("stock-count", Icons.Material.Outlined.', nav)
        for page, form in (("StockDocumentsPage.razor", "DocForm"), ("StockCountPage.razor", "CountForm")):
            text = read("web/src/RetailStore.UI/Pages/Stock/" + page)
            with self.subTest(page):
                self.assertIn("<PageHeader", text)
                self.assertIn("<DocLifecycle", text)
                self.assertIn(f"Permissions.OpenProblemAsync(EmployeeId, StockDocService.{form})", text)
                self.assertNotIn("style=", text)
        api = read("web/src/RetailStore.Web/Api/StockDocsApi.cs")
        for name in ("ListStockDocuments", "CreateStockDocument", "PostStockDocument", "UnpostStockDocument", "DeleteStockDocument",
                     "CreateStockCount", "ScanStockCount", "PostStockCount", "CancelStockCount"):
            self.assertIn(f'.WithName("{name}")', api)
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), len(re.findall(r"\.WithSummary\(", api)))
        self.assertIn("StockDocsApi.Map(secured);", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))


if __name__ == "__main__":
    unittest.main()
