"""Plan 8, batch 8D-1 (docs/94-Web-Orders.md): customer orders and purchase orders with the purchase suggestion on the web.
  * SalesOrderService / PurchaseOrderService answer with the messages of modSalesOrders / modPurchaseOrders, in their order;
  * the approval of a customer order checks the free stock (the stock less the other open orders) as ApproveSalesOrder;
  * the purchase suggestion makes one draft per active supplier as CreateSuggestedOrders and counts SuggestQty the same way;
  * the pages are template G (DocLifecycle) and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/OrderTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, HERE)

import purchase_order_reference as PO  # noqa: E402
from test_currency import proc  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SALES = "web/src/RetailStore.Data/Services/SalesOrderService.cs"
BUYS = "web/src/RetailStore.Data/Services/PurchaseOrderService.cs"


def method(code, name, end):
    return code[code.index(name):code.index(end, code.index(name) + len(name))]


class MessagesTests(unittest.TestCase):
    def test_the_orders_speak_as_access(self):
        vba = "".join(read(f"src/vba/{m}.bas") for m in ("modSalesOrders", "modPurchaseOrders", "modStockNotes", "modWarehouses",
                                                         "modPurchases"))
        for path in (SALES, BUYS):
            messages = arabic_literals(read(path))
            self.assertGreater(len(messages), 15, path)
            for m in messages:
                with self.subTest(path=path, message=m):
                    self.assertIn(m, vba)


class OrderTests(unittest.TestCase):
    def test_approve_follows_approve_sales_order(self):
        part = method(read(SALES), "public async Task<StockResult> ApproveAsync", "public async Task<StockResult> PrepareAsync")
        in_order(self, part, ["PermissionAsync", "تُعتمد الطلبية وهي مسودة.", "العميل غير موجود أو غير نشط.", "WarehouseProblemAsync",
                              "LinesProblemAsync", "أضف الأصناف وكمياتها أولًا.", "اعتماد الطلبية وحجز كمياتها", "CheckStockAsync",
                              "\"APPROVED\"", "\"SALES_ORDER_APPROVE\""])
        vba = proc(read("src/vba/modSalesOrders.bas"), "ApproveSalesOrder")
        in_order(self, vba, ["HasPermission(\"SALES_ORDERS\")", "تُعتمد الطلبية وهي مسودة.", "العميل غير موجود أو غير نشط.",
                             "WarehouseProblem(wh)", "SalesOrderLineProblem", "أضف الأصناف وكمياتها أولًا.", "CheckStockAvailable",
                             "'APPROVED'"])

    def test_unapprove_checks_the_status_before_the_notes(self):
        for path, vba_mod, vba_proc in ((SALES, "modSalesOrders", "UnapproveSalesOrder"),
                                        (BUYS, "modPurchaseOrders", "UnapprovePurchaseOrder")):
            with self.subTest(path):
                part = method(read(path), "public async Task<StockResult> UnapproveAsync", "public async Task<StockResult> CancelAsync")
                vba = proc(read(f"src/vba/{vba_mod}.bas"), vba_proc)
                msgs = sorted(arabic_literals(part), key=part.index)
                self.assertGreaterEqual(len(msgs), 2)
                in_order(self, vba, msgs)

    def test_the_suggestion_follows_create_suggested_orders(self):
        part = method(read(BUYS), "public async Task<SuggestResult> CreateSuggestedOrdersAsync", "\n    }\n")
        in_order(self, part, ["PermissionAsync", "اختر المخزن الذي يستلم.", "BeginTransactionAsync", "PartyIsActiveAsync(db, \"RECEIPT\"",
                              "اقتراح الشراء", "CommitAsync", "\"PURCHASE_SUGGEST\""])
        vba = proc(read("src/vba/modPurchaseOrders.bas"), "CreateSuggestedOrders")
        in_order(self, vba, ["HasPermission(\"PURCHASE_ORDERS\")", "اختر المخزن الذي يستلم.", "ws.BeginTrans",
                             "ORDER BY q.SupplierID, q.ProductID", "NotePartyIsActive(\"RECEIPT\"", "اقتراح الشراء"])

    def test_suggest_qty_is_that_of_the_mirror(self):
        code = read(BUYS)
        self.assertIn("public static decimal SuggestQty(", code)
        # the cases the xUnit test checks against the C#: the mirror gives the same
        self.assertEqual(PO.suggest_qty(2, 0, 5, 0), 8)
        self.assertEqual(PO.suggest_qty(6, 0, 5, 0), 0)
        self.assertEqual(PO.suggest_qty(0, 0, 3, 7), 7)


class PagesTests(unittest.TestCase):
    def test_work_pages_and_api(self):
        pages = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        self.assertIn('new("sales-orders", "frmSalesOrder"', pages)
        self.assertIn('new("purchase-orders", "frmPurchaseOrder"', pages)
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        self.assertIn('("sales-orders", Icons.Material.Outlined.', nav)
        self.assertIn('("purchase-orders", Icons.Material.Outlined.', nav)
        sales = read("web/src/RetailStore.UI/Pages/Sales/SalesOrdersPage.razor")
        buys = read("web/src/RetailStore.UI/Pages/Purchases/PurchaseOrdersPage.razor")
        self.assertIn("SalesOrderService.OrderForm", sales)
        self.assertIn("PurchaseOrderService.OrderForm", buys)
        self.assertIn("CreateSuggestedOrdersAsync", buys)
        for text in (sales, buys):
            self.assertIn("<PageHeader", text)
            self.assertIn("<DocLifecycle", text)
            self.assertIn("OpenProblemAsync(", text)
            self.assertNotIn("style=", text)
            self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
        api = read("web/src/RetailStore.Web/Api/OrdersApi.cs")
        for name in ("ListSalesOrders", "CreateSalesOrder", "ApproveSalesOrder", "CancelSalesOrder", "CreateOrderDeliveryNote",
                     "DeleteSalesOrder", "ListPurchaseOrders", "PurchaseSuggestion", "CreateSuggestedPurchaseOrders",
                     "ApprovePurchaseOrder", "CreateOrderReceiptNote", "DeletePurchaseOrder"):
            self.assertIn(f'.WithName("{name}")', api)
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), len(re.findall(r"\.WithSummary\(", api)))
        self.assertIn("OrdersApi.Map(secured);", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))


if __name__ == "__main__":
    unittest.main()
