"""Plan 8, phase 8F-2 (docs/97): the stock documents on the web.
  * StockDocsService keeps the messages of modStockDocs / modStockNotes / modPurchases / modPurchaseScreens / modSalesOrders /
    modPurchaseOrders word for word, and the checks of each posting in the order of Access;
  * the stock counts, the issue / receipt vouchers and the delivery / receipt notes are document kinds of the 8E engine with
    their list, record, new and edit pages, converted in web_nav (DONE in 8F with the master data of 8F-1);
  * CountRefreshSystem (Access) refreshes the recorded quantity of the counted warehouse (AvailableQty), never
    Products.CurrentQuantity (every warehouse): a branch count showed the stock of all the warehouses."""
import glob
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "tools"))

import web_nav  # noqa: E402


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8-sig") as f:
        return f.read()


SERVICE = read("web", "src", "RetailStore.Data", "Services", "StockDocsService.cs")
VBA = {os.path.basename(p)[:-4]: read("src", "vba", os.path.basename(p)) for p in glob.glob(os.path.join(ROOT, "src", "vba", "*.bas"))}
ARABIC = re.compile(r'"([^"\n]*[\u0600-\u06ff][^"\n]*)"')


def vba_function(module, name):
    text = VBA[module]
    start = text.index(f"Public Function {name}(")
    return text[start:text.index("\nEnd Function", start)]


def cs_method(name):
    start = SERVICE.index(f" {name}(")
    end = SERVICE.find("\n    public ", start + 1)
    return SERVICE[start:end if end > 0 else len(SERVICE)]


def first_positions(body, messages):
    """The messages in the order the body names them first."""
    found = [(body.find(m), m) for m in messages if body.find(m) >= 0]
    return [m for _, m in sorted(found)]


class MessageTests(unittest.TestCase):

    def test_every_message_is_the_text_of_access(self):
        vba = "".join(VBA.values())
        for text in sorted(set(ARABIC.findall(SERVICE))):
            with self.subTest(text):
                # a message with a line break is two literals in C# (vbCrLf in VBA)
                self.assertIn(text.replace("\\n", "").strip(), vba)

    def check_order(self, module, function, method, messages):
        vba = first_positions(vba_function(module, function), messages)
        cs = first_positions(cs_method(method), messages)
        self.assertEqual(vba, messages, "the VBA order")
        self.assertEqual(cs, messages, "the C# order")

    def test_the_voucher_posting_checks_in_the_order_of_access(self):
        self.check_order("modStockDocs", "PostStockDocument", "PostDocumentAsync",
                         ["السند غير موجود أو تم ترحيله.", "الجهة غير موجودة أو غير نشطة.", "أضف الأصناف وكمياتها أولًا.", "الصرف المخزني"])
        self.check_order("modStockDocs", "UnpostStockDocument", "UnpostDocumentAsync",
                         ["السند ليس مُرحَّلًا.", "إلغاء ترحيل سند الاستلام"])

    def test_the_note_posting_checks_in_the_order_of_access(self):
        self.check_order("modStockNotes", "PostStockNote", "PostNoteAsync",
                         ["الإذن غير موجود أو تم ترحيله.", "أضف الأصناف وكمياتها أولًا.", "إذن التسليم"])
        self.check_order("modStockNotes", "UnpostStockNote", "UnpostNoteAsync",
                         ["صدرت فاتورة هذا الإذن، فلا يُلغى ترحيله. اعمل مرتجعًا للفاتورة.", "الإذن ليس مُرحَّلًا.", "إلغاء ترحيل إذن الاستلام"])

    def test_the_count_and_the_manual_move_in_the_order_of_access(self):
        self.check_order("modPurchases", "CreateStockCount", "CreateCountAsync",
                         ["يوجد جرد مفتوح لهذا المخزن (", "لا توجد منتجات نشطة للجرد في هذا الاختيار."])
        self.assertIn('NoCountPermission = "لا تملك صلاحية الجرد."', SERVICE)    # checked first, by the screen permission
        self.check_order("modPurchases", "PostManualStock", "PostManualStockAsync",
                         ["لا تملك صلاحية تعديل المخزون يدويًا.", "اختر المنتج.", "الكمية يجب أن تكون أكبر من صفر.", "التكلفة لا يمكن أن تكون سالبة.",
                          "اكتب سبب الحركة في الملاحظات", "نوع الحركة غير متاح للإدخال اليدوي."])

    def test_the_order_checks_of_a_note_are_those_of_the_orders(self):
        body = cs_method("OrderNoteProblemAsync")
        for module, function in (("modSalesOrders", "OrderNoteProblem"), ("modPurchaseOrders", "PurchaseOrderNoteProblem")):
            for text in ARABIC.findall(vba_function(module, function)):
                with self.subTest(text):
                    self.assertIn(text, body)


class PageTests(unittest.TestCase):

    def test_the_kinds_have_their_pages_and_are_converted(self):
        pages = "".join(read(*p.split("/")) for p in (
            "web/src/RetailStore.UI/Pages/Documents/DocListPage.razor", "web/src/RetailStore.UI/Pages/Documents/DocRecordPage.razor",
            "web/src/RetailStore.UI/Pages/Stock/StockVoucherPage.razor", "web/src/RetailStore.UI/Pages/Stock/StockCountPage.razor"))
        for route in ("stock-counts", "stock-documents", "stock-notes"):
            with self.subTest(route):
                self.assertIn(f'@page "/{route}"', pages)
                self.assertIn(f'@page "/{route}/{{Id:int}}"', pages)
                self.assertIn(f'@page "/{route}/new"', pages)
        self.assertIn('@page "/stock-counts/{Id:int}/count"', pages)
        self.assertIn('@page "/stock-documents/{Id:int}/edit"', pages)
        self.assertIn('@page "/stock-notes/{Id:int}/edit"', pages)
        for form in ("frmStockCount", "frmStockDocument", "frmStockNote"):
            with self.subTest(form):
                self.assertEqual(web_nav.DONE[form], "8و")
                self.assertEqual(web_nav.CONVERSION[form][3], "StockDocsService")
        # the master data of 8F-1 are finished too
        for form in ("frmCategories", "frmCurrencyRates", "frmCashBoxUsers"):
            self.assertEqual(web_nav.DONE[form], "8و")

    def test_the_drafts_and_the_costs(self):
        rules = read("web", "src", "RetailStore.Domain", "Lists", "ListRules.cs")
        self.assertIn('["STOCK_DOC"]', rules)
        self.assertIn('["STOCK_NOTE"]', rules)
        voucher = read("web", "src", "RetailStore.UI", "Pages", "Stock", "StockVoucherPage.razor")
        count = read("web", "src", "RetailStore.UI", "Pages", "Stock", "StockCountPage.razor")
        self.assertIn("ScopeAsync", voucher)       # costs and purchase prices with VIEW_COST, a document of his warehouse only
        self.assertIn("scope.Sees(", voucher)
        self.assertIn("scope.Sees(", count)
        self.assertIn("@if (canCost)", count)


class CountRefreshTests(unittest.TestCase):

    def test_the_refresh_reads_the_stock_of_the_counted_warehouse(self):
        body = VBA["modPurchaseScreens"]
        body = body[body.index("Public Sub CountRefreshSystem("):]
        body = body[:body.index("\nEnd Sub")]
        self.assertIn("AvailableQty(rs!ProductID, warehouse)", body)
        self.assertIn("SELECT WarehouseID FROM StockCounts", body)
        code = "\n".join(line.split("'")[0] for line in body.splitlines())
        self.assertNotIn("CurrentQuantity", code)


if __name__ == "__main__":
    unittest.main()
