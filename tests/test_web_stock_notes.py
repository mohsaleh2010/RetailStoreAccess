"""Plan 8, batch 8C-2 (docs/93-Web-Stock-Notes-Labels.md): delivery / receipt notes and barcode labels on the web.
  * StockNoteService answers with the messages of modStockNotes / modSalesOrders / modPurchaseOrders, in their order;
    LabelService with those of modLabels;
  * the sale and the purchase of a note (stockNoteId) check the note instead of the stock and move no stock;
  * the barcode of the web is that of modLabels (Vectors.Barcodes from tools/barcode_reference.py);
  * the price of a label and of a touch tile was written "ر.س" in Access: it is the sign of the program currency now
    (modCountry.CurrencySymbol), an Egyptian store printed riyals.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/StockNoteTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, HERE)

import barcode_reference as BARCODE  # noqa: E402
from test_currency import proc  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SERVICE = "web/src/RetailStore.Data/Services/StockNoteService.cs"
LABELS = "web/src/RetailStore.Data/Services/LabelService.cs"


def method(code, name, end):
    return code[code.index(name):code.index(end, code.index(name) + len(name))]


class MessagesTests(unittest.TestCase):
    def test_the_notes_speak_as_access(self):
        vba = "".join(read(f"src/vba/{m}.bas") for m in ("modStockNotes", "modSalesOrders", "modPurchaseOrders", "modWarehouses",
                                                         "modSales", "modPurchases"))
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 15)
        for m in messages:
            with self.subTest(m):
                self.assertIn(m, vba)

    def test_the_labels_speak_as_access(self):
        vba = read("src/vba/modLabels.bas")
        for m in arabic_literals(read(LABELS)):
            if m in ("جنيه", "ريال"):                      # CurrencyWord of modCountry
                continue
            with self.subTest(m):
                self.assertIn(m, vba)

    def test_the_invoice_of_a_note_has_its_messages(self):
        sales = read("web/src/RetailStore.Data/Services/SalesService.cs")
        purchases = read("web/src/RetailStore.Data/Services/PurchaseService.cs")
        self.assertIn("فاتورة إذن التسليم بالوحدة الصغرى للأصناف.", sales)
        self.assertIn("فاتورة إذن الاستلام بالوحدة الصغرى للأصناف.", purchases)
        self.assertIn("فاتورة إذن الاستلام بعملة البرنامج.", purchases)
        vba = read("src/vba/modSales.bas") + read("src/vba/modPurchases.bas")
        for m in ("فاتورة إذن التسليم بالوحدة الصغرى للأصناف.", "فاتورة إذن الاستلام بالوحدة الصغرى للأصناف.",
                  "فاتورة إذن الاستلام بعملة البرنامج."):
            with self.subTest(m):
                self.assertIn(m, vba)


class OrderTests(unittest.TestCase):
    def setUp(self):
        self.code = read(SERVICE)

    def test_post_follows_post_stock_note(self):
        part = method(self.code, "public async Task<StockResult> PostNoteAsync", "public async Task<StockResult> UnpostNoteAsync")
        in_order(self, part, ["PermissionAsync", "الإذن غير موجود أو تم ترحيله.", "WarehouseProblemAsync",
                              "المورد غير موجود أو غير نشط.", "ClosedPeriodProblem(DateTime.Today", "LineProblemAsync",
                              "أضف الأصناف وكمياتها أولًا.", "OrderNoteProblemAsync", "PurchaseOrderNoteProblemAsync",
                              "\"إذن التسليم\"", "CheckStockAsync", "BeginTransactionAsync", "TtDeliveryNote", "TtReceiptNote",
                              "\"POSTED\"", "SyncOrdersAsync", "\"STOCK_NOTE_POST\"", "CommitAsync", "SyncJournalAsync"])
        vba = proc(read("src/vba/modStockNotes.bas"), "PostStockNote")
        in_order(self, vba, ["HasPermission(\"STOCK_NOTES\")", "الإذن غير موجود أو تم ترحيله.", "WarehouseProblem(wh)",
                             "المورد غير موجود أو غير نشط.", "ClosedPeriodProblem(Date)", "StockNoteLineProblem",
                             "أضف الأصناف وكمياتها أولًا.", "OrderNoteProblem", "PurchaseOrderNoteProblem", "CheckStockAvailable",
                             "ws.BeginTrans", "TT_DELIVERY_NOTE", "TT_RECEIPT_NOTE", "'POSTED'", "\"STOCK_NOTE_POST\""])

    def test_the_move_types_are_those_of_access(self):
        vba = read("src/vba/modStockNotes.bas")
        self.assertRegex(vba, r"TT_DELIVERY_NOTE As Long = 13")
        self.assertRegex(vba, r"TT_RECEIPT_NOTE As Long = 14")
        self.assertIn("TtDeliveryNote = 13", self.code)
        self.assertIn("TtReceiptNote = 14", self.code)

    def test_a_sale_of_a_note_checks_the_note_instead_of_the_stock(self):
        sales = read("web/src/RetailStore.Data/Services/SalesService.cs")
        part = method(sales, "public async Task<SaleResult> PostSaleAsync", "BeginTransactionAsync")
        in_order(self, part, ["stockNoteId > 0", "NoteInvoiceProblemAsync(db, stockNoteId, \"DELIVERY\""])
        self.assertIn("MarkNoteInvoicedAsync(db, stockNoteId, inv.SalesInvoiceID, null)", sales)
        purchases = read("web/src/RetailStore.Data/Services/PurchaseService.cs")
        self.assertIn("NoteInvoiceProblemAsync(db, stockNoteId, \"RECEIPT\"", purchases)
        self.assertIn("MarkNoteInvoicedAsync(db, stockNoteId, null, inv.PurchaseInvoiceID)", purchases)
        self.assertIn("أسطر الفاتورة ليست أسطر الإذن.", self.code)
        self.assertIn("أسطر الفاتورة ليست أسطر الإذن.", proc(read("src/vba/modStockNotes.bas"), "NoteInvoiceProblem"))


class BarcodeTests(unittest.TestCase):
    def test_the_vectors_are_those_of_the_mirror(self):
        vectors = read("web/tests/RetailStore.Tests/Generated/Vectors.g.cs")
        for code in ("6281000000014", "4006381333931", "P-1001", "12345"):
            with self.subTest(code):
                self.assertIn(f'("{code}", "{BARCODE.barcode_modules(code)}")', vectors)


class CurrencySymbolTests(unittest.TestCase):
    """A label printed «ر.س» after the price whatever the country: an Egyptian store printed riyals."""

    def test_no_riyal_is_written_in_vba(self):
        for name in sorted(os.listdir(os.path.join(ROOT, "src", "vba"))):
            if not name.endswith(".bas") or name.startswith("modLang") or name == "modBuildSchema.bas":
                continue
            for n, line in enumerate(read(f"src/vba/{name}").splitlines(), 1):
                code = line.split("'", 1)[0] if not line.lstrip().startswith("'") else ""
                with self.subTest(f"{name}:{n}"):
                    self.assertNotIn("ر.س", code)

    def test_the_label_price_takes_the_currency_sign(self):
        self.assertIn("m_symbol = CurrencySymbol()", proc(read("src/vba/modLabels.bas"), "LabelPrice"))
        country = proc(read("src/vba/modCountry.bas"), "CurrencySymbol")
        in_order(self, country, ["FROM Currencies", "CurrencyWord()"])
        self.assertIn("CurrencySymbol()", read("src/vba/modTouchPOS.bas"))
        self.assertIn("db.Currencies", read(LABELS))


class PagesTests(unittest.TestCase):
    def test_work_pages_and_api(self):
        pages = read("web/src/RetailStore.UI/Services/WorkPages.cs")
        self.assertIn('new("stock-notes", "frmStockNote"', pages)
        self.assertIn('new("barcode-labels", "frmBarcodeLabels"', pages)
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        self.assertIn('("stock-notes", Icons.Material.Outlined.', nav)
        self.assertIn('("barcode-labels", Icons.Material.Outlined.', nav)
        notes = read("web/src/RetailStore.UI/Pages/Stock/StockNotesPage.razor")
        self.assertIn("<DocLifecycle", notes)
        self.assertIn("Permissions.OpenProblemAsync(EmployeeId, StockNoteService.NoteForm)", notes)
        labels = read("web/src/RetailStore.UI/Pages/Stock/BarcodeLabelsPage.razor")
        self.assertIn("Labels.OpenProblemAsync(", labels)
        self.assertIn("Labels.PrintAsync(", labels)
        for text in (notes, labels):
            self.assertIn("<PageHeader", text)
            self.assertNotIn("style=", text)
            self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
        api = read("web/src/RetailStore.Web/Api/StockNotesApi.cs")
        for name in ("ListStockNotes", "CreateStockNote", "PostStockNote", "UnpostStockNote", "InvoiceStockNote", "DeleteStockNote",
                     "PrintBarcodeLabels"):
            self.assertIn(f'.WithName("{name}")', api)
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), len(re.findall(r"\.WithSummary\(", api)))
        self.assertIn("StockNotesApi.Map(secured);", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))


if __name__ == "__main__":
    unittest.main()
