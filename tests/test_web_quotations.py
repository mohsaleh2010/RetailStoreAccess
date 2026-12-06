"""Plan 8, batch 8D-2 (docs/95-Web-Quotations.md): customer quotations and their print on the web.
  * QuotationService answers with the messages of modQuotations (and the order rules of modSalesOrders), in their order;
  * a quotation is issued by the invoice engine (InvoiceCalculator = CalcRun) and invoiced through SalesService.PostSaleAsync with
    quotationId (= PostSaleFromCart with QuotationID): its prices are accepted (IsQuotationPrice) and it is marked INVOICED inside
    the sale transaction (MarkQuotationInvoiced);
  * EXPIRED is computed (QuotationStateFor), never stored;
  * the page is template G, the print template P (issued only), and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/QuotationTests.cs), run by tests/test_web.py."""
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

SERVICE = "web/src/RetailStore.Data/Services/QuotationService.cs"
SALES = "web/src/RetailStore.Data/Services/SalesService.cs"
PAGE = "web/src/RetailStore.UI/Pages/Sales/QuotationsPage.razor"
PRINT = "web/src/RetailStore.UI/Pages/Sales/QuotationPrintPage.razor"


def method(code, name, end):
    return code[code.index(name):code.index(end, code.index(name) + len(name))]


def vba(name):
    return proc(read("src/vba/modQuotations.bas"), name)


class MessagesTests(unittest.TestCase):
    def test_the_quotations_speak_as_access(self):
        text = "".join(read(f"src/vba/{m}.bas") for m in ("modQuotations", "modSalesOrders", "modStockNotes", "modSales"))
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 25)
        for m in messages:
            with self.subTest(message=m):
                self.assertIn(m, text)

    def test_the_state_names_are_those_of_access(self):
        for name in ("مسودة", "صادر", "منتهي الصلاحية", "تحوّل إلى طلبية", "تحوّل إلى فاتورة", "رفضه العميل"):
            self.assertIn(f'"{name}"', vba("QuotationStatusName"))
            self.assertIn(f'"{name}"', read(SERVICE))


class OrderTests(unittest.TestCase):
    def test_issue_follows_issue_quotation(self):
        part = method(read(SERVICE), "public async Task<StockResult> IssueAsync", "public async Task<StockResult> UnissueAsync")
        steps = ["يُصدر العرض وهو مسودة.", "العميل غير موجود أو غير نشط.", "تاريخ صلاحية المسودة مضى.", "LineProblem(",
                 "أضف الأصناف وكمياتها أولًا.", "PRICE_OVERRIDE", "InvoiceCalculator.Calc(", "\"ISSUED\"", "\"QUOTATION_ISSUE\""]
        in_order(self, part, steps)
        in_order(self, vba("IssueQuotation"), steps[:4] + ["أضف الأصناف وكمياتها أولًا.", "PRICE_OVERRIDE", "CalcRun(", "'ISSUED'",
                                                          "\"QUOTATION_ISSUE\""])

    def test_convert_problem_follows_access(self):
        part = method(read(SERVICE), "private static async Task<string> ConvertProblemAsync", "\n    }\n")
        msgs = sorted(arabic_literals(part), key=part.index)
        self.assertGreaterEqual(len(msgs), 5)
        for m in msgs:
            self.assertIn(m, vba("QuotationConvertProblem"))

    def test_to_order_follows_quotation_to_order(self):
        part = method(read(SERVICE), "public async Task<StockResult> ToOrderAsync", "public async Task<SaleResult> InvoiceAsync")
        in_order(self, part, ["ConvertProblemAsync", "RepService.LineProblem", "حوّل العرض إلى فاتورة بدل الطلبية.", "SALES_ORDERS",
                              "BeginTransactionAsync", "\"SALES_ORDER_NEW\"", "\"ORDERED\"", "CommitAsync", "\"QUOTATION_ORDER\""])
        in_order(self, vba("QuotationToOrder"), ["QuotationConvertProblem", "SalesOrderLineProblem", "حوّل العرض إلى فاتورة بدل الطلبية."])

    def test_invoice_goes_through_post_sale_with_the_quotation(self):
        part = method(read(SERVICE), "public async Task<SaleResult> InvoiceAsync", "internal static async Task MarkInvoicedAsync")
        in_order(self, part, ["تحتاج صلاحيتي عروض الأسعار ونقطة البيع.", "ConvertProblemAsync", "اختر دفع الفاتورة: نقدي أو آجل.",
                              "\"عرض السعر \"", "PostSaleAsync(user, sale, confirmStock, quotationId: quotationId)", "\"QUOTATION_INVOICE\""])
        in_order(self, vba("InvoiceQuotation"), ["تحتاج صلاحيتي عروض الأسعار ونقطة البيع.", "QuotationConvertProblem",
                                                 "اختر دفع الفاتورة: نقدي أو آجل.", "PostSaleFromCart", "\"QUOTATION_INVOICE\""])

    def test_the_sale_accepts_the_quotation_prices_and_marks_it_inside_its_transaction(self):
        sales = read(SALES)
        self.assertIn("int quotationId = 0", sales)
        post = method(sales, "public async Task<SaleResult> PostSaleAsync", "\n    }\n")
        in_order(self, post, ["IsQuotationPriceAsync(", "PriceChangedAsync(", "BeginTransactionAsync",
                              "QuotationService.MarkInvoicedAsync(db, quotationId", "CommitAsync"])
        vba_sale = proc(read("src/vba/modSales.bas"), "PostSaleFromCart")
        in_order(self, vba_sale, ["IsQuotationPrice(", "BeginTrans", "MarkQuotationInvoiced", "CommitTrans"])

    def test_expired_is_computed(self):
        code = read(SERVICE)
        self.assertIn('status == "ISSUED" && validUntil is { } v && v.Date < today.Date ? "EXPIRED" : status', code)
        self.assertNotIn('Status = "EXPIRED"', code)

    def test_deleting_an_order_gives_its_quotation_back(self):
        part = method(read("web/src/RetailStore.Data/Services/SalesOrderService.cs"), "public async Task<StockResult> DeleteAsync",
                      "\n    }\n")
        self.assertIn('"ISSUED"', part)
        self.assertIn("QuotationOrderDeleted", proc(read("src/vba/modSalesOrders.bas"), "DeleteSalesOrder"))


class PagesTests(unittest.TestCase):
    def test_work_page_api_and_templates(self):
        self.assertIn('new("quotations", "frmQuotation"', read("web/src/RetailStore.UI/Services/WorkPages.cs"))
        self.assertIn('("quotations", Icons.Material.Outlined.', read("web/src/RetailStore.UI/Layout/NavGroups.cs"))
        page, sheet = read(PAGE), read(PRINT)
        self.assertIn('@page "/quotations"', page)
        self.assertIn('@page "/quotations/{Id:int}/print"', sheet)
        self.assertIn("<DocLifecycle", page)
        self.assertIn("<PrintSheet", sheet)
        self.assertIn("<PrintTable", sheet)
        self.assertIn('quote.Status == "DRAFT"', sheet)                     # a draft is not printed
        for text in (page, sheet):
            self.assertIn("QuotationService.QuotationForm", text)
            self.assertIn("OpenProblemAsync(", text)
            self.assertNotIn("style=", text)
            self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
        for ask in ("تحويل العرض إلى طلبية عميل (مسودة في مخزنك)؟", "إنشاء فاتورة البيع من العرض؟", "إعادة العرض لمسودة؟",
                    "تسجيل أن العميل رفض العرض؟", "صدر العرض. طباعته الآن؟"):
            self.assertIn(ask, page)
            self.assertIn(ask, read("src/vba/modQuotations.bas"))
        api = read("web/src/RetailStore.Web/Api/OrdersApi.cs")
        for name in ("ListQuotations", "GetQuotation", "CreateQuotation", "SaveQuotationLines", "IssueQuotation", "UnissueQuotation",
                     "RejectQuotation", "CopyQuotation", "QuotationToOrder", "InvoiceQuotation", "DeleteQuotation"):
            self.assertIn(f'.WithName("{name}")', api)
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), len(re.findall(r"\.WithSummary\(", api)))
        self.assertEqual(len(re.findall(r'\.Needs\("QUOTATIONS", "frmQuotation"', api)), 11)


if __name__ == "__main__":
    unittest.main()
