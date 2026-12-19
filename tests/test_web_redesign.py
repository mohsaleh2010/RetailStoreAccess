"""Plan 8, phase 8E (docs/95): the web pages rebuilt on the list / record / form patterns of 8C.
  * every document kind of DocumentListService names an Access form of SCREEN_LIST and its routes have pages;
  * every form page keeps a draft of a kind of ListRules.DraftKinds and checks the permission of its Access form;
  * the POS /pos is the invoice design (decision 7 of docs/89 section 9): ErpFormPage + LineEditor, still SalesService;
  * the old pages are gone and every form of phase 8E is marked converted in the conversion table;
  * the Arabic texts written in the C# code of the pages live in DocTexts (test_web checks they have English);
  * every projection of the document lists sets every member of DocFlat (EF Core cannot translate a filter on a member
    a projection leaves out: the warehouse scope of the purchases failed so)."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..")
sys.path.insert(0, os.path.join(ROOT, "tools"))

import schema  # noqa: E402
import web_nav  # noqa: E402

UI = os.path.join(ROOT, "web", "src", "RetailStore.UI")


def read(*parts):
    with open(os.path.join(ROOT, *parts), encoding="utf-8-sig") as f:
        return f.read()


def pages():
    out = {}
    for base, _, files in os.walk(os.path.join(UI, "Pages")):
        for f in files:
            if f.endswith(".razor"):
                with open(os.path.join(base, f), encoding="utf-8-sig") as h:
                    out[os.path.relpath(os.path.join(base, f), UI)] = h.read()
    return out


def routes(all_pages):
    return {m for text in all_pages.values() for m in re.findall(r'@page "/([^"]*)"', text)}


LIST_SERVICE = read("web", "src", "RetailStore.Data", "Services", "DocumentListService.cs")


class DocumentKindTests(unittest.TestCase):

    def kinds(self):
        body = LIST_SERVICE[LIST_SERVICE.index("public static readonly IReadOnlyList<DocKindSpec> All"):]
        return re.findall(r'new\((\w+),\s*"(frm\w+)",\s*"[^"]*",\s*"[^"]*",\s*"([^"]*)",\s*"([^"]*)",\s*(?:"([^"]*)"|null)', body)

    def test_every_kind_names_a_screen_and_its_routes_have_pages(self):
        kinds = self.kinds()
        self.assertEqual(len(kinds), 15)   # 8F-2 added the counts, the stock vouchers and the notes (docs/97)
        screens = {s[0] for s in schema.SCREEN_LIST}
        have = routes(pages())
        for key, form, list_route, record_route, new_route in kinds:
            with self.subTest(key):
                self.assertIn(form, screens)
                self.assertIn(list_route, have)
                self.assertIn(record_route + "{Id:int}", have)
                if new_route:
                    self.assertIn(new_route, have)

    def test_every_projection_sets_every_member(self):
        flat = LIST_SERVICE[LIST_SERVICE.index("public sealed class DocFlat"):LIST_SERVICE.index("public static class DocumentKinds")]
        members = set(re.findall(r"public \S+ (\w+) \{ get; init; \}", flat))
        blocks = re.findall(r"select new DocFlat\s*\{(.*?)\n\s*\},", LIST_SERVICE, re.S)
        self.assertEqual(len(blocks), 14)   # the transfers between boxes are read from the cash vouchers
        for i, block in enumerate(blocks):
            with self.subTest(i):
                self.assertEqual(members - set(re.findall(r"\b(\w+) = ", block)), set())


class FormPageTests(unittest.TestCase):

    def test_every_form_page_keeps_a_draft_of_a_known_kind_and_checks_its_form(self):
        kinds = set(re.findall(r'\["(\w+)"\] = "', read("web", "src", "RetailStore.Domain", "Lists", "ListRules.cs")))
        forms = [(p, t) for p, t in pages().items() if "<ErpFormPage" in t]
        self.assertGreaterEqual(len(forms), 10)
        for path, text in forms:
            with self.subTest(path):
                for kind in re.findall(r'DraftKind="([A-Z_]+)"', text):
                    self.assertIn(kind, kinds)
                self.assertIn("OpenProblemAsync", text)

    def test_the_pos_is_the_invoice_design_on_the_sales_service(self):
        pos = read("web", "src", "RetailStore.UI", "Pages", "Sales", "PosPage.razor")
        self.assertIn('@page "/pos"', pos)
        for mark in ("<ErpFormPage", "<LineEditor", 'DraftKind="SALE"', "rs-invoice-head", "rs-invoice-totals",
                     "PostSaleAsync", '"frmPOS"'):
            with self.subTest(mark):
                self.assertIn(mark, pos)
        self.assertNotIn("pos-touch", routes(pages()))   # the touch design is 8G (decision 7)

    def test_the_old_pages_are_gone(self):
        names = {os.path.basename(p) for p in pages()}
        for old in ("JournalPage.razor", "PurchasesListPage.razor", "PurchaseViewPage.razor", "PaymentsPage.razor",
                    "SupplierPaymentsPage.razor", "SalesReturnsPage.razor", "PurchaseReturnsPage.razor", "CashVouchersPage.razor",
                    "BankTxPage.razor", "TransfersPage.razor", "ManualEntriesPage.razor"):
            with self.subTest(old):
                self.assertNotIn(old, names)
        self.assertFalse(os.path.exists(os.path.join(UI, "Components", "DataScreen.razor")))

    def test_the_forms_of_8e_are_converted(self):
        done = [f for f, phase in web_nav.DONE.items() if phase == "8هـ"]
        self.assertGreaterEqual(len(done), 20)
        for form in done:
            with self.subTest(form):
                self.assertEqual(web_nav.CONVERSION[form][1], "8هـ")
        self.assertIn("8هـ", read("docs", "dev", "Web-Conversion.md"))

    def test_the_texts_of_the_page_code_are_constants(self):
        texts = read("web", "src", "RetailStore.UI", "Services", "DocTexts.cs")
        self.assertIn("public static class DocTexts", texts)
        used = {m for t in pages().values() for m in re.findall(r"DocTexts\.(\w+)", t)}
        used |= set(re.findall(r"DocTexts\.(\w+)", read("web", "src", "RetailStore.UI", "Components", "Erp", "DocRecordView.razor")))
        declared = set(re.findall(r"public const string (\w+) =", texts))
        self.assertEqual(used - declared, set())
        self.assertEqual(declared - used, set(), "remove the unused constants")


if __name__ == "__main__":
    unittest.main()
