"""Plan 8, batch 8G-3 (docs/102-Web-Opening-Balances.md): the start-up opening balances on the web.
  * OpeningService answers with the messages of modOpening, in their order (CanOpening, OpeningDateProblem, OpeningAccountProblem,
    SaveOpeningDate, OpeningLineBeforeUpdate, OpeningPartyBeforeUpdate, OpeningStockReady, OpeningStockLineProblem,
    OpeningStockBeforeUpdate, PostOpeningStock, UnpostOpeningStock, ImportOpeningStockRow, ImportOpeningStock);
  * the hints, parts, sides and template columns are those of frmOpeningBalances (tools/forms_opening.py, modOpening);
  * the page /opening-balances keeps the questions and texts of the Access screen, and the API names every operation with its
    permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/OpeningTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import forms_opening  # noqa: E402
from test_currency import proc  # noqa: E402
from test_web_cheques import method  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SERVICE = "web/src/RetailStore.Data/Services/OpeningService.cs"
PAGE = "web/src/RetailStore.UI/Pages/Accounting/OpeningBalancesPage.razor"
WORK = "web/src/RetailStore.UI/Services/WorkPages.cs"
MODULE = "src/vba/modOpening.bas"


def opening(name):
    return proc(read(MODULE), name)


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_the_module_or_the_screen(self):
        code = read(MODULE) + read("tools/forms_opening.py")
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 40)
        for m in messages:
            if m == "السجل غير موجود.":            # the record deleted meanwhile (DataScreenService)
                continue
            with self.subTest(m):
                self.assertIn(m, code)

    def test_the_rules_keep_their_order(self):
        code = read(SERVICE)
        steps = ["أدخل تاريخ بدء التشغيل.", "تاريخ بدء التشغيل لا يكون بعد أول مستند (", "ClosedPeriodProblem", "ClosedPeriodProblem"]
        in_order(self, method(code, "public static async Task<string> OpeningDateProblemAsync"), steps[:2] + ["Closed(day"])
        in_order(self, opening("OpeningDateProblem"), steps)
        steps = ["اختر الحساب.", "1300", "2100", "1400", "OPENING_ACCOUNT", "110001", "120001", "اختر حسابًا فرعيًا"]
        in_order(self, method(code, "public static async Task<string> AccountProblemAsync"),
                 [s.replace("OPENING_ACCOUNT", "OpeningAccount") for s in steps])
        in_order(self, opening("OpeningAccountProblem"), steps)
        in_order(self, method(code, "public async Task<string> SaveDateAsync"),
                 ["CanOpeningAsync", "SyncAsync", "OpeningDateProblemAsync", "CashBoxes", "Banks", "InventoryTransactions",
                  '"OPENING_DATE"'])
        in_order(self, opening("SaveOpeningDate"),
                 ["CanOpening", "SyncJournal", "OpeningDateProblem", "CashBoxes", "Banks", "InventoryTransactions", '"OPENING_DATE"'])
        steps = ["احفظ تاريخ بدء التشغيل أولًا.", "Closed", "AccountProblem", "اكتب المبلغ في المدين أو في الدائن فقط."]
        in_order(self, method(code, "public async Task<string> SaveAccountLineAsync"), ["CanOpeningAsync"] + steps)
        in_order(self, opening("OpeningLineBeforeUpdate"), ["CanOpening"] + steps)
        steps = ["اختر الصنف.", "هذا الصنف لا يتابع المخزون، فليس له رصيد.", "WarehouseProblem", "للصنف حركات في هذا المخزن",
                 "الكمية والتكلفة لا تكونان سالبتين.", "الصنف موجود في سطر آخر لنفس المخزن."]
        in_order(self, method(code, "public static async Task<string> StockLineProblemAsync"), steps)
        in_order(self, opening("OpeningStockLineProblem"), steps)
        in_order(self, method(code, "public async Task<string> SaveStockLineAsync"),
                 ["StockReadyAsync", "هذا الرصيد مرحّل.", "StockLineProblemAsync"])
        in_order(self, opening("OpeningStockBeforeUpdate"), ["OpeningStockReady", "هذا الرصيد مرحّل.", "OpeningStockLineProblem"])
        steps = ["لا توجد أسطر بكمية لم تُرحَّل.", '"STOCK_ADJUST"', "ApplyStockMovement", "تعذر ترحيل الرصيد", '"OPENING_STOCK_POST"']
        in_order(self, method(code, "public async Task<(string Message, int Posted, int Skipped)> PostStockAsync"), ["StockReadyAsync"] + steps)
        post = opening("PostOpeningStock")
        in_order(self, post, ["OpeningStockReady"] + steps[:3] + [steps[4], steps[3]])
        steps = ["للصنف حركات بعد رصيده الافتتاحي", "تعذر إلغاء الترحيل", '"OPENING_STOCK_UNPOST"']
        in_order(self, method(code, "public async Task<string> UnpostStockAsync"), ["StockReadyAsync"] + steps)
        in_order(self, opening("UnpostOpeningStock"), ["OpeningStockReady", steps[0], steps[2], steps[1]])
        steps = ['"EMPTY"', '"BAD"', '"UNKNOWN"', '"POSTED"', '"MOVES"', '"ADDED"', '"UPDATED"']
        in_order(self, method(code, "public static async Task<string> ImportRowAsync"), steps)
        in_order(self, opening("ImportOpeningStockRow"), steps[:5] + ['ImportOpeningStockRow = "ADDED"', 'ImportOpeningStockRow = "UPDATED"'])
        for m in ("لا تملك صلاحية أرصدة بداية التشغيل.", '"OPENING_BALANCES"', " في شاشة أرصدة بداية التشغيل."):
            self.assertIn(m, method(code, "public async Task<string> CanOpeningAsync"))
            self.assertIn(m, opening("CanOpening"))

    def test_the_parts_and_template_are_those_of_the_screen(self):
        code = read(SERVICE)
        self.assertEqual(re.findall(r'"([A-Z]+)"', code[code.index("Parts ="):code.index("];", code.index("Parts ="))]),
                         [k for k, _ in forms_opening.PARTS])
        for key, caption in forms_opening.PARTS:
            self.assertIn(f'"{caption}"', method(code, "public static string PartTitle"))
        titles = re.findall(r'"([^"]+)"', code[code.index("TemplateTitles ="):code.index("];", code.index("TemplateTitles ="))])
        self.assertEqual(titles, re.findall(r"AS \[([^\]]+)\]", opening("OpeningStockTemplateSql")))
        for hint in re.findall(r'"([^"]*[؀-ۿ][^"]*)"', method(code, "public static string HintOf")):
            self.assertIn(hint, opening("OpeningShowPart"))
        sides = code[code.index("public static string SideOf"):code.index("};", code.index("public static string SideOf"))]
        for side in re.findall(r'=> "([^"]+)"', sides):
            self.assertIn(side, read("tools/forms_opening.py"))

    def test_the_screen_texts_are_those_of_the_access_screen(self):
        work = read(WORK)
        block = work[work.index("public const string OpeningDateMissing"):work.index("public const string OpeningTemplateName")]
        code = read(MODULE) + read("tools/forms_opening.py")
        for m in re.findall(r'"([^"]*[؀-ۿ][^"]*)"', block):
            with self.subTest(m):
                self.assertIn(m, code)


class PagesTests(unittest.TestCase):
    def test_page_and_api(self):
        work = read(WORK)
        self.assertIn('new("opening-balances", "frmOpeningBalances"', work)
        self.assertIn('("opening-balances", Icons.Material.Outlined.', read("web/src/RetailStore.UI/Layout/NavGroups.cs"))
        page = read(PAGE)
        self.assertIn('@page "/opening-balances"', page)
        self.assertIn("OpenProblemAsync(", page)
        self.assertNotIn("style=", page)
        self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", page))
        self.assertIn("<PageHeader", page)
        self.assertIn("ConfirmDialog.AskAsync(", page)
        for call in ("SaveDateAsync", "TotalsAsync", "AccountLinesAsync", "SaveAccountLineAsync", "DeleteAccountLineAsync",
                     "PartiesAsync", "SavePartyBalanceAsync", "StockLinesAsync", "SaveStockLineAsync", "DeleteStockLineAsync",
                     "UnpostStockAsync", "FillStockAsync", "PostStockAsync", "ImportStockAsync", "TemplateRowsAsync"):
            self.assertIn("Opening." + call + "(", page)
        in_order(self, method(page, "private async Task SaveDate()"),
                 ["OpeningDateMissing", "AskOpeningDate", "Opening.SaveDateAsync", "OpeningDateSaved"])
        in_order(self, opening("OpeningSaveDate"), ["أدخل تاريخ بدء التشغيل.", "كل الأرصدة الافتتاحية تصبح بتاريخ",
                                                    "SaveOpeningDate", "تم حفظ تاريخ بدء التشغيل."])
        self.assertIn("erp.downloadBytes", page)
        self.assertIn("downloadBytes:", read("web/src/RetailStore.UI.Kit/wwwroot/erp.js"))
        api = read("web/src/RetailStore.Web/Api/OpeningApi.cs")
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 17)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 17)
        self.assertIn("OpeningApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        self.assertIn("services.AddScoped<OpeningService>()", read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs"))


if __name__ == "__main__":
    unittest.main()
