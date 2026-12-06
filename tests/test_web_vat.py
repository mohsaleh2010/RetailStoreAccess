"""Plan 8, batch 8G-2 (docs/101-Web-VAT-Return.md): the VAT return on the web.
  * VatService answers with the messages of modVat, in their order (CanVat, WriteVatDraft, DeleteVatDraft, FileVatReturn,
    UnfileVatReturn, PayVatReturn, CancelVatPayment);
  * the boxes are those of VatBoxRows / VatBoxCaption: the 16 of the Saudi return and the 14 of the Egyptian form 10, the same as
    queries.VAT_LAYOUT_SA / VAT_LAYOUT_EG of the printed return;
  * the page /vat-return keeps the questions and texts of frmVatReturn, its print the figures saved, and the API names every
    operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/VatTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

import queries  # noqa: E402
from test_currency import proc  # noqa: E402
from test_web_cheques import method  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SERVICE = "web/src/RetailStore.Data/Services/VatService.cs"
PAGE = "web/src/RetailStore.UI/Pages/Accounting/VatReturnPage.razor"
PRINT = "web/src/RetailStore.UI/Pages/Accounting/VatReturnPrintPage.razor"
WORK = "web/src/RetailStore.UI/Services/WorkPages.cs"


def vat(name):
    return proc(read("src/vba/modVat.bas"), name)


def csharp_list(code, name):
    block = code[code.index(name):]
    block = block[block.index("[") + 1:block.index("];")]
    return re.findall(r'"([^"]*)"', block)


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_the_module(self):
        code = read("src/vba/modVat.bas")
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 40)
        for m in messages:
            with self.subTest(m):
                self.assertIn(m, code)

    def test_the_rules_keep_their_order(self):
        code = read(SERVICE)
        steps = ["نهاية الفترة قبل بدايتها.", "الإقرار معتمد: لا تتغير قيمه.", "الفترة تتداخل مع الإقرار ",
                 "الرصيد الدائن المرحَّل لا يكون سالبًا.", '"VAT-"', '"VAT_DRAFT"', '"VAT_EDIT"']
        in_order(self, method(code, "private static async Task<(string Message, int Id)> WriteDraftAsync"), steps)
        in_order(self, vat("WriteVatDraft"), steps)
        steps = ["الإقرار غير موجود أو معتمد بالفعل.", "يُعتمد الإقرار بعد انتهاء فترته", "تاريخ الاعتماد بعد اليوم.",
                 "ClosedPeriodProblem", "يوجد إقرار معتمد بعد هذه الفترة (", "Sync", "تعذر إنشاء قيد التسوية:", '"VAT_FILE"']
        in_order(self, method(code, "public async Task<string> FileAsync"), ["CanVatAsync"] + steps)
        in_order(self, vat("FileVatReturn"), ["CanVat"] + steps)
        steps = ["الإقرار غير معتمد.", "اكتب سبب إلغاء الاعتماد في الملاحظات.", "الإقرار مسدد: ألغِ السداد أولًا.",
                 "ألغِ اعتماد الإقرار اللاحق (", "ClosedPeriodProblem", "Sync", '"VAT_UNFILE"']
        in_order(self, method(code, "public async Task<string> UnfileAsync"), ["CanVatAsync"] + steps)
        in_order(self, vat("UnfileVatReturn"), ["CanVat"] + steps)
        in_order(self, method(code, "public async Task<string> FileAsync"), ["WriteDraftAsync", 'row.Status = "FILED"', "SyncAsync"])
        in_order(self, vat("FileVatReturn"), ["WriteVatDraft", "SET Status = 'FILED'", "SyncJournal"])
        steps = ["اعتمد الإقرار أولًا، ثم سجّل السداد.", "لا توجد ضريبة مستحقة للسداد", "المبلغ المسدد بين 0.01 و ",
                 "تاريخ السداد قبل تاريخ اعتماد الإقرار (", "تاريخ السداد بعد اليوم.", "PaymentAccountProblem",
                 "ClosedPeriodProblem", "ClosedPeriodProblem", "Sync", '"VAT_PAY"']
        in_order(self, method(code, "public async Task<string> PayAsync"), ["CanVatAsync"] + steps)
        in_order(self, vat("PayVatReturn"), ["CanVat"] + steps)
        steps = ["لا يوجد سداد مسجل لهذا الإقرار.", "ClosedPeriodProblem", "Sync", '"VAT_UNPAY"']
        in_order(self, method(code, "public async Task<string> CancelPaymentAsync"), ["CanVatAsync"] + steps)
        in_order(self, vat("CancelVatPayment"), ["CanVat"] + steps)
        in_order(self, method(code, "public async Task<string> DeleteDraftAsync"),
                 ["CanVatAsync", "تُحذف المسودة فقط.", '"VAT_DELETE"'])
        for m in ("لا تملك صلاحية الإقرار الضريبي.", '"VAT_RETURN"', "الحفظ والاعتماد", "تسجيل السداد", "الحذف وإلغاء الاعتماد",
                  " في شاشة الإقرار الضريبي."):
            self.assertIn(m, method(code, "public async Task<string> CanVatAsync"))
            self.assertIn(m, vat("CanVat"))

    def test_the_boxes_are_those_of_the_return(self):
        code = read(SERVICE)
        for name, layout, const in (("CaptionsSA", queries.VAT_LAYOUT_SA, "VAT_KEYS_SA"),
                                    ("CaptionsEG", queries.VAT_LAYOUT_EG, "VAT_KEYS_EG")):
            with self.subTest(name):
                self.assertEqual(csharp_list(code, "public static readonly string[] " + name), [c for _, c in layout])
                keys = csharp_list(code, "public static readonly string[] Keys" + name[-2:])
                self.assertEqual(keys, [k for k, _ in layout])
                vba_keys = re.search(const + r' As String = "([^"]+)"', read("src/vba/modVat.bas")).group(1).split(",")
                self.assertEqual(keys, vba_keys)
        for _, caption in queries.VAT_LAYOUT_SA + queries.VAT_LAYOUT_EG:
            self.assertIn(f'"{caption}"', read("src/vba/modVat.bas"))
        self.assertIn("public const int Settlement = 2250;", code)
        self.assertIn('"qryVatReturnTotals"', code)
        for part in ("1300, 1400, 1410, 1420, 1430, 1500, 1600", "140001", "149999", "1100", "Level2Code"):
            self.assertIn(part, code)
            self.assertIn(part, vat("VatPaymentAccountProblem"))

    def test_the_screen_texts_are_those_of_the_access_screen(self):
        work = read(WORK)
        block = work[work.index("public const string VatPeriodMissing"):work.index("public static string PaymentTypeName")]
        code = read("src/vba/modVat.bas") + read("tools/forms_journal.py")
        for m in re.findall(r'"([^"]*[؀-ۿ][^"]*)"', block):
            with self.subTest(m):
                self.assertIn(m, code)


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        work = read(WORK)
        self.assertIn('new("vat-return", "frmVatReturn"', work)
        self.assertIn('("vat-return", Icons.Material.Outlined.', read("web/src/RetailStore.UI/Layout/NavGroups.cs"))
        page, printed = read(PAGE), read(PRINT)
        self.assertIn('@page "/vat-return"', page)
        self.assertIn('@page "/vat-return/{Id:int}/print"', printed)
        for text in (page, printed):
            self.assertIn("OpenProblemAsync(", text)
            self.assertNotIn("style=", text)
            self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
        self.assertIn("<PageHeader", page)
        self.assertIn("<PrintSheet", printed)
        self.assertIn("ConfirmDialog.AskAsync(", page)
        for call in ("CalculateAsync", "ShowAsync", "SaveDraftAsync", "DeleteDraftAsync", "FileAsync", "UnfileAsync", "PayAsync",
                     "CancelPaymentAsync", "HistoryAsync", "PayAccountsAsync"):
            self.assertIn("Vat." + call + "(", page)
        # after the filing the screen offers to close the period (VatFile)
        in_order(self, method(page, "private async Task File()"),
                 ["VatFiledDateMissing", "AskFileVat", "EnsureSaved", "Vat.FileAsync", "VatFiledText", '"PERIOD_CLOSE"',
                  "Fiscal.ClosePeriodAsync"])
        in_order(self, vat("VatFile"), ["أدخل تاريخ اعتماد الإقرار", "اعتماد الإقرار؟", "EnsureSaved", "FileVatReturn",
                                         "تم اعتماد الإقرار ", '"PERIOD_CLOSE"', "ClosePeriod("])
        self.assertIn("Vat.PrintAsync(", printed)
        api = read("web/src/RetailStore.Web/Api/VatApi.cs")
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 11)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 11)
        self.assertIn("VatApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        self.assertIn("services.AddScoped<VatService>()", read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs"))


if __name__ == "__main__":
    unittest.main()
