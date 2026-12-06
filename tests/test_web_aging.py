"""Plan 8, batch 8F-2 (docs/99-Web-Aging.md): the aging of receivables and payables and the links between payments and invoices
on the web.
  * AgingService answers with the messages of modAging, in their order (KindParts, AllocatePayment, RemoveAllocation);
  * ComputeAsync reads every branch of qryAgingDebits / qryAgingCredits / qryAgingAllocations and leaves the order to
    CustomerAging.Compute (= ComputeAging, already checked against the Python mirror);
  * the pages /aging (template C) and /allocation (template B) keep the messages of the screens, and the API names every
    operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/AgingTests.cs), run by tests/test_web.py."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools"))
sys.path.insert(0, HERE)

from test_currency import proc  # noqa: E402
from test_web_cheques import method  # noqa: E402
from test_web_completion import arabic_literals, in_order, read  # noqa: E402

SERVICE = "web/src/RetailStore.Data/Services/AgingService.cs"
AGING = "web/src/RetailStore.UI/Pages/Accounting/AgingPage.razor"
ALLOCATION = "web/src/RetailStore.UI/Pages/Accounting/AllocationPage.razor"
WORK = "web/src/RetailStore.UI/Services/WorkPages.cs"


def vba(name):
    return proc(read("src/vba/modAging.bas"), name)


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_mod_aging(self):
        code = read("src/vba/modAging.bas")
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 10)
        for m in messages:
            with self.subTest(m):
                self.assertIn(m, code)

    def test_the_screen_messages_are_those_of_the_access_screens(self):
        work = read(WORK)
        block = work[work.index("public const string AgingNoDate"):work.index("public const string Allocated")]
        code = read("src/vba/modAging.bas").replace('" & IIf(frm!cboKind.Value = "C", "عميلًا", "موردًا") & "', "عميلًا")
        for m in re.findall(r'"([^"]*[؀-ۿ][^"]*)"', block):
            with self.subTest(m):
                self.assertIn(m.replace("موردًا", "عميلًا").replace("اختر المورد.", "اختر العميل."), code.replace(
                    '"اختر " & IIf(frm!cboKind.Value = "C", "العميل", "المورد") & "."', '"اختر العميل."'))
        self.assertIn('"تم الربط ("', read("src/vba/modAging.bas"))

    def test_allocate_keeps_its_order(self):
        steps = ["KindProblemAsync", "لا تملك صلاحية الإضافة في شاشة ربط السداد بالفواتير.", "اختر السند.",
                 "اختر فاتورة آجلة عليها متبقٍ.", "السند والفاتورة لطرفين مختلفين.", "المبلغ يجب أن يكون أكبر من صفر.",
                 "الباقي غير المربوط من السند ", "الباقي من الفاتورة بعد ما رُبط بها ومرتجعاتها ", '"ALLOCATE"']
        in_order(self, method(read(SERVICE), "private async Task<string> AllocateAsync(RetailDbContext db"), steps)
        in_order(self, vba("AllocatePayment"), ["KindParts"] + steps[1:-1] + ['"ALLOCATE"'])
        steps = ["KindProblemAsync", "لا تملك صلاحية الحذف في شاشة ربط السداد بالفواتير.", '"UNALLOCATE"']
        in_order(self, method(read(SERVICE), "public async Task<string> RemoveAsync"), steps)
        in_order(self, vba("RemoveAllocation"), ["KindParts"] + steps[1:])

    def test_the_permission_messages_are_those_of_kind_parts(self):
        code = method(read(SERVICE), "private async Task<string> KindProblemAsync", end=";\n")
        for m in ('"CUSTOMER_PAYMENTS"', '"SUPPLIER_PAYMENTS"', "لا تملك صلاحية سندات القبض.", "لا تملك صلاحية سندات الصرف."):
            self.assertIn(m, code)
            self.assertIn(m, vba("KindParts"))

    def test_compute_reads_every_branch_of_the_aging_queries(self):
        import queries as Q
        by_name = {q.name: q.sql for q in Q.QUERIES}
        code = method(read(SERVICE), "public static async Task<List<AgingItem>> ComputeAsync")
        for table in ("SalesInvoices", "SalesReturns", "CustomerPayments", "Cheques", "CustomerAllocations",
                      "PurchaseInvoices", "PurchaseReturns", "SupplierPayments", "SupplierAllocations"):
            with self.subTest(table):
                self.assertTrue(any(table in by_name.get(q, "") for q in
                                    ("qryAgingDebits", "qryAgingCredits", "qryAgingAllocations")), table)
                self.assertIn("db." + table, code)
        self.assertIn("CustomerAging.Compute(", read(SERVICE))
        self.assertIn('"BOUNCED"', code)
        self.assertIn("OpeningBalance", code)


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        work = read(WORK)
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        for route, form in (("aging", "frmAging"), ("allocation", "frmAllocation")):
            self.assertIn(f'new("{route}", "{form}"', work)
            self.assertIn(f'("{route}", Icons.Material.Outlined.', nav)
        aging, allocation = read(AGING), read(ALLOCATION)
        self.assertIn('@page "/aging"', aging)
        self.assertIn('@page "/allocation"', allocation)
        self.assertIn("AgingService.AgingForm", aging)
        self.assertIn("AgingService.AllocationForm", allocation)
        for text in (aging, allocation):
            self.assertIn("OpenProblemAsync(", text)
            self.assertIn("<PageHeader", text)
            self.assertIn('SupplyParameterFromQuery(Name = "party")', text)
            self.assertNotIn("style=", text)
            self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
        for call in ("AllocateAsync", "RemoveAsync", "AutoAllocateAsync", "FreeAsync", "AllocationsAsync", "PartiesAsync"):
            self.assertIn("Aging." + call + "(", allocation)
        self.assertIn("Aging.LogReportAsync(", aging)
        # the proposed amount = the smaller of what is free on the payment and on the invoice (AllocationPicked)
        self.assertIn("Math.Min(p.Free, i.Free)", allocation)
        api = read("web/src/RetailStore.Web/Api/AgingApi.cs")
        for name in ("AgingDocuments", "AgingParties", "PartyAllocations", "AllocatePayment", "RemoveAllocation", "AutoAllocate"):
            self.assertIn(f'.WithName("{name}")', api)
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 6)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 6)
        self.assertIn("AgingApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        self.assertIn("services.AddScoped<AgingService>()", read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs"))


if __name__ == "__main__":
    unittest.main()
