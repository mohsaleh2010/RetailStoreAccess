"""Plan 8, batch 8H-1 (docs/104-Web-Fixed-Assets.md): fixed assets, the monthly depreciation, the revaluations and the transfers on the web.
  * AssetService answers with the messages of modAssets, in their order (CanAssets, AssetAccountProblem, AssetProblem, AssetLocked,
    SaveAsset, DisposeAsset, UndoDisposal, RecordDepreciation, DeleteLastRun, AssetEventProblem, RevalueAsset, TransferAsset and the
    deletes of the last revaluation / transfer);
  * the instalments follow the module (DepreciationFor, FirstMonthDepreciation, MonthlyDepreciation) and the Python mirror (tools/sim.py);
  * the texts of the pages are those of the Access screens (tools/forms_assets.py, modAssets), the pages keep the questions of the
    screens, and the API names every operation with its permission.
The behaviour itself is tested in xUnit (web/tests/RetailStore.Tests/AssetTests.cs), run by tests/test_web.py."""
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

SERVICE = "web/src/RetailStore.Data/Services/AssetService.cs"
PAGES = "web/src/RetailStore.UI/Pages/Accounting/"
WORK = "web/src/RetailStore.UI/Services/WorkPages.cs"
MODULE = "src/vba/modAssets.bas"
ROUTES = (("fixed-assets", "frmAssets", "FixedAssetsPage.razor"), ("depreciation", "frmDepreciation", "DepreciationPage.razor"),
          ("asset-changes", "frmAssetChanges", "AssetChangesPage.razor"))


def assets(name):
    return proc(read(MODULE), name)


class MessagesTests(unittest.TestCase):
    def test_every_message_is_one_of_the_module(self):
        code = read(MODULE)
        messages = arabic_literals(read(SERVICE))
        self.assertGreater(len(messages), 50)
        for m in messages:
            if m == "السجل غير موجود.":            # the record deleted meanwhile (DataScreenService)
                continue
            with self.subTest(m):
                self.assertIn(m, code)

    def test_the_rules_keep_their_order(self):
        code = read(SERVICE)
        steps = ['"FIXED_ASSETS"', "لا تملك صلاحية الأصول الثابتة.", "لا تملك هذه الصلاحية في شاشة ", "الإهلاك الشهري."]
        in_order(self, method(code, "public async Task<string> CanAssetsAsync"), steps)
        in_order(self, assets("CanAssets"), steps)
        steps = ["اختر حساب الأصل.", "Level2Code", "حساب الأصل حساب فرعي من الأصول غير المتداولة (12)، غير مجمع الإهلاك."]
        in_order(self, method(code, "public static async Task<string> AccountProblemAsync"), steps)
        in_order(self, assets("AssetAccountProblem"), steps)
        steps = ["اختر طريقة الإهلاك.", "نسبة القسط المتناقص بين 0% و100%.", "نسبة القسط المتناقص للطريقة المتناقصة فقط.",
                 "اكتب تاريخ الشراء وبداية الإهلاك.", "تاريخ الشراء بعد اليوم.", "بداية الإهلاك قبل شهر الشراء.", "التكلفة أكبر من صفر.",
                 "الضريبة والقيمة المتبقية والإهلاك السابق لا تكون سالبة.", "القيمة المتبقية والإهلاك السابق لا يتجاوزان التكلفة.",
                 "العمر الإنتاجي شهر على الأقل.", '"OPENING"', "الأصل الموجود قبل البرنامج بلا ضريبة مدخلات", '"BANK"',
                 "اختر البنك الذي دُفع منه.", "البنك غير نشط.", '"CASHBOX"', "اختر الصندوق الذي دُفع منه.", "الصندوق غير نشط.",
                 "رصيد الصندوق في ", '"ACCOUNT"', "CounterAccountProblem", "اختر مصدر الشراء.",
                 "الإهلاك السابق للأصول الموجودة قبل البرنامج فقط", "Closed"]
        in_order(self, method(code, "public static async Task<string> AssetProblemAsync"), steps)
        in_order(self, assets("AssetProblem"), steps)
        steps = ["الأصل مستبعد: ألغِ الاستبعاد أولًا.", "على الأصل إعادة تقييم أو نقل", "على الأصل قيود إهلاك", "Closed"]
        in_order(self, method(code, "private static async Task<string> LockedAsync"), steps)
        in_order(self, assets("AssetLocked"), steps)
        in_order(self, method(code, "public async Task<(string Message, int AssetID)> SaveAsync"),
                 ["CanAssetsAsync", "اكتب اسم الأصل.", "LockedAsync", "AssetProblemAsync", '"FIXED_ASSET"', '"FIXED_ASSET_EDIT"', "CostCenterID",
                  "SyncAsync"])
        in_order(self, assets("SaveAsset"), ["CanAssets", "اكتب اسم الأصل.", "AssetLocked", "AssetProblem", '"FIXED_ASSET"',
                                             '"FIXED_ASSET_EDIT"', "SyncJournal"])
        in_order(self, method(code, "public async Task<string> DeleteAsync"), ["CanAssetsAsync", "LockedAsync", '"FIXED_ASSET_DELETE"', "SyncAsync"])
        in_order(self, assets("DeleteAsset"), ["CanAssets", "AssetLocked", '"FIXED_ASSET_DELETE"', "SyncJournal"])
        steps = ["الأصل غير موجود أو مستبعد.", "اكتب تاريخ البيع أو الاستبعاد.", "التاريخ بعد اليوم.", "التاريخ قبل تاريخ الشراء.",
                 "ثمن البيع لا يكون سالبًا.", "اختر أين استُلم ثمن البيع (بنك أو صندوق).", "اختر البنك.", "اختر الصندوق.",
                 "اختر طريقة الاستبعاد.", "اكتب ثمن البيع، أو اختر «استبعاد بدون ثمن».", "الضريبة على ثمن البيع فقط.",
                 "للأصل إهلاك مسجل حتى ", "للأصل إعادة تقييم أو نقل في ", "Closed", "VATRate", '"FIXED_ASSET_DISPOSE"']
        in_order(self, method(code, "public async Task<string> DisposeAsync"), ["CanAssetsAsync"] + steps)
        in_order(self, assets("DisposeAsset"), ["CanAssets"] + steps)
        in_order(self, method(code, "public async Task<string> UndoDisposalAsync"),
                 ["CanAssetsAsync", "الأصل غير مستبعد.", "Closed", '"FIXED_ASSET_UNDISPOSE"'])
        in_order(self, assets("UndoDisposal"), ["CanAssets", "الأصل غير مستبعد.", "Closed", '"FIXED_ASSET_UNDISPOSE"'])
        steps = ["لا توجد أصول ثابتة.", "الشهر التالي للإهلاك هو ", "يُسجَّل إهلاك الشهر في آخر يوم منه أو بعده.", "Closed", '"DEPRECIATION"']
        in_order(self, method(code, "public async Task<(string Message, int RunID)> RecordAsync"), ["CanAssetsAsync"] + steps)
        in_order(self, assets("RecordDepreciation"), ["CanAssets"] + steps)
        steps = ["لا توجد قيود إهلاك.", "في القيد أصل مستبعد بعده", "لأصل في القيد إعادة تقييم أو نقل بعده", "Closed", '"DEPRECIATION_DELETE"']
        in_order(self, method(code, "public async Task<string> DeleteLastRunAsync"), ["CanAssetsAsync"] + steps)
        in_order(self, assets("DeleteLastRun"), ["CanAssets"] + steps)
        steps = ["اختر أصلًا قائمًا (غير مستبعد).", "اكتب التاريخ.", "التاريخ بعد اليوم.", "التاريخ قبل تاريخ الشراء.", "للأصل إهلاك مسجل حتى ",
                 "للأصل إعادة تقييم أو نقل في ", "Closed"]
        in_order(self, method(code, "private static async Task<string> EventProblemAsync"), steps)
        in_order(self, assets("AssetEventProblem"), steps)
        steps = ["القيمة الجديدة أقل من القيمة المتبقية للأصل.", "القيمة الجديدة تساوي القيمة الدفترية ", "العمر الباقي شهر على الأقل.",
                 "LossPart", "SurplusPart", '"ASSET_REVAL"']
        in_order(self, method(code, "public async Task<(string Message, int RevaluationID)> RevalueAsync"), ["CanAssetsAsync", "EventProblemAsync"] + steps)
        in_order(self, assets("RevalueAsset"), ["CanAssets", "AssetEventProblem"] + steps)
        steps = ["الأصل مستبعد: ألغِ الاستبعاد أولًا.", "لا توجد إعادة تقييم للأصل.", "للأصل إهلاك مسجل حتى ",
                 "للأصل نقل في يوم إعادة التقييم أو بعده: احذف النقل أولًا.", "Closed", '"ASSET_REVAL_DELETE"']
        in_order(self, method(code, "public async Task<string> DeleteLastRevaluationAsync"), ["CanAssetsAsync"] + steps)
        in_order(self, assets("DeleteLastRevaluation"), ["CanAssets"] + steps)
        steps = ["الأصل على هذا المركز.", "مركز التكلفة غير نشط.", "DepCenter", '"ASSET_TRANSFER"']
        in_order(self, method(code, "public async Task<(string Message, int TransferID)> TransferAsync"), ["CanAssetsAsync", "EventProblemAsync"] + steps)
        in_order(self, assets("TransferAsset"), ["CanAssets", "AssetEventProblem"] + steps)
        steps = ["الأصل مستبعد: ألغِ الاستبعاد أولًا.", "لا يوجد نقل للأصل.", "للأصل إهلاك مسجل حتى ", "للأصل إعادة تقييم بعد النقل: احذفها أولًا.",
                 "Closed", '"ASSET_TRANSFER_DELETE"']
        in_order(self, method(code, "public async Task<string> DeleteLastTransferAsync"), ["CanAssetsAsync"] + steps)
        in_order(self, assets("DeleteLastTransfer"), ["CanAssets"] + steps)

    def test_the_instalment_follows_the_module(self):
        code = method(read(SERVICE), "public static async Task<decimal> DepreciationForAsync")
        vba = assets("DepreciationFor")
        for a, b in (("RevalDate", "RevalDate"), ("24.0 / a.UsefulLifeMonths", "24 / rs!UsefulLifeMonths"), ("/ 12", "/ 12"),
                     ("monthly = remaining;", "monthly = remaining"), ("remaining - monthly < 1", "remaining - monthly < 1")):
            self.assertIn(a, code)
            self.assertIn(b, vba)
        self.assertIn("MidpointRounding.ToEven", method(read(SERVICE), "public static decimal MonthlyDepreciation", end=";\n"))
        import sim
        self.assertTrue(hasattr(sim.Store, "depreciate"))

    def test_the_screen_texts_are_those_of_the_access_screens(self):
        work = read(WORK)
        block = work[work.index("public const string AssetSaved"):work.index("public const string AskDeleteAssetTransfer")]
        code = read(MODULE) + read("tools/forms_assets.py")
        for m in re.findall(r'"([^"]*[؀-ۿ][^"]*)"', block):
            with self.subTest(m):
                self.assertIn(m, code)
        for route, form, _ in ROUTES:
            row = re.search(r'new\("' + route + r'", "' + form + r'", "([^"]+)", "([^"]+)"\)', work)
            self.assertIsNotNone(row, route)
            self.assertIn('"' + row.group(1) + '"', read("tools/forms_assets.py"))
            self.assertIn('"' + row.group(2) + '"', read("tools/forms_assets.py"))


class PagesTests(unittest.TestCase):
    def test_pages_and_api(self):
        nav = read("web/src/RetailStore.UI/Layout/NavGroups.cs")
        for route, form, page in ROUTES:
            with self.subTest(route):
                self.assertIn('("' + route + '", Icons.Material.Outlined.', nav)
                text = read(PAGES + page)
                self.assertIn('@page "/' + route + '"', text)
                self.assertIn("OpenProblemAsync(", text)
                self.assertNotIn("style=", text)
                self.assertIsNone(re.search(r"#[0-9a-fA-F]{3,6}\b", text))
                self.assertIn("<PageHeader", text)
                self.assertIn("ConfirmDialog.AskAsync(", text)
        page = read(PAGES + "FixedAssetsPage.razor")
        for call in ("AssetsAsync", "ShowAsync", "SaveAsync", "DeleteAsync", "DisposeAsync", "UndoDisposalAsync", "AssetAccountsAsync",
                     "CounterAccountsAsync", "ChoicesAsync", "NewDefaultsAsync"):
            self.assertIn("AssetSvc." + call + "(", page)
        in_order(self, method(page, "private async Task DisposeAsset()"), ["PickAsset", "AskDisposeAsset", "AssetSvc.DisposeAsync"])
        in_order(self, assets("AssetDispose"), ["اختر الأصل من القائمة.", "بيع أو استبعاد الأصل في ", "DisposeAsset"])
        self.assertIn("/asset-changes?id=", page)
        page = read(PAGES + "DepreciationPage.razor")
        for call in ("PreviewAsync", "RunsAsync", "RecordThroughAsync", "DeleteLastRunAsync"):
            self.assertIn("AssetSvc." + call + "(", page)
        in_order(self, method(page, "private async Task Run()"), ["PickDepreciationMonth", "AskRecordDepreciation", "AssetSvc.RecordThroughAsync"])
        in_order(self, assets("DepreciationRun"), ["اختر آخر شهر يُسجَّل إهلاكه.", "تسجيل الإهلاك لكل شهر", "RecordDepreciationThrough"])
        page = read(PAGES + "AssetChangesPage.razor")
        for call in ("ChangesAsync", "RevalueAsync", "DeleteLastRevaluationAsync", "TransferAsync", "DeleteLastTransferAsync"):
            self.assertIn("AssetSvc." + call + "(", page)
        in_order(self, method(page, "private async Task Revalue()"), ["NewValueMissing", "AskRevalue", "AssetSvc.RevalueAsync"])
        in_order(self, assets("AssetChangesRevalue"), ["اكتب القيمة الجديدة للأصل.", "إعادة تقييم الأصل إلى ", "RevalueAsset"])
        api = read("web/src/RetailStore.Web/Api/AssetsApi.cs")
        self.assertEqual(len(re.findall(r"\.Needs\(", api)), 16)
        self.assertEqual(len(re.findall(r"\.WithSummary\(", api)), 16)
        self.assertIn("AssetsApi.Map(secured)", read("web/src/RetailStore.Web/Api/ApiEndpoints.cs"))
        self.assertIn("services.AddScoped<AssetService>()", read("web/src/RetailStore.UI/ServiceCollectionExtensions.cs"))


if __name__ == "__main__":
    unittest.main()
