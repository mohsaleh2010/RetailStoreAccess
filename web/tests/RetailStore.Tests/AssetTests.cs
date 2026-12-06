using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modAssets (plan 8, batch 8H-1, docs/104): the cases of TestAssets - an asset owned before the program with its earlier
/// depreciation, the months recorded in order, an asset locked once depreciated, the disposal and its loss, the declining balance, the
/// revaluation up and down, the transfer between cost centres, each taken back from the last one, and the sale with output VAT.</summary>
public class AssetTests
{
    private static AssetService Service(TestDb db) => new(db, db.Permissions, new JournalService(db, new ServerViewJournalReader()));

    private static decimal Balance(TestDb t, int account, int? center = null)
    {
        using var db = t.CreateDbContext();
        return db.JournalLines.Where(l => l.AccountCode == account && (center == null || l.CostCenterID == center))
                 .Select(l => new { l.Debit, l.Credit }).ToList().Sum(l => l.Debit - l.Credit);
    }

    private static AssetRequest Opening(string name, DateTime start, decimal cost, decimal salvage, int life, decimal accum,
                                        string method = "SL", double rate = 0, int account = 1720) =>
        new(name, account, start, cost, 0, salvage, life, start, "OPENING", null, null, null, accum, "", method, rate);

    [Fact]
    public void The_instalments()
    {
        Assert.Equal(200m, AssetService.MonthlyDepreciation(12000, 0, 60));
        Assert.Equal(128.57m, AssetService.MonthlyDepreciation(1000, 100, 7));
        Assert.Equal(100m, AssetService.FirstMonthDepreciation("DB", 0, 1200, 0, 24));
        Assert.Equal(50m, AssetService.FirstMonthDepreciation("DB", 0.5, 1200, 0, 24));
        Assert.Equal(new DateTime(2026, 2, 28), AssetService.MonthEnd(new DateTime(2026, 2, 3)));
    }

    [Fact]
    public async Task An_asset_its_depreciation_and_its_disposal()
    {
        using var t = new TestDb();
        var s = Service(t);
        var a = TestDb.Admin;
        var today = DateTime.Today;
        var start = new DateTime(today.Year, today.Month, 1).AddMonths(-3);          // three months ago

        Assert.Equal("حساب الأصل حساب فرعي من الأصول غير المتداولة (12)، غير مجمع الإهلاك.",
                     (await s.SaveAsync(a, 0, Opening("TEST", start, 100, 0, 12, 0, account: 1790))).Message);
        Assert.Equal("اكتب اسم الأصل.", (await s.SaveAsync(a, 0, Opening(" ", start, 100, 0, 12, 0))).Message);
        Assert.Equal("الأصل الموجود قبل البرنامج بلا ضريبة مدخلات (سُجِّلت وقت شرائه).",
                     (await s.SaveAsync(a, 0, Opening("TEST", start, 100, 0, 12, 0) with { InputVAT = 15 })).Message);
        Assert.Equal("الإهلاك السابق للأصول الموجودة قبل البرنامج فقط (مصدر الشراء: رصيد افتتاحي).",
                     (await s.SaveAsync(a, 0, Opening("TEST", start, 100, 0, 12, 10) with { SourceType = "ACCOUNT", CounterAccount = 3100 })).Message);
        Assert.Equal("اختر البنك الذي دُفع منه.", (await s.SaveAsync(a, 0, Opening("TEST", start, 100, 0, 12, 0) with { SourceType = "BANK" })).Message);
        Assert.Equal("رصيد الصندوق في " + StockService.GDate(start) + " أقل من المبلغ.",
                     (await s.SaveAsync(a, 0, Opening("TEST", start, 100, 0, 12, 0) with { SourceType = "CASHBOX", CashBoxID = 1 })).Message);
        Assert.Equal("نسبة القسط المتناقص للطريقة المتناقصة فقط.", (await s.SaveAsync(a, 0, Opening("TEST", start, 100, 0, 12, 0, "SL", 0.3))).Message);

        var (msg, id) = await s.SaveAsync(a, 0, Opening("TEST جهاز", start, 1200, 100, 10, 200));
        Assert.Equal("", msg);
        Assert.True(id > 0);
        Assert.True(Balance(t, 1720) >= 1200);

        Assert.Equal("الشهر التالي للإهلاك هو " + AssetService.MonthEnd(start).ToString("yyyy/MM") + ": الأشهر تُسجَّل بالترتيب.",
                     (await s.RecordAsync(a, start.AddMonths(1))).Message);
        var (through, months) = await s.RecordThroughAsync(a, new DateTime(today.Year, today.Month, 1).AddDays(-1));
        Assert.Equal("", through);
        Assert.Equal(3, months);
        var view = (await s.ShowAsync(id, false))!;
        Assert.Equal(200 + 3 * 110m, view.Row.AccumDep);
        Assert.Equal(3, view.Row.DepMonths);
        await using (var db = t.CreateDbContext())
        {
            Assert.True(await AssetService.DepreciationForAsync(db, id, AssetService.MonthEnd(today.AddMonths(6))) <= 110);
        }
        Assert.StartsWith("على الأصل قيود إهلاك: لا تتغير بياناته المالية ولا يُحذف.",
                          (await s.SaveAsync(a, id, Opening("TEST جهاز", start, 1500, 100, 10, 200))).Message);
        Assert.StartsWith("على الأصل قيود إهلاك", await s.DeleteAsync(a, id));
        Assert.Equal("لا توجد أشهر لم تُسجَّل حتى " + start.ToString("yyyy/MM") + ".", (await s.RecordThroughAsync(a, start)).Message);

        // scrapped with no price: what is left is a loss
        decimal lossBefore = Balance(t, 5650);
        Assert.Equal("اختر أين استُلم ثمن البيع (بنك أو صندوق).",
                     await s.DisposeAsync(a, id, new DisposalRequest(today, 50, "NONE", null, null, false)));
        Assert.Equal("اكتب ثمن البيع، أو اختر «استبعاد بدون ثمن».",
                     await s.DisposeAsync(a, id, new DisposalRequest(today, 0, "CASHBOX", null, 1, false)));
        Assert.Equal("", await s.DisposeAsync(a, id, new DisposalRequest(today, 0, "NONE", null, null, false)));
        Assert.Equal(lossBefore + (1200 - 530), Balance(t, 5650));
        Assert.Equal("الأصل غير موجود أو مستبعد.", await s.DisposeAsync(a, id, new DisposalRequest(today, 0, "NONE", null, null, false)));
        Assert.Equal("في القيد أصل مستبعد بعده: ألغِ الاستبعاد أولًا.", await s.DeleteLastRunAsync(a));
        Assert.Equal("", await s.UndoDisposalAsync(a, id));
        Assert.Equal("الأصل غير مستبعد.", await s.UndoDisposalAsync(a, id));
        Assert.Equal("", await s.DeleteLastRunAsync(a));
        Assert.Equal(200 + 2 * 110m, (await s.ShowAsync(id, false))!.Row.AccumDep);
        Assert.Equal(lossBefore, Balance(t, 5650));
    }

    [Fact]
    public async Task Declining_balance_revaluation_transfer_and_sale_with_vat()
    {
        using var t = new TestDb();
        var s = Service(t);
        var a = TestDb.Admin;
        var today = DateTime.Today;
        var start = new DateTime(today.Year, today.Month, 1).AddMonths(-2);
        var (msg, id) = await s.SaveAsync(a, 0, Opening("TEST متناقص", start, 1200, 0, 24, 0, "DB"));
        Assert.Equal("", msg);
        await using (var db = t.CreateDbContext())
        {
            Assert.Equal(100m, await AssetService.DepreciationForAsync(db, id, AssetService.MonthEnd(start)));
        }
        Assert.Equal(1, (await s.RecordThroughAsync(a, start)).Months);
        await using (var db = t.CreateDbContext())
        {
            Assert.Equal(91.67m, await AssetService.DepreciationForAsync(db, id, AssetService.MonthEnd(start.AddMonths(1))));
        }
        var preview = await s.PreviewAsync();
        Assert.Equal(AssetService.MonthEnd(start.AddMonths(1)), preview.NextMonth);
        Assert.Equal(91.67m, preview.Total);

        // up: to the surplus; then down: the surplus first, then a loss
        decimal surplus = Balance(t, 3500), loss = Balance(t, 5660);
        var (r1, rev1) = await s.RevalueAsync(a, id, start.AddMonths(1), 1300, 10, "");
        Assert.Equal("", r1);
        Assert.True(rev1 > 0);
        Assert.Equal(surplus - 200, Balance(t, 3500));
        Assert.Equal("للأصل إهلاك مسجل حتى " + StockService.GDate(AssetService.MonthEnd(start)) + ": احذف قيود الإهلاك من شهر هذا التاريخ أولًا.",
                     (await s.RevalueAsync(a, id, start, 1000, 10, "")).Message);
        Assert.Equal("القيمة الجديدة تساوي القيمة الدفترية 1,300.00.", (await s.RevalueAsync(a, id, start.AddMonths(1), 1300, 10, "")).Message);
        Assert.Equal("", (await s.RevalueAsync(a, id, start.AddMonths(1), 1000, 10, "")).Message);
        Assert.Equal(surplus, Balance(t, 3500));
        Assert.Equal(loss + 100, Balance(t, 5660));
        await using (var db = t.CreateDbContext())
        {
            Assert.Equal(83.33m, await AssetService.DepreciationForAsync(db, id, AssetService.MonthEnd(start.AddMonths(1))));
        }
        var changes = (await s.ChangesAsync(id, start.AddMonths(1), false))!;
        Assert.Equal(2, changes.Revaluations.Count);
        Assert.Equal(10, changes.MonthsLeft);

        // a transfer to a cost centre and back
        int center;
        await using (var db = t.CreateDbContext())
        {
            var c = new CostCenters { CenterCode = "T1", CenterName = "TEST فرع", IsActive = true };
            db.Add(c);
            db.SaveChanges();
            center = c.CostCenterID;
        }
        Assert.Equal("الأصل على هذا المركز.", (await s.TransferAsync(a, id, start.AddMonths(1), null, "")).Message);
        var (tm, tr) = await s.TransferAsync(a, id, start.AddMonths(1), center, "");
        Assert.Equal("", tm);
        Assert.True(tr > 0);
        Assert.True(Balance(t, 1720, center) >= 1000);
        Assert.Equal(center, (await s.ShowAsync(id, false))!.Asset.CostCenterID);
        Assert.Equal("للأصل نقل في يوم إعادة التقييم أو بعده: احذف النقل أولًا.", await s.DeleteLastRevaluationAsync(a, id));
        Assert.Equal("", await s.DeleteLastTransferAsync(a, id));
        Assert.Null((await s.ShowAsync(id, false))!.Asset.CostCenterID);
        Assert.Equal("لا يوجد نقل للأصل.", await s.DeleteLastTransferAsync(a, id));
        Assert.Equal("", await s.DeleteLastRevaluationAsync(a, id) + await s.DeleteLastRevaluationAsync(a, id));
        Assert.Equal(1100m, (await s.ShowAsync(id, false))!.Row.BookValue);
        Assert.Equal(surplus, Balance(t, 3500));
        Assert.Equal("لا توجد إعادة تقييم للأصل.", await s.DeleteLastRevaluationAsync(a, id));

        // sold with output VAT into a cash box
        decimal vat = Balance(t, 2200);
        Assert.Equal("", await s.DisposeAsync(a, id, new DisposalRequest(today, 1000, "CASHBOX", null, 1, true)));
        Assert.Equal(vat - 150, Balance(t, 2200));
        await using (var db = t.CreateDbContext())
        {
            Assert.False(await db.JournalEntries.AnyAsync(e => e.TotalDebit != e.TotalCredit));
            Assert.Equal(150m, (await db.FixedAssets.SingleAsync(x => x.AssetID == id)).DisposalVAT);
        }
        Assert.Equal("اختر أصلًا قائمًا (غير مستبعد).", (await s.RevalueAsync(a, id, today, 500, 5, "")).Message);
    }
}
