using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modVanSales (the rep day from the office) in C# (plan 8, batch 8E-1, docs/96): the cases of TestVanSales.</summary>
public class RepDayTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public RepDayService Days => new(Db, Db.Permissions);
        public StockService Stock => new(Db, Db.Permissions);
        public StockDocService Docs => new(Db, Db.Permissions);
        public TreasuryService Treasury => new(Db, Db.Permissions);
        public int Rep, Van, Box, Product;

        public Store(bool withBox = true)
        {
            using var db = Db.CreateDbContext();
            var r = new SalesReps { RepCode = "TEST-RD", RepName = "TEST مندوب اليوم" };
            var p = new Products { ProductCode = "TEST-RD-P", ProductName = "TEST صنف السيارة", SellingPrice = 10, PurchasePrice = 4 };
            db.AddRange(r, p);
            db.SaveChanges();
            var w = new Warehouses { WarehouseCode = "TEST-VAN", WarehouseName = "TEST سيارة", WarehouseType = "VAN", SalesRepID = r.SalesRepID };
            db.Add(w);
            if (withBox)
            {
                var b = new CashBoxes { BoxName = "TEST عهدة", BoxType = "CUSTODY", SalesRepID = r.SalesRepID };
                db.Add(b);
                db.SaveChanges();
                Box = b.CashBoxID;
            }
            db.SaveChanges();
            (Rep, Van, Product) = (r.SalesRepID, w.WarehouseID, p.ProductID);
        }

        public async Task<RepDays> RowAsync(int id)
        {
            await using var db = Db.CreateDbContext();
            return await db.RepDays.AsNoTracking().FirstAsync(d => d.RepDayID == id);
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public async Task A_day_opens_with_the_checks_of_open_rep_day()
    {
        using (var none = new Store(withBox: false))
        {
            Assert.Equal("اختر المندوب.", (await none.Days.OpenAsync(TestDb.Admin, null, 1)).Message);
            Assert.Equal("ليس للمندوب صندوق عهدة نشط. أنشئه في «الصناديق» بنوع «عهدة مندوب» واختر المندوب.",
                         (await none.Days.OpenAsync(TestDb.Admin, none.Rep, 1)).Message);
        }
        using var s = new Store();
        Assert.Equal("المخزن الذي تُحمَّل منه السيارة غير مخزن السيارة.", (await s.Days.OpenAsync(TestDb.Admin, s.Rep, s.Van)).Message);
        var day = await s.Days.OpenAsync(TestDb.Admin, s.Rep, 1);
        Assert.Equal(SaveStatus.Saved, day.Status);
        Assert.StartsWith("RD-", day.Number);
        var row = await s.RowAsync(day.Id);
        Assert.Equal(("OPEN", s.Van, s.Box, 1), (row.Status, row.WarehouseID, row.CashBoxID, row.StoreID));
        Assert.Equal("للمندوب يوم مفتوح (" + day.Number + "). سوِّه أولًا.", (await s.Days.OpenAsync(TestDb.Admin, s.Rep, 1)).Message);
        Assert.Contains(await s.Days.DaysAsync(false), d => d.RepDayID == day.Id);
        var view = await s.Days.DayViewAsync(day.Id, false);
        Assert.NotNull(view);
        Assert.NotEmpty(view.Lines);

        // a day with no move is deleted; the acting context is the van, the box and the rep of the day
        var (problem, ctx) = await s.Days.ActAsync(TestDb.Admin, day.Id);
        Assert.Equal(("", s.Van, s.Box, s.Rep), (problem, ctx!.WarehouseID, ctx.CashBoxID, ctx.SalesRepID));
        Assert.Equal(SaveStatus.Saved, (await s.Days.DeleteAsync(TestDb.Admin, day.Id)).Status);
        Assert.Null(await s.Days.StillOpenAsync(day.Id));
        Assert.Equal(RepDayService.NotOpen, (await s.Days.ActAsync(TestDb.Admin, day.Id)).Problem);
    }

    [Fact]
    public async Task A_day_is_settled_once_its_transfers_count_and_closing_are_done()
    {
        using var s = new Store();
        await using (var db = s.Db.CreateDbContext())
        {
            await SalesService.ApplyStockMovementAsync(db, TestDb.Admin, s.Product, 20, 2, 4, "MANUAL", 0, "TEST", 1, recalcAverage: true);
        }
        var day = await s.Days.OpenAsync(TestDb.Admin, s.Rep, 1);
        Assert.Equal("السيارة فارغة: لا شيء يُفرَّغ.", (await s.Days.UnloadAsync(TestDb.Admin, day.Id)).Message);

        // the load is a draft transfer store -> van, filled on /transfers then sent
        var load = await s.Days.LoadAsync(TestDb.Admin, day.Id);
        Assert.Equal(SaveStatus.Saved, load.Status);
        Assert.Equal("للسيارة تحويلات لم تكتمل (مسودة أو بالطريق). أرسلها واستلمها أو احذفها أولًا.",
                     (await s.Days.SettleAsync(TestDb.Admin, day.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Stock.SaveTransferLinesAsync(TestDb.Admin, load.Id, [new TransferLineInput(s.Product, 6)])).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Stock.SendTransferAsync(TestDb.Admin, load.Id)).Status);
        // an empty draft is no move (DayHasActivity reads the summary); a sent load is
        Assert.Equal("في هذا اليوم حركة (تحميل أو بيع أو تحصيل). سوِّه بدل حذفه.", (await s.Days.DeleteAsync(TestDb.Admin, day.Id)).Message);

        // the count of the van: opened once, then posted
        var count = await s.Days.CountAsync(TestDb.Admin, day.Id);
        Assert.Equal(SaveStatus.Saved, count.Status);
        Assert.Equal(count.Id, (await s.Days.CountAsync(TestDb.Admin, day.Id)).Id);
        Assert.Equal("جرد السيارة مفتوح. أدخل الكميات الفعلية ورحّله أولًا.", (await s.Days.SettleAsync(TestDb.Admin, day.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.PostCountAsync(TestDb.Admin, count.Id, uncountedAsZero: false)).Status);
        Assert.Equal("صفِّ صندوق العهدة قبل إغلاق اليوم (زر «تصفية الصندوق»).", (await s.Days.SettleAsync(TestDb.Admin, day.Id)).Message);

        // the custody box is closed by the office acting as the rep (CanUseBox allows the box of the day)
        var acting = TestDb.Admin with { RepDay = (await s.Days.ActAsync(TestDb.Admin, day.Id)).Day };
        var closing = await s.Treasury.PostCashClosingAsync(acting, new CashClosingRequest(s.Box, 0, "KEEP", null, 0, "TEST"));
        Assert.Equal(SaveStatus.Saved, closing.Status);

        var settled = await s.Days.SettleAsync(TestDb.Admin, day.Id);
        Assert.Equal(SaveStatus.Saved, settled.Status);
        var row = await s.RowAsync(day.Id);
        Assert.Equal(("SETTLED", count.Id, 0m), (row.Status, row.StockCountID, row.GoodsShortage));
        Assert.NotNull(row.SettledAt);
        Assert.Equal(RepDayService.NotOpen, (await s.Days.SettleAsync(TestDb.Admin, day.Id)).Message);
        Assert.Equal("يُحذف اليوم المفتوح فقط.", (await s.Days.DeleteAsync(TestDb.Admin, day.Id)).Message);
    }
}
