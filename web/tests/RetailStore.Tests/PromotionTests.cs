using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Sales;
using RetailStore.PosApp;
using RetailStore.PosApp.Connection;
using RetailStore.PosApp.Offline;

namespace RetailStore.Tests;

/// <summary>Promotions and coupons (docs/114): the engine against tools/promotion_reference.py, the sale of the web and the
/// messages of modPromotions.</summary>
public class PromotionTests
{
    [Fact]
    public void Every_promotion_case_of_python_gives_the_same_promotion_and_discount()
    {
        foreach (var c in Vectors.Promotions)
        {
            Assert.True(c.Hits.SequenceEqual(PromotionEngine.Apply(c.Promos, c.Lines, c.Day)), c.Name);
        }
    }

    [Fact]
    public void Every_coupon_case_of_python_gives_the_same_message_and_discount()
    {
        foreach (var c in Vectors.Coupons)
        {
            Assert.Equal(c.Problem, PromotionEngine.CouponProblem(c.Coupon, c.Code, c.Base, c.Day));
            if (c.Coupon is not null)
            {
                Assert.Equal(c.Discount, PromotionEngine.CouponDiscount(c.Coupon, c.Base));
            }
        }
    }

    [Fact]
    public void The_screen_checks_are_those_of_modPromotions_in_their_order()
    {
        var d = new DateTime(2026, 12, 10);
        Assert.Equal("اختر نوع العرض.", PromotionEngine.PromotionProblem("", null, null, 0, 0, 0, 1, null, null));
        Assert.Equal("تاريخ نهاية العرض قبل بدايته.", PromotionEngine.PromotionProblem("PERCENT", null, null, 0, 0, 0, 1, d, d.AddDays(-1)));
        Assert.Equal("اكتب نسبة خصم العرض.", PromotionEngine.PromotionProblem("PERCENT", null, null, 0, 0, 0, 1, null, null));
        Assert.Equal("اختر الصنف أو التصنيف، لا الاثنين.", PromotionEngine.PromotionProblem("PERCENT", 1, 2, 0.1m, 0, 0, 1, null, null));
        Assert.Equal("اختر الصنف الذي يُشترى في العرض.", PromotionEngine.PromotionProblem("BUY_GET", null, null, 0, 1, 1, 1, null, null));
        Assert.Equal("اكتب كمية الشراء وكمية الهدية.", PromotionEngine.PromotionProblem("BUY_GET", 1, null, 0, 1, 0, 1, null, null));
        Assert.Equal("اكتب نسبة خصم الهدية (100% = مجانًا).", PromotionEngine.PromotionProblem("BUY_GET", 1, null, 0, 1, 1, 0, null, null));
        Assert.Equal("", PromotionEngine.PromotionProblem("BUY_GET", 1, null, 0, 2, 1, 1, null, null));
        Assert.Equal("تاريخ نهاية الكوبون قبل بدايته.", PromotionEngine.CouponSetupProblem(0.1m, 0, d, d.AddDays(-1)));
        Assert.Equal("اكتب نسبة الخصم أو مبلغه، واحدًا منهما.", PromotionEngine.CouponSetupProblem(0.1m, 5, null, null));
        Assert.Equal("اكتب نسبة الخصم أو مبلغه، واحدًا منهما.", PromotionEngine.CouponSetupProblem(0, 0, null, null));
        Assert.Equal("", PromotionEngine.CouponSetupProblem(0, 5, null, null));
    }

    private sealed record Shop(int Cashier, int Rice, int Sugar, int RicePromo, int SugarPromo);

    private static async Task<Shop> MakeShopAsync(TestDb t)
    {
        await using var db = t.CreateDbContext();
        var cashier = new Employees { EmployeeName = "كاشير", Username = "c1", RoleID = 3, MaxDiscountPercent = 0.05m };
        var rice = new Products { ProductCode = "R1", ProductName = "أرز", SellingPrice = 23, AverageCost = 12, CurrentQuantity = 50 };
        var sugar = new Products { ProductCode = "S1", ProductName = "سكر", SellingPrice = 11.5m, AverageCost = 6, CurrentQuantity = 100, VATCategory = "Z" };
        db.AddRange(cashier, rice, sugar);
        await db.SaveChangesAsync();
        var ricePromo = new Promotions { PromoName = "أرز 10%", PromoType = "PERCENT", ProductID = rice.ProductID, DiscountPercent = 0.1m };
        var sugarPromo = new Promotions { PromoName = "سكر 2+1", PromoType = "BUY_GET", ProductID = sugar.ProductID, BuyQty = 2, GetQty = 1, GetPercent = 1 };
        var expired = new Promotions { PromoName = "قديم", PromoType = "PERCENT", DiscountPercent = 0.5m, ValidTo = DateTime.Today.AddDays(-1) };
        db.AddRange(ricePromo, sugarPromo, expired);
        db.Coupons.Add(new Coupons { CouponCode = "C5", CouponName = "خمسة", DiscountAmount = 5, MinInvoice = 40, MaxUses = 1 });
        db.Coupons.Add(new Coupons { CouponCode = "P10", CouponName = "عشرة بالمئة", DiscountPercent = 0.1m });
        (await db.Settings.FirstAsync()).VATNumber = "300000000000003";
        await db.SaveChangesAsync();
        return new Shop(cashier.EmployeeID, rice.ProductID, sugar.ProductID, ricePromo.PromotionID, sugarPromo.PromotionID);
    }

    [Fact]
    public async Task A_web_sale_takes_its_promotions_and_coupon_outside_the_cashier_limit()
    {
        using var t = new TestDb();
        var shop = await MakeShopAsync(t);
        var sales = new SalesService(t, t.Permissions);
        var cashier = new ActingUser(shop.Cashier, "TEST");
        var promos = await sales.ActivePromotionsAsync();
        var lines = new List<PromoLine> { new(shop.Rice, 0, 1, 1, 23, 0), new(shop.Sugar, 0, 3, 1, 11.5m, 0) };
        var hits = PromotionEngine.Apply(promos, lines, DateTime.Today);
        Assert.Equal([new PromoHit(shop.RicePromo, 2.3m), new PromoHit(shop.SugarPromo, 11.5m)], hits);

        CartLine[] Cart(decimal ricePromo) => [new(shop.Rice, 1, 23, PromoDiscount: ricePromo), new(shop.Sugar, 3, 11.5m, PromoDiscount: 11.5m)];
        var r = await sales.PostSaleAsync(cashier, new SaleRequest(1, "CASH", 1, 0, null, "", Cart(2.3m), CouponCode: " C5 "));
        Assert.Equal(SaveStatus.Saved, r.Status);
        Assert.Equal(38.7m, r.Total);                                   // 23 - 2.30 + 34.50 - 11.50 - 5
        await using (var db = t.CreateDbContext())
        {
            var inv = await db.SalesInvoices.SingleAsync();
            Assert.NotNull(inv.CouponID);
            var details = await db.SalesInvoiceDetails.OrderBy(x => x.LineNumber).ToListAsync();
            Assert.Equal([shop.RicePromo, shop.SugarPromo], details.Select(x => x.PromotionID ?? 0));
        }

        // the coupon was used the number of times allowed; under its minimum; unknown
        r = await sales.PostSaleAsync(cashier, new SaleRequest(1, "CASH", 1, 0, null, "", Cart(2.3m), CouponCode: "C5"));
        Assert.Equal("الكوبون «C5» استُعمل العدد المسموح به.", r.Message);
        r = await sales.PostSaleAsync(cashier, new SaleRequest(1, "CASH", 1, 0, null, "", Cart(2.3m), CouponCode: "X"));
        Assert.Equal("الكوبون «X» غير موجود.", r.Message);

        // a promotion bigger than the program's counts in the limit beyond what the program gives
        r = await sales.PostSaleAsync(cashier, new SaleRequest(1, "CASH", 1, 0, null, "", Cart(10)));
        Assert.Equal("الخصم (13.4%) أكبر من الحد المسموح لك (5.0%).", r.Message);

        // the coupon of a percent, after the promotions
        r = await sales.PostSaleAsync(cashier, new SaleRequest(1, "CASH", 1, 0, null, "", Cart(2.3m), CouponCode: "P10"));
        Assert.Equal((SaveStatus.Saved, 39.33m), (r.Status, r.Total));   // 43.70 - 4.37
    }

    [Fact]
    public async Task Without_promotions_on_the_screen_a_sale_stores_none()
    {
        using var t = new TestDb();
        var shop = await MakeShopAsync(t);
        var sales = new SalesService(t, t.Permissions);
        var r = await sales.PostSaleAsync(TestDb.Admin, new SaleRequest(1, "CASH", 1, 0, null, "", [new CartLine(shop.Rice, 1, 23)]));
        Assert.Equal((SaveStatus.Saved, 23m), (r.Status, r.Total));
        await using var db = t.CreateDbContext();
        Assert.Null((await db.SalesInvoiceDetails.SingleAsync()).PromotionID);
        Assert.Null((await db.SalesInvoices.SingleAsync()).CouponID);
    }
}

public partial class PosAppTests
{
    [Fact]
    public async Task The_pc_applies_the_promotions_and_coupons_of_its_snapshot()
    {
        using var t = new TestDb();
        var shop = await MakeShopAsync(t);
        int promoId;
        await using (var db = t.CreateDbContext())
        {
            var p = new Promotions { PromoName = "أرز 10%", PromoType = "PERCENT", ProductID = shop.Rice, DiscountPercent = 0.1m };
            db.Promotions.Add(p);
            db.Coupons.Add(new Coupons { CouponCode = "P10", CouponName = "عشرة بالمئة", DiscountPercent = 0.1m });
            await db.SaveChangesAsync();
            promoId = p.PromotionID;
        }
        using var pc = await ReadyAsync(new DirectBackend(t), Local);
        var s = pc.Session;
        var cart = s.NewCart()!;
        Assert.Equal("", cart.Add(shop.Rice));
        cart.CouponCode = "P1";
        Assert.Equal("الكوبون «P1» غير موجود.", cart.CouponProblem());
        Assert.Equal(SaveStatus.Refused, s.SaveSale(cart).Status);
        cart.CouponCode = "P10";
        Assert.Equal("", cart.CouponProblem());
        var (status, message, sale) = s.SaveSale(cart);
        Assert.Equal((SaveStatus.Saved, ""), (status, message));           // 10 % + 10 %: neither counts in the 5 % limit
        Assert.Equal(18.63m, sale!.Receipt.Total);                       // 23 - 2.30 - 2.07
        Assert.Equal((1, 0), ((await s.SyncAsync()).Sent, s.Waiting));
        await using (var db = t.CreateDbContext())
        {
            var inv = await db.SalesInvoices.SingleAsync();
            Assert.Equal(18.63m, inv.TotalAmount);
            Assert.NotNull(inv.CouponID);
            Assert.Equal(promoId, (await db.SalesInvoiceDetails.SingleAsync()).PromotionID);
        }
    }
}
