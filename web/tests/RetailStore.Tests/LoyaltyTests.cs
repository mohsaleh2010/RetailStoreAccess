using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modLoyalty (module 9 of docs/69, docs/118): the points of an invoice against the Python mirror (Vectors.LoyaltyPoints), and
/// the cases of TestLoyalty - an invoice of 2505 earns 250 points once, a redemption of 200 makes a coupon of 20 that the cancel takes
/// back, an adjustment needs its reason, a return lowers the points of its invoice, a gift card of 300 is the credit balance of its
/// customer, who earns no points - with the messages in their order.</summary>
public class LoyaltyTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public LoyaltyService Loyalty => new(Db, Db.Permissions);
        public int Customer, Invoice;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var s = db.Settings.First(x => x.SettingID == 1);
            (s.LoyaltyEnabled, s.LoyaltyEarnAmount, s.LoyaltyPointValue, s.LoyaltyMinRedeem, s.LoyaltyCouponDays) = (true, 10, 0.1m, 100, 30);
            var c = new Customers { CustomerName = "TEST عميل الولاء", AllowCredit = true };
            db.Add(c);
            db.SaveChanges();
            var inv = new SalesInvoices { InvoiceNumber = "TEST-LOY-1", InvoiceDate = DateTime.Today, CustomerID = c.CustomerID, EmployeeID = 1,
                                          PaymentType = "CASH", TotalAmount = 2505, PaidAmount = 2505 };
            db.Add(inv);
            db.SaveChanges();
            (Customer, Invoice) = (c.CustomerID, inv.SalesInvoiceID);
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_points_of_an_invoice_are_those_of_the_python_mirror()
    {
        foreach (var (total, returned, earn, points) in Vectors.LoyaltyPoints)
        {
            Assert.Equal(points, LoyaltyService.InvoicePoints(total, returned, earn));
        }
        Assert.Equal("بطاقة هدية GC-000001 - علي", LoyaltyService.CardName("GC-000001", " علي "));
        Assert.Equal("بطاقة هدية GC-000002", LoyaltyService.CardName("GC-000002", null));
    }

    [Fact]
    public async Task Points_are_earned_redeemed_adjusted_and_cancelled_as_in_access()
    {
        using var s = new Store();
        Assert.Equal(1, await s.Loyalty.SyncAsync());
        Assert.Equal(0, await s.Loyalty.SyncAsync());                  // once per invoice
        Assert.Equal(250, await s.Loyalty.BalanceAsync(s.Customer));

        // the messages of RedeemProblem, in their order
        Assert.Equal("اختر العميل.", (await s.Loyalty.RedeemAsync(TestDb.Admin, 0, 200)).Message);
        Assert.Equal(LoyaltyService.Excluded, (await s.Loyalty.RedeemAsync(TestDb.Admin, 1, 200)).Message);
        Assert.Equal("اكتب عدد النقاط.", (await s.Loyalty.RedeemAsync(TestDb.Admin, s.Customer, 0)).Message);
        Assert.Equal("أقل عدد يُستبدل 100 نقطة.", (await s.Loyalty.RedeemAsync(TestDb.Admin, s.Customer, 50)).Message);
        Assert.Equal("النقاط أكبر من رصيد العميل (250 نقطة).", (await s.Loyalty.RedeemAsync(TestDb.Admin, s.Customer, 300)).Message);

        var r = await s.Loyalty.RedeemAsync(TestDb.Admin, s.Customer, 200);
        Assert.Equal(SaveStatus.Saved, r.Status);
        Assert.StartsWith("LP-", r.Number);
        await using (var db = s.Db.CreateDbContext())
        {
            var coupon = await db.Coupons.SingleAsync(c => c.CouponCode == r.Number);
            Assert.Equal((20m, 20m, 1, DateTime.Today.AddDays(30)), (coupon.DiscountAmount, coupon.MinInvoice, coupon.MaxUses ?? 0, coupon.ValidTo));
        }
        Assert.Equal(50, await s.Loyalty.BalanceAsync(s.Customer));

        Assert.Equal("اكتب سبب تعديل النقاط في الملاحظات.", (await s.Loyalty.AdjustAsync(TestDb.Admin, s.Customer, 10, " ")).Message);
        Assert.Equal("النقاط أكبر من رصيد العميل (50 نقطة).", (await s.Loyalty.AdjustAsync(TestDb.Admin, s.Customer, -60, "TEST")).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Loyalty.AdjustAsync(TestDb.Admin, s.Customer, 15, "TEST")).Status);
        Assert.Equal(65, await s.Loyalty.BalanceAsync(s.Customer));

        var moves = await s.Loyalty.MovesAsync(s.Customer);
        Assert.Equal(["ADJUST", "REDEEM", "EARN"], moves.Select(m => m.MoveType));
        Assert.Equal("TEST-LOY-1", moves[2].Document);
        Assert.Equal("اختر حركة استبدال من حركات العميل.", (await s.Loyalty.CancelRedemptionAsync(TestDb.Admin, moves[0].MoveID)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Loyalty.CancelRedemptionAsync(TestDb.Admin, moves[1].MoveID)).Status);
        Assert.Equal(265, await s.Loyalty.BalanceAsync(s.Customer));
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.False(await db.Coupons.AnyAsync(c => c.CouponCode == r.Number));
            db.SalesReturns.Add(new SalesReturns { ReturnNumber = "TEST-LOYR-1", SalesInvoiceID = s.Invoice, CustomerID = s.Customer, EmployeeID = 1,
                                                   Reason = "TEST", RefundType = "CASH", TotalAmount = 1000 });
            await db.SaveChangesAsync();
        }
        Assert.Equal(1, await s.Loyalty.SyncAsync());
        Assert.Equal(165, await s.Loyalty.BalanceAsync(s.Customer));   // the return lowers the points of its invoice to 150
        Assert.Contains(await s.Loyalty.CustomersAsync(false), c => c.CustomerID == s.Customer && c.Points == 165 && c.PointsValue == 16.5m);
    }

    [Fact]
    public async Task A_used_coupon_is_not_cancelled_and_points_need_the_setting()
    {
        using var s = new Store();
        var r = await s.Loyalty.RedeemAsync(TestDb.Admin, s.Customer, 100);
        await using (var db = s.Db.CreateDbContext())
        {
            var inv = await db.SalesInvoices.FirstAsync(h => h.SalesInvoiceID == s.Invoice);
            inv.CouponID = r.Id;
            var st = await db.Settings.FirstAsync(x => x.SettingID == 1);
            st.LoyaltyEnabled = false;
            await db.SaveChangesAsync();
        }
        var move = (await s.Loyalty.MovesAsync(s.Customer)).First(m => m.MoveType == "REDEEM");
        Assert.True(move.CouponUsed);
        Assert.Equal("استُعمل كوبون هذا الاستبدال في فاتورة، فلا يُلغى.", (await s.Loyalty.CancelRedemptionAsync(TestDb.Admin, move.MoveID)).Message);
        Assert.Equal(LoyaltyService.Disabled, (await s.Loyalty.RedeemAsync(TestDb.Admin, s.Customer, 100)).Message);
        Assert.Equal("مبلغ النقطة يجب أن يكون أكبر من صفر",
                     await s.Loyalty.SaveSettingsAsync(TestDb.Admin, new LoyaltySettings(true, 0, 0.1m, 100, 30, null)));
        Assert.Equal("", await s.Loyalty.SaveSettingsAsync(TestDb.Admin, new LoyaltySettings(true, 20, 0.1m, 100, 30, null)));
        Assert.Equal(150, await s.Loyalty.BalanceAsync(s.Customer));    // the old invoice keeps the amount of a point it earned at
    }

    [Fact]
    public async Task A_gift_card_is_the_credit_balance_of_its_customer()
    {
        using var s = new Store();
        Assert.Equal("اكتب قيمة البطاقة.", (await s.Loyalty.CreateGiftCardAsync(TestDb.Admin, new GiftCardRequest(0, null, 1, null))).Message);
        Assert.Equal("اختر طريقة الدفع.", (await s.Loyalty.CreateGiftCardAsync(TestDb.Admin, new GiftCardRequest(300, null, 0, null))).Message);
        var r = await s.Loyalty.CreateGiftCardAsync(TestDb.Admin, new GiftCardRequest(300, "TEST صاحب البطاقة", 1, "TEST"));
        Assert.Equal(SaveStatus.Saved, r.Status);
        Assert.StartsWith("GC-", r.Number);
        var card = (await s.Loyalty.CardsAsync()).Single();
        Assert.Equal((r.Number, 300m, 300m, 0m), (card.CardCode, card.Amount, card.CardBalance, card.SpentAmount));
        await using (var db = s.Db.CreateDbContext())
        {
            var c = await db.Customers.FirstAsync(x => x.CustomerID == card.CustomerID);
            Assert.Equal(("بطاقة هدية " + r.Number + " - TEST صاحب البطاقة", -300m, 0.01m, true),
                         (c.CustomerName, c.CurrentBalance, c.CreditLimit, c.AllowCredit));
            db.SalesInvoices.Add(new SalesInvoices { InvoiceNumber = "TEST-GC-1", InvoiceDate = DateTime.Today, CustomerID = c.CustomerID,
                                                     EmployeeID = 1, PaymentType = "CREDIT", TotalAmount = 120, RemainingAmount = 120 });
            c.CurrentBalance += 120;
            await db.SaveChangesAsync();
        }
        Assert.Equal((180m, 120m), (await s.Loyalty.CardsAsync()).Select(x => (x.CardBalance, x.SpentAmount)).Single());
        Assert.Equal(1, await s.Loyalty.SyncAsync());                    // only the invoice of the registered customer
        Assert.Equal(LoyaltyService.Excluded, (await s.Loyalty.RedeemAsync(TestDb.Admin, card.CustomerID, 100)).Message);
        Assert.DoesNotContain(await s.Loyalty.PickableCustomersAsync(false), x => x.Id == card.CustomerID);
    }
}
