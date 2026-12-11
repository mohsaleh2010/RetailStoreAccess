using RetailStore.Domain.Common;

namespace RetailStore.Domain.Sales;

/// <summary>A promotion (docs/114, table Promotions): PERCENT = a rate (0.1 = 10 %) off a product, a category or every
/// product, BUY_GET = buy BuyQty pieces of ProductID, get GetQty pieces of GetProductID (null = the same) at GetPercent
/// off (1 = free).</summary>
public sealed record PromoRule(int PromotionID, string Kind, int? ProductID, int? CategoryID, decimal Percent, decimal MinQty,
                               decimal BuyQty, int? GetProductID, decimal GetQty, decimal GetPercent, DateTime? ValidFrom,
                               DateTime? ValidTo, bool IsActive = true, string Name = "");

/// <summary>A cart line for the promotions: Quantity and Price in the unit of the line, Factor = its pieces, Discount =
/// the line's own discount (on the basis of the price).</summary>
public sealed record PromoLine(int ProductID, int CategoryID, decimal Quantity, decimal Factor, decimal Price, decimal Discount);

/// <summary>The promotion of a line: 0 = none.</summary>
public sealed record PromoHit(int PromotionID, decimal Discount);

/// <summary>A coupon (table Coupons): Percent a rate, else Amount; Used = invoices that carry it.</summary>
public sealed record CouponRule(int CouponID, string Code, decimal Percent, decimal Amount, decimal MinInvoice, int MaxUses, int Used,
                                DateTime? ValidFrom, DateTime? ValidTo, bool IsActive = true);

/// <summary>modPromotions (VBA) = tools/promotion_reference.py (Vectors.Promotions): each line takes the promotion valid
/// that day that gives it the biggest discount (a tie: the smaller id); a coupon is a discount on the invoice after the
/// line and promotion discounts. Neither counts in the user's discount limit.</summary>
public static class PromotionEngine
{
    private static decimal R2(decimal v) => MoneyMath.RoundMoney(v);

    public static bool ValidOn(bool active, DateTime? from, DateTime? to, DateTime day) =>
        active && (from is null || from.Value.Date <= day.Date) && (to is null || to.Value.Date >= day.Date);

    /// <summary>modPromotions.PromoLineRoom: what a promotion may still take off a line.</summary>
    public static decimal Room(PromoLine l) => Math.Max(0, R2(l.Quantity * l.Price) - l.Discount);

    /// <summary>The discount one promotion gives each line.</summary>
    public static decimal[] Discounts(PromoRule p, IReadOnlyList<PromoLine> lines)
    {
        var cur = new decimal[lines.Count];
        if (p.Kind == "PERCENT")
        {
            for (int i = 0; i < lines.Count; i++)
            {
                var l = lines[i];
                if ((p.ProductID is { } prod && prod != 0 && prod != l.ProductID) ||
                    (p.CategoryID is { } cat && cat != 0 && cat != l.CategoryID) ||
                    (p.MinQty > 0 && l.Quantity * l.Factor < p.MinQty))
                {
                    continue;
                }
                decimal room = Room(l);
                cur[i] = Math.Min(room, R2(room * p.Percent));
            }
            return cur;
        }
        if (p.Kind != "BUY_GET" || p.ProductID is not { } buy || buy == 0 || p.BuyQty <= 0 || p.GetQty <= 0)
        {
            return cur;
        }
        int get = p.GetProductID is { } g && g != 0 ? g : buy;
        decimal pieces = lines.Where(l => l.ProductID == buy).Sum(l => l.Quantity * l.Factor);
        decimal sets = Math.Floor(get == buy ? pieces / (p.BuyQty + p.GetQty) : pieces / p.BuyQty);
        decimal free = sets * p.GetQty;
        for (int i = 0; i < lines.Count && free > 0; i++)
        {
            var l = lines[i];
            if (l.ProductID != get || l.Factor <= 0)
            {
                continue;
            }
            decimal take = Math.Min(free, l.Quantity * l.Factor);
            free -= take;
            cur[i] = Math.Min(Room(l), R2(take * l.Price / l.Factor * p.GetPercent));
        }
        return cur;
    }

    /// <summary>modPromotions.PromotionDiscounts: the promotion of each line on a day.</summary>
    public static PromoHit[] Apply(IEnumerable<PromoRule> promos, IReadOnlyList<PromoLine> lines, DateTime day)
    {
        var best = Enumerable.Repeat(new PromoHit(0, 0), lines.Count).ToArray();
        foreach (var p in promos.Where(p => ValidOn(p.IsActive, p.ValidFrom, p.ValidTo, day)).OrderBy(p => p.PromotionID))
        {
            var d = Discounts(p, lines);
            for (int i = 0; i < lines.Count; i++)
            {
                if (d[i] > best[i].Discount)
                {
                    best[i] = new PromoHit(p.PromotionID, d[i]);
                }
            }
        }
        return best;
    }

    /// <summary>The total a coupon works on: every line after its own and its promotion's discounts.</summary>
    public static decimal CouponBase(IReadOnlyList<PromoLine> lines, IReadOnlyList<PromoHit> hits) =>
        lines.Select((l, i) => Room(l) - hits[i].Discount).Sum();

    /// <summary>modPromotions.CouponProblem: "" when the coupon can be used (code as typed, coupon null = not found).</summary>
    public static string CouponProblem(CouponRule? c, string code, decimal baseAmount, DateTime day)
    {
        code = code.Trim();
        if (c is null)
        {
            return "الكوبون «" + code + "» غير موجود.";
        }
        if (!ValidOn(c.IsActive, c.ValidFrom, c.ValidTo, day))
        {
            return "الكوبون «" + code + "» غير ساري اليوم.";
        }
        if (c.MaxUses > 0 && c.Used >= c.MaxUses)
        {
            return "الكوبون «" + code + "» استُعمل العدد المسموح به.";
        }
        if (baseAmount < c.MinInvoice)
        {
            return "الكوبون «" + code + "» يحتاج فاتورة لا تقل عن " + InvoiceCalculator.Money(c.MinInvoice) + ".";
        }
        return "";
    }

    public static decimal CouponDiscount(CouponRule c, decimal baseAmount)
    {
        decimal b = Math.Max(0, baseAmount);
        return Math.Min(b, c.Percent > 0 ? R2(b * c.Percent) : R2(c.Amount));
    }

    /// <summary>modPromotions.PromotionProblem: the checks of the promotion screen, in their order.</summary>
    public static string PromotionProblem(string? kind, int? product, int? category, decimal percent, decimal buyQty, decimal getQty,
                                          decimal getPercent, DateTime? from, DateTime? to)
    {
        if (kind != "PERCENT" && kind != "BUY_GET")
        {
            return "اختر نوع العرض.";
        }
        if (from is { } f && to is { } t && t.Date < f.Date)
        {
            return "تاريخ نهاية العرض قبل بدايته.";
        }
        if (kind == "PERCENT")
        {
            if (percent <= 0)
            {
                return "اكتب نسبة خصم العرض.";
            }
            return product is not null && category is not null ? "اختر الصنف أو التصنيف، لا الاثنين." : "";
        }
        if (product is null)
        {
            return "اختر الصنف الذي يُشترى في العرض.";
        }
        if (buyQty <= 0 || getQty <= 0)
        {
            return "اكتب كمية الشراء وكمية الهدية.";
        }
        return getPercent <= 0 ? "اكتب نسبة خصم الهدية (100% = مجانًا)." : "";
    }

    /// <summary>modPromotions.CouponSetupProblem.</summary>
    public static string CouponSetupProblem(decimal percent, decimal amount, DateTime? from, DateTime? to)
    {
        if (from is { } f && to is { } t && t.Date < f.Date)
        {
            return "تاريخ نهاية الكوبون قبل بدايته.";
        }
        return (percent > 0) == (amount > 0) ? "اكتب نسبة الخصم أو مبلغه، واحدًا منهما." : "";
    }
}
