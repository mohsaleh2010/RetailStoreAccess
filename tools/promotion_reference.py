"""Python mirror of the rules of modPromotions (docs/114, promotions and coupons).

The same rules live in VBA (src/vba/modPromotions.bas) and C# (RetailStore.Domain/Sales/PromotionEngine.cs);
gen_web writes the outputs of this mirror into Vectors.g.cs so xUnit checks the C# against it.

A promotion valid on the day of the sale (active, ValidFrom..ValidTo, Null = open):
  PERCENT  a rate off the line (after its own discount) for a product, a category or every product;
           MinQty > 0 = only a line with at least that many pieces.
  BUY_GET  buy BuyQty pieces of ProductID, get GetQty pieces of GetProductID (Null = the same product)
           at GetPercent off (1 = free). The same product: sets = pieces // (BuyQty + GetQty);
           another product: sets = pieces // BuyQty; the free pieces go over the lines of the product
           to get, in their order, up to what they hold.
Each line takes ONE promotion: the one that gives it the biggest discount (a tie: the smaller id), never more
than what is left of the line after its own discount. A coupon is a discount on the invoice after the line
discounts: a rate of it, or an amount (never more than it); MinInvoice = the smallest such total.
Amounts are rounded to 2 decimals half away from zero (modCommon.RoundMoney, InvoiceCalculator).
"""
from datetime import date
from decimal import ROUND_FLOOR, ROUND_HALF_UP, Decimal
from typing import List, NamedTuple, Optional, Sequence, Tuple


class Promo(NamedTuple):
    promo_id: int
    kind: str                       # PERCENT / BUY_GET
    product: Optional[int] = None
    category: Optional[int] = None
    percent: Decimal = Decimal(0)   # PERCENT: a rate (0.1 = 10 %)
    min_qty: Decimal = Decimal(0)
    buy_qty: Decimal = Decimal(0)
    get_product: Optional[int] = None
    get_qty: Decimal = Decimal(0)
    get_percent: Decimal = Decimal(1)
    valid_from: Optional[date] = None
    valid_to: Optional[date] = None
    active: bool = True


class Line(NamedTuple):
    product: int
    category: int
    qty: Decimal                    # in the unit of the line
    factor: Decimal                 # pieces in that unit
    price: Decimal                  # the price of the unit of the line
    discount: Decimal = Decimal(0)  # the line's own discount (typed by the cashier)


class Coupon(NamedTuple):
    coupon_id: int
    code: str
    percent: Decimal = Decimal(0)
    amount: Decimal = Decimal(0)
    min_invoice: Decimal = Decimal(0)
    max_uses: int = 0
    used: int = 0
    valid_from: Optional[date] = None
    valid_to: Optional[date] = None
    active: bool = True


def d(x) -> Decimal:
    return x if isinstance(x, Decimal) else Decimal(str(x))


def money(x) -> Decimal:
    return d(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def valid_on(p, day: date) -> bool:
    return p.active and (p.valid_from is None or p.valid_from <= day) and (p.valid_to is None or p.valid_to >= day)


def room(line: Line) -> Decimal:
    """What a promotion may still take off the line: its value less its own discount."""
    return max(Decimal(0), money(d(line.qty) * d(line.price)) - d(line.discount))


def promo_discounts(promo: Promo, lines: Sequence[Line]) -> List[Decimal]:
    """The discount one promotion gives each line (0 = it does not touch it)."""
    out = [Decimal(0)] * len(lines)
    if promo.kind == "PERCENT":
        for i, ln in enumerate(lines):
            if promo.product is not None and ln.product != promo.product:
                continue
            if promo.category is not None and ln.category != promo.category:
                continue
            if d(promo.min_qty) > 0 and d(ln.qty) * d(ln.factor) < d(promo.min_qty):
                continue
            out[i] = min(room(ln), money(room(ln) * d(promo.percent)))
        return out
    if promo.kind != "BUY_GET" or promo.product is None or d(promo.buy_qty) <= 0 or d(promo.get_qty) <= 0:
        return out
    get_product = promo.product if promo.get_product is None else promo.get_product
    pieces = sum((d(ln.qty) * d(ln.factor) for ln in lines if ln.product == promo.product), Decimal(0))
    if get_product == promo.product:
        sets = (pieces / (d(promo.buy_qty) + d(promo.get_qty))).to_integral_value(rounding=ROUND_FLOOR)
    else:
        sets = (pieces / d(promo.buy_qty)).to_integral_value(rounding=ROUND_FLOOR)
    free = sets * d(promo.get_qty)
    for i, ln in enumerate(lines):
        if free <= 0:
            break
        if ln.product != get_product:
            continue
        take = min(free, d(ln.qty) * d(ln.factor))
        free -= take
        out[i] = min(room(ln), money(take * d(ln.price) / d(ln.factor) * d(promo.get_percent)))
    return out


def apply_promotions(promos: Sequence[Promo], lines: Sequence[Line], day: date) -> List[Tuple[int, Decimal]]:
    """For each line: (the id of its promotion or 0, its discount)."""
    best = [(0, Decimal(0))] * len(lines)
    for p in sorted((p for p in promos if valid_on(p, day)), key=lambda p: p.promo_id):
        for i, disc in enumerate(promo_discounts(p, lines)):
            if disc > best[i][1]:
                best[i] = (p.promo_id, disc)
    return best


def coupon_base(lines: Sequence[Line], promo: Sequence[Tuple[int, Decimal]]) -> Decimal:
    """The total the coupon works on: every line after its own and its promotion's discounts."""
    return sum((room(ln) - promo[i][1] for i, ln in enumerate(lines)), Decimal(0))


def coupon_problem(coupon: Optional[Coupon], code: str, base: Decimal, day: date) -> str:
    """CouponProblem: '' when the coupon can be used (the same messages as VBA)."""
    if coupon is None:
        return "الكوبون «" + code + "» غير موجود."
    if not valid_on(coupon, day):
        return "الكوبون «" + code + "» غير ساري اليوم."
    if coupon.max_uses > 0 and coupon.used >= coupon.max_uses:
        return "الكوبون «" + code + "» استُعمل العدد المسموح به."
    if d(base) < d(coupon.min_invoice):
        return "الكوبون «" + code + "» يحتاج فاتورة لا تقل عن " + f"{d(coupon.min_invoice):,.2f}" + "."
    return ""


def coupon_discount(coupon: Coupon, base: Decimal) -> Decimal:
    base = max(Decimal(0), d(base))
    if d(coupon.percent) > 0:
        return min(base, money(base * d(coupon.percent)))
    return min(base, money(coupon.amount))


def promotion_problem(kind, product, category, percent, buy_qty, get_qty, get_percent, valid_from, valid_to) -> str:
    """PromotionProblem: the checks of the promotion screen, in their order."""
    if kind not in ("PERCENT", "BUY_GET"):
        return "اختر نوع العرض."
    if valid_from and valid_to and valid_to < valid_from:
        return "تاريخ نهاية العرض قبل بدايته."
    if kind == "PERCENT":
        if not percent or d(percent) <= 0:
            return "اكتب نسبة خصم العرض."
        if product is not None and category is not None:
            return "اختر الصنف أو التصنيف، لا الاثنين."
        return ""
    if product is None:
        return "اختر الصنف الذي يُشترى في العرض."
    if not buy_qty or d(buy_qty) <= 0 or not get_qty or d(get_qty) <= 0:
        return "اكتب كمية الشراء وكمية الهدية."
    if not get_percent or d(get_percent) <= 0:
        return "اكتب نسبة خصم الهدية (100% = مجانًا)."
    return ""


def coupon_setup_problem(percent, amount, valid_from, valid_to) -> str:
    """CouponSetupProblem: the checks of the coupon screen."""
    if valid_from and valid_to and valid_to < valid_from:
        return "تاريخ نهاية الكوبون قبل بدايته."
    if (d(percent or 0) > 0) == (d(amount or 0) > 0):
        return "اكتب نسبة الخصم أو مبلغه، واحدًا منهما."
    return ""


# The cases checked by tests/test_promotions.py and, through gen_web (Vectors.Promotions), by the C# engine.
DAY = date(2026, 12, 10)
CASES = [
    # (name, promotions, lines, day)
    ("category 10 %", [Promo(1, "PERCENT", category=5, percent=d("0.1"))],
     [Line(1, 5, d(2), d(1), d("12.35")), Line(2, 6, d(1), d(1), d(10))], DAY),
    ("all products, after the own discount", [Promo(2, "PERCENT", percent=d("0.15"))],
     [Line(1, 5, d(3), d(1), d("9.99"), d(2))], DAY),
    ("min quantity in pieces", [Promo(3, "PERCENT", product=1, percent=d("0.2"), min_qty=d(12))],
     [Line(1, 5, d(1), d(12), d(100)), Line(1, 5, d(5), d(1), d(9))], DAY),
    ("buy 2 get 1 of the same product", [Promo(4, "BUY_GET", product=1, buy_qty=d(2), get_qty=d(1))],
     [Line(1, 5, d(4), d(1), d(8)), Line(1, 5, d(3), d(1), d(8))], DAY),
    ("buy 1 get another at 50 %", [Promo(5, "BUY_GET", product=1, buy_qty=d(1), get_product=2, get_qty=d(1),
                                         get_percent=d("0.5"))],
     [Line(1, 5, d(2), d(1), d(10)), Line(2, 6, d(1), d(6), d(30)), Line(2, 6, d(1), d(1), d(5))], DAY),
    ("the biggest wins, a tie goes to the smaller id",
     [Promo(7, "PERCENT", percent=d("0.1")), Promo(6, "PERCENT", product=1, percent=d("0.1")),
      Promo(8, "PERCENT", category=6, percent=d("0.25"))],
     [Line(1, 5, d(1), d(1), d(50)), Line(2, 6, d(2), d(1), d(20))], DAY),
    ("out of dates and inactive", [Promo(9, "PERCENT", percent=d("0.5"), valid_to=date(2026, 12, 9)),
                                   Promo(10, "PERCENT", percent=d("0.5"), valid_from=date(2026, 12, 11)),
                                   Promo(11, "PERCENT", percent=d("0.5"), active=False),
                                   Promo(12, "PERCENT", percent=d("0.05"), valid_from=DAY, valid_to=DAY)],
     [Line(1, 5, d(1), d(1), d(40))], DAY),
    ("never more than the room", [Promo(13, "BUY_GET", product=1, buy_qty=d(1), get_qty=d(1))],
     [Line(1, 5, d(2), d(1), d(10), d(15))], DAY),
]

COUPONS = [
    # (coupon or None, code, base, day)
    (None, "X1", d(100), DAY),
    (Coupon(1, "OLD", percent=d("0.1"), valid_to=date(2026, 12, 1)), "OLD", d(100), DAY),
    (Coupon(2, "ONCE", amount=d(5), max_uses=1, used=1), "ONCE", d(100), DAY),
    (Coupon(3, "MIN", amount=d(5), min_invoice=d(1500)), "MIN", d("1499.99"), DAY),
    (Coupon(4, "P10", percent=d("0.1")), "P10", d("123.45"), DAY),
    (Coupon(5, "BIG", amount=d(500)), "BIG", d(80), DAY),
]
