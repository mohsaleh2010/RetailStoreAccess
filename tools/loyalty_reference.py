"""Loyalty points and gift cards (docs/118): Python mirror of modLoyalty and of LoyaltyService (C#).

Points: every sales invoice of a registered customer (not the cash customer, not a gift card customer) from
Settings.LoyaltyStartDate earns Int((invoice total - its returns) / LoyaltyEarnAmount) points; a return lowers the
points of its invoice. Redeeming points makes a coupon (docs/114) of one use worth points x LoyaltyPointValue for
LoyaltyCouponDays days. A gift card is sold by a receipt voucher on a customer of its own, so its balance is the
credit balance of that customer and it is spent at the POS by a credit sale to that customer."""

from decimal import Decimal as D, ROUND_FLOOR, ROUND_HALF_EVEN

MSG_DISABLED = "نقاط الولاء غير مفعَّلة: فعّلها من شاشة نقاط الولاء وبطاقات الهدايا."
MSG_CUSTOMER = "اختر العميل."
MSG_CASH_CUSTOMER = "لا تُحسب نقاط للعميل النقدي ولا لعميل بطاقة هدية."
MSG_POINTS = "اكتب عدد النقاط."
MSG_VALUE = "قيمة النقطة صفر: اكتبها في إعدادات نقاط الولاء."
MSG_ADJUST_NOTE = "اكتب سبب تعديل النقاط في الملاحظات."
MSG_COUPON_USED = "استُعمل كوبون هذا الاستبدال في فاتورة، فلا يُلغى."
MSG_CARD_AMOUNT = "اكتب قيمة البطاقة."


def invoice_points(total, returned, earn_amount) -> int:
    """The points of an invoice: Int((total - returns) / the amount of a point), never below 0."""
    earn = D(str(earn_amount))
    if earn <= 0:
        return 0
    net = D(str(total)) - D(str(returned or 0))
    if net <= 0:
        return 0
    return int((net / earn).to_integral_value(rounding=ROUND_FLOOR))


def redeem_value(points, point_value) -> D:
    """The coupon of a redemption: points x the value of a point, to the cent (half to even, as VBA Round)."""
    return (D(int(points)) * D(str(point_value))).quantize(D("0.01"), ROUND_HALF_EVEN)


def redeem_problem(enabled, customer_id, is_excluded, points, balance, min_redeem, point_value) -> str:
    """modLoyalty.RedeemProblem: the checks of a redemption, in their order ("" = fine)."""
    if not enabled:
        return MSG_DISABLED
    if not customer_id:
        return MSG_CUSTOMER
    if is_excluded:
        return MSG_CASH_CUSTOMER
    if points is None or int(points) <= 0:
        return MSG_POINTS
    if int(points) < int(min_redeem):
        return f"أقل عدد يُستبدل {int(min_redeem)} نقطة."
    if int(points) > int(balance):
        return f"النقاط أكبر من رصيد العميل ({int(balance)} نقطة)."
    if D(str(point_value)) <= 0:
        return MSG_VALUE
    return ""


def adjust_problem(enabled, customer_id, is_excluded, points, balance, notes) -> str:
    """modLoyalty.AdjustProblem: a manual adjustment (+ or -) with its reason; the balance never goes below 0."""
    if not enabled:
        return MSG_DISABLED
    if not customer_id:
        return MSG_CUSTOMER
    if is_excluded:
        return MSG_CASH_CUSTOMER
    if points is None or int(points) == 0:
        return MSG_POINTS
    if not (notes or "").strip():
        return MSG_ADJUST_NOTE
    if int(balance) + int(points) < 0:
        return f"النقاط أكبر من رصيد العميل ({int(balance)} نقطة)."
    return ""


def card_name(code, holder="") -> str:
    """The name of the customer of a gift card."""
    holder = (holder or "").strip()
    return f"بطاقة هدية {code}" + (f" - {holder}" if holder else "")


# (total, returned, earn amount) -> points
CASES = [(100, 0, 10, 10), (99.99, 0, 10, 9), (250, 50, 10, 20), (100, 100, 10, 0), (100, 0, 0, 0), (57, 0, 2.5, 22),
         (1000, 1, 100, 9)]

MSG_MIN = "أقل عدد يُستبدل "
MSG_OVER = "النقاط أكبر من رصيد العميل ("
# the messages of RedeemProblem and AdjustProblem, in their order (VBA, C# and Python)
REDEEM_MESSAGES = [MSG_DISABLED, MSG_CUSTOMER, MSG_CASH_CUSTOMER, MSG_POINTS, MSG_MIN, MSG_OVER, MSG_VALUE]
ADJUST_MESSAGES = [MSG_DISABLED, MSG_CUSTOMER, MSG_CASH_CUSTOMER, MSG_POINTS, MSG_ADJUST_NOTE, MSG_OVER]
