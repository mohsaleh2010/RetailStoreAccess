"""Batches and expiry (docs/121, module 5 of docs/69): Python mirror of modBatches and of BatchService (C#).

A product marked HasExpiry has batches (ProductBatches) per warehouse: a number, an expiry date and the day it was received
(the date of the purchase invoice when one is chosen). The quantity of a batch is the sum of its moves (BatchMoves):
RECEIVE +, SALE - (written after the sale by SyncBatches, first expiry first out: FEFO), RETURN + (back to the batches the
sale line took, the latest expiry first), WRITE_OFF - (a stock issue voucher to the waste party), ADJUST +/- (with a reason),
TRANSFER - then + (to the same batch number in another warehouse).

A sale line takes only from the batches of its warehouse received on or before its day that have not expired on it; the
pieces it could not take stay in the report BATCHES_MISSING until a batch is recorded."""

from datetime import date

MSG_PRODUCT = "اختر الصنف."
MSG_NOT_TRACKED = "الصنف لا يُتتبع بالتشغيلة: علّم «يُتتبع بالتشغيلة وتاريخ الانتهاء» في شاشة التشغيلات."
MSG_WAREHOUSE = "اختر المخزن."
MSG_BATCH_NO = "اكتب رقم التشغيلة."
MSG_BATCH_LONG = "رقم التشغيلة أطول من 30 حرفًا."
MSG_EXPIRY = "اكتب تاريخ الانتهاء."
MSG_PRODUCTION = "تاريخ الإنتاج بعد تاريخ الانتهاء."
MSG_QTY = "الكمية أكبر من صفر."
MSG_OTHER_EXPIRY = "التشغيلة مسجلة من قبل في هذا المخزن بتاريخ انتهاء آخر: "
MSG_NOT_ON_PURCHASE = "الصنف ليس في فاتورة الشراء المختارة."
MSG_ALERT = "أيام التنبيه لا تكون سالبة"
MSG_PICK_BATCH = "اختر تشغيلة من القائمة."
MSG_ADJUST_QTY = "اكتب كمية التسوية: موجبة للزيادة وسالبة للنقص."
MSG_REASON = "اكتب سبب التسوية."
MSG_OVER = "الكمية أكبر من رصيد التشغيلة ("
MSG_SAME_WAREHOUSE = "اختر مخزنًا غير مخزن التشغيلة."
MSG_NO_WASTE = "لا توجد جهة هالك نشطة: أضفها في جهات الصرف والاستلام المخزني."
MSG_NO_EXPIRED = "لا توجد تشغيلات منتهية لها رصيد في هذا المخزن."
MSG_HAS_MOVES = "للتشغيلة حركات غير الاستلام، فلا تُحذف: سوِّها أو أتلفها."

RECEIVE_MESSAGES = [MSG_PRODUCT, MSG_NOT_TRACKED, MSG_WAREHOUSE, MSG_BATCH_NO, MSG_BATCH_LONG, MSG_EXPIRY,
                    MSG_PRODUCTION, MSG_QTY, MSG_OTHER_EXPIRY, MSG_NOT_ON_PURCHASE]
ADJUST_MESSAGES = [MSG_PICK_BATCH, MSG_ADJUST_QTY, MSG_REASON, MSG_OVER]
TRANSFER_MESSAGES = [MSG_PICK_BATCH, MSG_WAREHOUSE, MSG_SAME_WAREHOUSE, MSG_QTY, MSG_OVER, MSG_OTHER_EXPIRY]
WRITE_OFF_MESSAGES = [MSG_PICK_BATCH, MSG_QTY, MSG_OVER, MSG_NO_WASTE]
EXPIRED_MESSAGES = [MSG_WAREHOUSE, MSG_NO_EXPIRED, MSG_NO_WASTE]


def days_left(expiry: date, today: date) -> int:
    return (expiry - today).days


def expiry_state(remaining, expiry: date, today: date, alert_days: int) -> str:
    """ExpiryState of BatchListQuery: EMPTY, EXPIRED (the day after its expiry), NEAR (within the alert days) or OK."""
    if remaining <= 0:
        return "EMPTY"
    left = days_left(expiry, today)
    if left < 0:
        return "EXPIRED"
    return "NEAR" if left <= alert_days else "OK"


def fefo(batches, need, on_day: date):
    """The batches a sale line of `need` pieces on `on_day` takes from: batches = [(id, expiry, received, remaining)];
    only those with a quantity, received on or before the day and not expired on it, the first expiry first (then the
    smaller id). Returns ([(id, taken)], what is left untaken)."""
    out = []
    for bid, expiry, received, remaining in sorted(batches, key=lambda b: (b[1], b[0])):
        if need <= 0:
            break
        if remaining <= 0 or received > on_day or expiry < on_day:
            continue
        take = min(need, remaining)
        out.append((bid, take))
        need -= take
    return out, need


def return_back(taken, need):
    """A returned piece goes back to a batch its sale line took from, the latest expiry first (then the bigger id):
    taken = [(id, expiry, taken less already returned)]. Returns ([(id, back)], what is left)."""
    out = []
    for bid, _expiry, left in sorted(taken, key=lambda b: (b[1], b[0]), reverse=True):
        if need <= 0:
            break
        if left <= 0:
            continue
        back = min(need, left)
        out.append((bid, back))
        need -= back
    return out, need


def gdate(d: date) -> str:
    return d.strftime("%Y/%m/%d")


def receive_problem(product_id, tracked, warehouse_ok, batch_no, expiry, production, quantity, other_expiry=None,
                    on_purchase=True) -> str:
    """modBatches.ReceiveBatchProblem after the permission; other_expiry = the expiry of the same batch number in the
    warehouse when it differs."""
    batch_no = (batch_no or "").strip()
    if product_id <= 0:
        return MSG_PRODUCT
    if not tracked:
        return MSG_NOT_TRACKED
    if not warehouse_ok:
        return MSG_WAREHOUSE
    if not batch_no:
        return MSG_BATCH_NO
    if len(batch_no) > 30:
        return MSG_BATCH_LONG
    if expiry is None:
        return MSG_EXPIRY
    if production is not None and production > expiry:
        return MSG_PRODUCTION
    if quantity <= 0:
        return MSG_QTY
    if other_expiry is not None:
        return MSG_OTHER_EXPIRY + gdate(other_expiry)
    if not on_purchase:
        return MSG_NOT_ON_PURCHASE
    return ""


def over(remaining) -> str:
    return MSG_OVER + f"{remaining:g}" + ")."


def adjust_problem(batch_found, quantity, reason, remaining) -> str:
    if not batch_found:
        return MSG_PICK_BATCH
    if quantity == 0:
        return MSG_ADJUST_QTY
    if not (reason or "").strip():
        return MSG_REASON
    if remaining + quantity < 0:
        return over(remaining)
    return ""


def transfer_problem(batch_found, from_wh, to_wh, to_ok, quantity, remaining, other_expiry=None) -> str:
    if not batch_found:
        return MSG_PICK_BATCH
    if not to_ok:
        return MSG_WAREHOUSE
    if to_wh == from_wh:
        return MSG_SAME_WAREHOUSE
    if quantity <= 0:
        return MSG_QTY
    if quantity > remaining:
        return over(remaining)
    if other_expiry is not None:
        return MSG_OTHER_EXPIRY + gdate(other_expiry)
    return ""


def write_off_problem(batch_found, quantity, remaining, waste_party) -> str:
    if not batch_found:
        return MSG_PICK_BATCH
    if quantity <= 0:
        return MSG_QTY
    if quantity > remaining:
        return over(remaining)
    if not waste_party:
        return MSG_NO_WASTE
    return ""


CASES = [  # remaining, expiry, today, alert days -> state
    (5, date(2026, 12, 11), date(2026, 12, 12), 30, "EXPIRED"),
    (5, date(2026, 12, 12), date(2026, 12, 12), 30, "NEAR"),
    (5, date(2027, 1, 11), date(2026, 12, 12), 30, "NEAR"),
    (5, date(2027, 1, 12), date(2026, 12, 12), 30, "OK"),
    (0, date(2020, 1, 1), date(2026, 12, 12), 30, "EMPTY"),
    (2, date(2026, 12, 13), date(2026, 12, 12), 0, "OK"),
]
