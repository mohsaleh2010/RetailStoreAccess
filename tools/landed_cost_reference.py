"""Landed costs (docs/122, module 6 of docs/69): the Python mirror of modLandedCost (VBA) and LandedCostService (C#).

A landed cost document is the invoice of a service supplier (the shipper, the clearing agent, the customs) on one purchase
invoice. Its charges (freight, customs, clearance, insurance, other) are spread over the lines of the purchase invoice whose
product tracks stock, by value (the net amount of the line) or by quantity (its pieces = Quantity x UnitFactor); every line
but the last gets its share rounded to 2 decimals, the last one the rest. On posting, line after line:
  * on hand = the pieces of the product in the warehouses where it has a positive quantity;
  * the stock part = the whole share when on hand >= the pieces bought, nothing when there is no stock, else the share x
    on hand / pieces (2 decimals); the rest went with the pieces already sold (cost of sales);
  * the new average = the average + stock part / on hand (4 decimals): two moves per warehouse (out at the old average, in at
    the new one, type 15 LANDED_COST) carry the value, so the stock value of the moves stays the value of the stock.
The entry LANDED_COST: the stock of each warehouse by its moves, 5100 the rest of the charges, 1500 the VAT, 2100 the total.
"""
from decimal import ROUND_HALF_UP, Decimal
from typing import List, Optional, Sequence, Tuple

MSG_PERMISSION = "ليست لديك صلاحية تكاليف الاستيراد."
MSG_PURCHASE = "اختر فاتورة الشراء."
MSG_SUPPLIER = "اختر مورد الخدمة (الشاحن أو المخلّص أو الجمارك)."
MSG_METHOD = "اختر طريقة التوزيع: بالقيمة أو بالكمية."
MSG_TAX = "الضريبة لا تكون سالبة."
MSG_NOT_DRAFT = "المستند غير موجود أو تم ترحيله."
MSG_CHARGE_TYPE = "اختر نوع التكلفة."
MSG_AMOUNT = "المبلغ أكبر من صفر."
MSG_NO_CHARGES = "أضف تكاليف الشحن أو الجمارك أو التخليص أولًا."
MSG_NO_LINES = "لا توجد في فاتورة الشراء أصناف تتابع المخزون."
MSG_ZERO_VALUE = "قيمة أصناف فاتورة الشراء صفر: وزّع بالكمية."
MSG_NOT_POSTED = "المستند ليس مُرحَّلًا."
MSG_MOVED_1 = "تحرّك الصنف "
MSG_MOVED_2 = " بعد ترحيل تكاليف الاستيراد عليه، فلا يُلغى ترحيلها."
MSG_DELETE_DRAFT = "يُحذف المستند غير المرحَّل فقط. ألغِ ترحيله أولًا."

# the checks of each operation, in their order (the currency and the closed period come from their modules)
HEADER_MESSAGES = [MSG_PERMISSION, MSG_PURCHASE, MSG_SUPPLIER, MSG_METHOD, MSG_TAX]
CHARGE_MESSAGES = [MSG_PERMISSION, MSG_NOT_DRAFT, MSG_CHARGE_TYPE, MSG_AMOUNT]
POST_MESSAGES = [MSG_PERMISSION, MSG_NOT_DRAFT, MSG_SUPPLIER, MSG_NO_CHARGES, MSG_NO_LINES, MSG_ZERO_VALUE]
UNPOST_MESSAGES = [MSG_PERMISSION, MSG_NOT_POSTED, MSG_MOVED_1]

CHARGE_TYPES = ["FREIGHT", "CUSTOMS", "CLEARANCE", "INSURANCE", "OTHER"]


def _r(v, places: int) -> Decimal:
    q = Decimal(1).scaleb(-places)
    return Decimal(str(v)).quantize(q, rounding=ROUND_HALF_UP)


def header_problem(allowed: bool, purchase_ok: bool, supplier_ok: bool, method: str, tax) -> str:
    if not allowed:
        return MSG_PERMISSION
    if not purchase_ok:
        return MSG_PURCHASE
    if not supplier_ok:
        return MSG_SUPPLIER
    if method not in ("VALUE", "QTY"):
        return MSG_METHOD
    if Decimal(str(tax or 0)) < 0:
        return MSG_TAX
    return ""


def charge_problem(allowed: bool, draft: bool, charge_type: str, amount) -> str:
    if not allowed:
        return MSG_PERMISSION
    if not draft:
        return MSG_NOT_DRAFT
    if charge_type not in CHARGE_TYPES:
        return MSG_CHARGE_TYPE
    if Decimal(str(amount or 0)) <= 0:
        return MSG_AMOUNT
    return ""


def allocate(lines: Sequence[Tuple[int, object, object]], total, method: str) -> Tuple[List[Decimal], str]:
    """lines = (id, pieces, value) in the order of the invoice. -> the share of each line, or a message."""
    if not lines:
        return [], MSG_NO_LINES
    bases = [Decimal(str(p if method == "QTY" else v)) for _, p, v in lines]
    whole = sum(bases)
    if whole <= 0:
        return [], MSG_ZERO_VALUE if method == "VALUE" else MSG_NO_LINES
    total = Decimal(str(total))
    shares, given = [], Decimal(0)
    for i, b in enumerate(bases):
        if i == len(bases) - 1:
            shares.append(total - given)
        else:
            s = _r(total * b / whole, 2)
            shares.append(s)
            given += s
    return shares, ""


def stock_part(share, pieces, on_hand) -> Decimal:
    """The part of the share that stays on the stock still on hand; the rest goes to the cost of sales."""
    share, pieces, on_hand = Decimal(str(share)), Decimal(str(pieces)), Decimal(str(on_hand))
    if on_hand <= 0:
        return Decimal(0)
    if on_hand >= pieces:
        return share
    return _r(share * on_hand / pieces, 2)


def new_average(avg, part, on_hand) -> Decimal:
    avg, part, on_hand = Decimal(str(avg)), Decimal(str(part)), Decimal(str(on_hand))
    if on_hand <= 0 or part == 0:
        return avg
    return _r(avg + part / on_hand, 4)


def post_line(share, pieces, warehouses: Sequence[Tuple[int, object]], avg):
    """warehouses = (id, quantity) of the product. -> (on hand, average after, moves [(warehouse, qty, cost)], stock value,
    cost part)."""
    held = [(w, Decimal(str(q))) for w, q in warehouses if Decimal(str(q)) > 0]
    on_hand = sum((q for _, q in held), Decimal(0))
    part = stock_part(share, pieces, on_hand)
    after = new_average(avg, part, on_hand)
    avg = Decimal(str(avg))
    moves = []
    if after != avg:
        for w, q in held:
            moves += [(w, -q, avg), (w, q, after)]
    value = _r(sum((q * c for _, q, c in moves), Decimal(0)), 2)
    return on_hand, after, moves, value, Decimal(str(share)) - value


def journal(charges, tax, stock_by_warehouse: dict, supplier_total=None):
    """The entry: [(account, debit, credit)]. stock_by_warehouse = {warehouse: value of its moves}."""
    charges, tax = Decimal(str(charges)), Decimal(str(tax))
    lines = []
    stock_total = Decimal(0)
    for w, v in sorted(stock_by_warehouse.items()):
        v = _r(v, 2)
        stock_total += v
        if v != 0:
            acc = 1400 if w == 1 else 140000 + w
            lines.append((acc, max(v, 0), max(-v, 0)))
    sold = charges - stock_total
    if sold != 0:
        lines.append((5100, max(sold, 0), max(-sold, 0)))
    if tax != 0:
        lines.append((1500, tax, Decimal(0)))
    lines.append((2100, Decimal(0), charges + tax))
    return lines


def unpost_problem(allowed: bool, posted: bool, moved_product: Optional[str]) -> str:
    if not allowed:
        return MSG_PERMISSION
    if not posted:
        return MSG_NOT_POSTED
    if moved_product:
        return MSG_MOVED_1 + moved_product + MSG_MOVED_2
    return ""
