"""Assembly and simple manufacturing (docs/123, module 13 of docs/69): the Python mirror of modAssembly (VBA) and AssemblyService
(C#).

The bill of materials of a product (ProductComponents) lists its components and the quantity of each for one piece, in the
smallest unit. A component tracks stock, is never the product itself nor a product made with it (any level). An assembly order
(a product, a quantity, a warehouse) is a draft whose lines are built again from the bill of materials: the quantity of a line =
the quantity for one piece x the quantity (4 decimals), its cost = that quantity x the average cost of the component (2 decimals).
Posting, in one transaction: each component leaves the warehouse at its average cost (move type 16), the product enters it
(type 17) at the cost of one piece = the components cost / the quantity (4 decimals), which updates its average; the value stays
in the stock of the same warehouse, so there is no journal entry. Unposting takes the product out again and puts the components
back, each average taken back with WeightedAverage of the opposite quantity at the cost of its move.
"""
from decimal import ROUND_HALF_UP, Decimal
from typing import Dict, List, Sequence, Tuple

MSG_PERMISSION = "ليست لديك صلاحية التجميع والتصنيع."
MSG_PRODUCT = "اختر الصنف المجمَّع (صنف يتابع المخزون)."
MSG_COMPONENT = "اختر المكوّن (صنف يتابع المخزون)."
MSG_SELF = "لا يكون الصنف مكوّنًا لنفسه."
MSG_CYCLE = "المكوّن يدخل في تجميعه الصنف المجمَّع نفسه، فلا يكون مكوّنًا له."
MSG_COMPONENT_QTY = "كمية المكوّن أكبر من صفر."
MSG_NO_BOM = "عرّف مكونات الصنف أولًا."
MSG_QTY = "الكمية المطلوب تجميعها أكبر من صفر."
MSG_WAREHOUSE = "اختر المخزن (مخزن نشط)."
MSG_NOT_DRAFT = "أمر التجميع غير موجود أو تم ترحيله."
MSG_NOT_POSTED = "أمر التجميع ليس مُرحَّلًا."
MSG_DELETE_DRAFT = "يُحذف أمر التجميع غير المرحَّل فقط. ألغِ ترحيله أولًا."
OPERATION_POST = "صرف مكونات التجميع"
OPERATION_UNPOST = "إلغاء ترحيل أمر التجميع"

# the checks of each operation, in their order (the warehouse and the closed period come from their modules)
COMPONENT_MESSAGES = [MSG_PERMISSION, MSG_PRODUCT, MSG_COMPONENT, MSG_SELF, MSG_CYCLE, MSG_COMPONENT_QTY]
HEADER_MESSAGES = [MSG_PERMISSION, MSG_PRODUCT, MSG_NO_BOM, MSG_QTY]
POST_MESSAGES = [MSG_PERMISSION, MSG_NOT_DRAFT, MSG_PRODUCT, MSG_NO_BOM]
UNPOST_MESSAGES = [MSG_PERMISSION, MSG_NOT_POSTED]

TT_ASSEMBLY_ISSUE = 16
TT_ASSEMBLY_RECEIPT = 17


def _r(v, places: int) -> Decimal:
    return Decimal(str(v)).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)


def line_qty(qty_per, quantity) -> Decimal:
    return _r(Decimal(str(qty_per)) * Decimal(str(quantity)), 4)


def unit_cost(components_cost, quantity) -> Decimal:
    q = Decimal(str(quantity))
    return Decimal(0) if q <= 0 else _r(Decimal(str(components_cost)) / q, 4)


def contains(bom: Dict[int, Sequence[int]], product: int, target: int, depth: int = 0) -> bool:
    """BomContains: is target a component of product at any level (a chain deeper than 20 counts as a loop)?"""
    if depth > 20:
        return True
    return any(c == target or contains(bom, c, target, depth + 1) for c in bom.get(product, ()))


def component_problem(allowed: bool, product_ok: bool, component_ok: bool, product: int, component: int,
                      bom: Dict[int, Sequence[int]], qty) -> str:
    if not allowed:
        return MSG_PERMISSION
    if not product_ok:
        return MSG_PRODUCT
    if not component_ok:
        return MSG_COMPONENT
    if product == component:
        return MSG_SELF
    if contains(bom, component, product):
        return MSG_CYCLE
    if qty is None or Decimal(str(qty)) <= 0:
        return MSG_COMPONENT_QTY
    return ""


def header_problem(allowed: bool, product_ok: bool, components: int, qty, warehouse_ok: bool) -> str:
    if not allowed:
        return MSG_PERMISSION
    if not product_ok:
        return MSG_PRODUCT
    if components == 0:
        return MSG_NO_BOM
    if qty is None or Decimal(str(qty)) <= 0:
        return MSG_QTY
    return "" if warehouse_ok else MSG_WAREHOUSE


def bom_cost(components: Sequence[Tuple[object, object]]) -> Decimal:
    """BomCost: (quantity for one piece, average cost) of each component; each line rounded to the cent."""
    return sum((_r(Decimal(str(q)) * Decimal(str(a)), 2) for q, a in components), Decimal(0))


def buildable(components: Sequence[Tuple[object, object]]) -> Decimal:
    """BuildableQty: (quantity for one piece, free stock of the warehouse) of each component -> whole pieces; 0 without any."""
    best = None
    for per, free in components:
        free = Decimal(str(free))
        n = Decimal(0) if free <= 0 else (free / Decimal(str(per))).to_integral_value(rounding="ROUND_FLOOR")
        best = n if best is None or n < best else best
    return best if best is not None else Decimal(0)


def order_lines(components: Sequence[Tuple[int, object, object]], quantity) -> Tuple[List[Tuple[int, Decimal, Decimal, Decimal]], Decimal]:
    """BuildAssemblyLines and the costs of PostAssembly: (component, quantity for one piece, average cost) -> the lines
    (component, quantity, cost, line cost) and the components cost."""
    lines, total = [], Decimal(0)
    for comp, per, avg in components:
        q = line_qty(per, quantity)
        cost = _r(q * Decimal(str(avg)), 2)
        lines.append((comp, q, Decimal(str(avg)), cost))
        total += cost
    return lines, total


def weighted_average(cur_qty, cur_avg, qty, cost) -> Decimal:
    """modSales.WeightedAverage."""
    cur_qty, cur_avg, qty, cost = (Decimal(str(v)) for v in (cur_qty, cur_avg, qty, cost))
    new_qty = cur_qty + qty
    if qty > 0:
        return cost if cur_qty <= 0 else _r((cur_qty * cur_avg + qty * cost) / new_qty, 4)
    if qty < 0 and new_qty > 0 and cur_qty > 0:
        v = _r((cur_qty * cur_avg + qty * cost) / new_qty, 4)
        return v if v >= 0 else cur_avg
    return cur_avg


def post(product: Tuple[int, object, object], quantity, components: Sequence[Tuple[int, object, object, object]]):
    """PostAssembly on (id, quantity, average) of the product and (id, quantity for one piece, on hand, average) of each
    component: the moves (product, quantity, cost, type), the new (quantity, average) of every product and the totals."""
    lines, total = order_lines([(c, per, avg) for c, per, _, avg in components], quantity)
    moves, after = [], {}
    for (comp, q, avg, _), (_, _, on_hand, _) in zip(lines, components):
        moves.append((comp, -q, avg, TT_ASSEMBLY_ISSUE))
        after[comp] = (Decimal(str(on_hand)) - q, avg)
    cost = unit_cost(total, quantity)
    pid, p_qty, p_avg = product
    moves.append((pid, Decimal(str(quantity)), cost, TT_ASSEMBLY_RECEIPT))
    after[pid] = (Decimal(str(p_qty)) + Decimal(str(quantity)), weighted_average(p_qty, p_avg, quantity, cost))
    return moves, after, total, cost


def unpost(state: Dict[int, Tuple[object, object]], moves: Sequence[Tuple[int, object, object, int]]):
    """UnpostAssembly: the moves undone, the last one first; state = (quantity, average) of each product."""
    out = {k: (Decimal(str(q)), Decimal(str(a))) for k, (q, a) in state.items()}
    for pid, q, cost, _ in reversed(list(moves)):
        cur_q, cur_a = out[pid]
        q = Decimal(str(q))
        out[pid] = (cur_q - q, weighted_average(cur_q, cur_a, -q, cost))
    return out
