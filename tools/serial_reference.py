"""Serial numbers, warranty and repairs (docs/119): Python mirror of modSerials and of SerialService (C#).

A product marked HasSerial has one row of ProductSerials per piece: received (one serial per line, all or nothing),
linked to a sales invoice that has the product (never more serials than its pieces), then SOLD to the customer of the
invoice with a warranty of WarrantyMonths months from the invoice date; a serial that comes back is put in stock again.
A repair request is in the warranty when the serial was sold and its warranty has not ended on the day it is opened."""

import calendar
from datetime import date

MSG_PRODUCT = "اختر الصنف."
MSG_NOT_TRACKED = "الصنف لا يُتتبع بالرقم التسلسلي: علّم «يُتتبع بالرقم التسلسلي» في شاشة الأرقام التسلسلية."
MSG_NO_SERIALS = "اكتب الأرقام التسلسلية: رقم في كل سطر."
MSG_TOO_LONG = "الرقم التسلسلي أطول من 50 حرفًا: "
MSG_DUPLICATE = "الرقم مكرر في القائمة: "
MSG_EXISTS = "الرقم مسجل من قبل لهذا الصنف: "
MSG_NOT_ON_PURCHASE = "الصنف ليس في فاتورة الشراء المختارة."
MSG_INVOICE = "اختر فاتورة البيع."
MSG_NOT_ON_SALE = "الصنف ليس في فاتورة البيع المختارة."
MSG_UNKNOWN = "الرقم غير مسجل لهذا الصنف: "
MSG_SOLD = "الرقم مباع من قبل: "
MSG_PICK_SERIAL = "اختر رقمًا تسلسليًا من القائمة."
MSG_IN_STOCK = "الرقم في المخزون من قبل."
MSG_OPEN_REPAIR = "للرقم طلب صيانة لم يُسلَّم بعد."
MSG_DELETE_SOLD = "لا يُحذف رقم مباع: أرجعه للمخزون أولًا."
MSG_HAS_REPAIRS = "للرقم طلبات صيانة، فلا يُحذف."
MSG_PROBLEM = "اكتب العطل."
MSG_PICK_REPAIR = "اختر طلب صيانة من القائمة."
MSG_NOT_OPEN = "الطلب ليس مفتوحًا."
MSG_RESULT = "اكتب نتيجة الإصلاح."
MSG_COST = "التكلفة لا تكون سالبة."
MSG_DELIVER_AFTER = "سلِّم الطلب بعد إنهاء الإصلاح."
MSG_DELETE_OPEN = "لا يُحذف إلا طلب مفتوح."
MSG_WARRANTY = "مدة الضمان لا تكون سالبة"

RECEIVE_MESSAGES = [MSG_PRODUCT, MSG_NOT_TRACKED, MSG_NO_SERIALS, MSG_TOO_LONG, MSG_DUPLICATE, MSG_EXISTS,
                    MSG_NOT_ON_PURCHASE]
SELL_MESSAGES = [MSG_PRODUCT, MSG_INVOICE, MSG_NOT_ON_SALE, MSG_NO_SERIALS, MSG_DUPLICATE, MSG_UNKNOWN, MSG_SOLD]
REPAIR_MESSAGES = [MSG_PICK_REPAIR, MSG_NOT_OPEN, MSG_RESULT, MSG_COST]


def serial_list(text: str):
    """The serials typed: one per line, spaces around them dropped, empty lines skipped."""
    text = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    return [s.replace("\t", " ").strip() for s in text.split("\n") if s.replace("\t", " ").strip()]


def duplicate(serials) -> str:
    """The first serial typed twice (letters compared without case), else ""."""
    for i, a in enumerate(serials):
        for b in serials[i + 1:]:
            if a.casefold() == b.casefold():
                return a
    return ""


def warranty_end(sale_date: date, months: int):
    """DateAdd("m", months, sale date): the same day, or the last day of a shorter month; None without a warranty."""
    if months <= 0:
        return None
    m = sale_date.month - 1 + months
    y, m = sale_date.year + m // 12, m % 12 + 1
    return date(y, m, min(sale_date.day, calendar.monthrange(y, m)[1]))


def in_warranty(until, on: date) -> bool:
    return until is not None and on <= until


def pieces_left(pieces, linked) -> float:
    return max(float(pieces) - linked, 0)


def receive_problem(product_id, tracked, serials, existing, on_purchase=True) -> str:
    """modSerials.ReceiveSerialsProblem after the permission: existing = the serials of the product (any case)."""
    if product_id <= 0:
        return MSG_PRODUCT
    if not tracked:
        return MSG_NOT_TRACKED
    if not serials:
        return MSG_NO_SERIALS
    for s in serials:
        if len(s) > 50:
            return MSG_TOO_LONG + s
    d = duplicate(serials)
    if d:
        return MSG_DUPLICATE + d
    known = {e.casefold() for e in existing}
    for s in serials:
        if s.casefold() in known:
            return MSG_EXISTS + s
    if not on_purchase:
        return MSG_NOT_ON_PURCHASE
    return ""


def sell_problem(product_id, invoice_id, on_invoice, serials, statuses, left) -> str:
    """modSerials.SellSerialsProblem after the permission: statuses = serial (casefold) -> IN_STOCK / SOLD."""
    if product_id <= 0:
        return MSG_PRODUCT
    if invoice_id <= 0:
        return MSG_INVOICE
    if not on_invoice:
        return MSG_NOT_ON_SALE
    if not serials:
        return MSG_NO_SERIALS
    d = duplicate(serials)
    if d:
        return MSG_DUPLICATE + d
    for s in serials:
        st = statuses.get(s.casefold())
        if st is None:
            return MSG_UNKNOWN + s
        if st != "IN_STOCK":
            return MSG_SOLD + s
    if len(serials) > left:
        return f"عدد الأرقام أكبر من قطع الصنف الباقية بلا أرقام في الفاتورة ({left:g})."
    return ""


def finish_problem(status, result, cost) -> str:
    if not status:
        return MSG_PICK_REPAIR
    if status != "OPEN":
        return MSG_NOT_OPEN
    if not (result or "").strip():
        return MSG_RESULT
    if cost < 0:
        return MSG_COST
    return ""


CASES = [  # sale date, months, warranty end
    (date(2026, 1, 31), 1, date(2026, 2, 28)),
    (date(2024, 1, 31), 1, date(2024, 2, 29)),
    (date(2026, 3, 15), 12, date(2027, 3, 15)),
    (date(2026, 11, 30), 3, date(2027, 2, 28)),
    (date(2026, 5, 1), 0, None),
]
