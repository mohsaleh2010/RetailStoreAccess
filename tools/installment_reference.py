"""Python mirror of the instalment rules of modInstallments (docs/115), also written for xUnit by gen_web
(Vectors.Installments): the schedule of a plan and the paid part of each instalment.

  * each instalment = the amount / the count rounded down to the cent, the last one takes the rest;
  * instalment k falls on the first due date + (k - 1) x the interval in months (VBA DateAdd "m": a day
    the month does not have becomes its last day, always counted from the first date);
  * the paid part of the plan pays the instalments in their order; an instalment is late when its due date
    has passed and something of it is left.
"""

import calendar
from datetime import date
from decimal import Decimal
from typing import List, Tuple

MAX_COUNT = 120

# the messages of InstallmentPlanProblem / InstallmentCollectProblem, in their order (VBA, C# and Python)
PLAN_MESSAGES = [
    "لا تملك صلاحية الإضافة في شاشة البيع بالتقسيط.",
    "اختر فاتورة البيع.",
    "جدول أقساط من قبل.",
    "ليس عليها متبقٍ آجل يُقسَّط.",
    "سُدِّدت كلها، فلا يبقى ما يُقسَّط.",
    "عدد الأقساط من 1 إلى 120.",
    "الفترة بين الأقساط من 1 إلى 12 شهرًا.",
    "أدخل تاريخ أول قسط.",
    "مبلغ القسط أقل من 0.01: قلّل عدد الأقساط.",
    "تاريخ أول قسط لا يسبق تاريخ الفاتورة.",
]
COLLECT_MESSAGES = [
    "لا تملك صلاحية الإضافة في شاشة البيع بالتقسيط.",
    "لا تملك صلاحية سندات القبض.",
    "اختر جدول الأقساط.",
    "أقساط هذا الجدول سُدِّدت كلها.",
    "المبلغ يجب أن يكون أكبر من صفر.",
    "الباقي من أقساط الجدول ",
]


def add_months(d: date, months: int) -> date:
    """VBA DateAdd("m", months, d)."""
    total = d.year * 12 + (d.month - 1) + months
    y, m = divmod(total, 12)
    m += 1
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def amounts(financed: Decimal, count: int) -> List[Decimal]:
    part = Decimal(int((financed * 100) // count)) / 100
    return [part] * (count - 1) + [financed - part * (count - 1)]


def schedule(financed: Decimal, count: int, first_due: date, interval: int) -> List[Tuple[int, date, Decimal]]:
    return [(k, add_months(first_due, (k - 1) * interval), a)
            for k, a in enumerate(amounts(financed, count), start=1)]


def paid_parts(line_amounts: List[Decimal], paid: Decimal) -> List[Tuple[Decimal, Decimal]]:
    """(paid part, left part) of each instalment, as qryInstallmentStatus."""
    out, up_to = [], Decimal(0)
    for a in line_amounts:
        up_to += a
        if paid >= up_to:
            out.append((a, Decimal(0)))
        elif paid <= up_to - a:
            out.append((Decimal(0), a))
        else:
            out.append((paid - up_to + a, up_to - paid))
    return out


def plan_paid(financed: Decimal, allocated: Decimal, returned: Decimal) -> Decimal:
    """qryInstallmentPlanPaid: what was linked to the invoice and its returns, never above the plan."""
    return min(financed, allocated + returned)


def late(due: date, left: Decimal, today: date) -> bool:
    return left > 0 and due < today


# the cases written for xUnit: (financed, count, first due, interval, paid)
CASES = [
    (Decimal("900"), 3, date(2026, 1, 15), 1, Decimal("400")),
    (Decimal("1000"), 3, date(2026, 1, 31), 1, Decimal("333.33")),
    (Decimal("1000.01"), 4, date(2026, 8, 31), 2, Decimal("0")),
    (Decimal("0.05"), 5, date(2024, 2, 29), 12, Decimal("0.05")),
    (Decimal("12345.67"), 12, date(2026, 3, 31), 1, Decimal("5000")),
]
