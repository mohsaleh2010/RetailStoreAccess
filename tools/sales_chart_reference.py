"""Python mirror of the sales chart of the dashboard (docs/113): modDashboard.SalesChartDayIndex /
SalesChartMonthIndex / SalesChartMax / SalesChartBarHeight in Access and HomeReports.DailySeries /
MonthlySeries on the web. Tested in tests/test_sales_chart.py against the VBA (LibreOffice) and the queries."""

from datetime import date, timedelta
from typing import Dict, List, Sequence, Tuple

DAYS, MONTHS = 30, 12
MIN_BAR = 30                 # twips: a positive figure always shows a bar


def first_day(today: date) -> date:
    """The first of the 30 days (HomeReports.LastDays)."""
    return today - timedelta(days=DAYS - 1)


def first_month(today: date) -> date:
    """The first of the 12 months (HomeReports.Months)."""
    y, m = today.year, today.month - (MONTHS - 1)
    while m < 1:
        y, m = y - 1, m + 12
    return date(y, m, 1)


def day_index(sale_date: date, first: date) -> int:
    """The bar of a day, 1 = the first of the 30 days."""
    return (sale_date - first).days + 1


def month_index(year: int, month: int, first: date) -> int:
    """The bar of a month, 1 = the first of the 12 months."""
    return (year - first.year) * 12 + (month - first.month) + 1


def chart_max(values: Sequence[float]) -> float:
    """The highest figure (0 when none is positive)."""
    return max([0.0] + [v for v in values if v > 0])


def bar_height(value: float, max_value: float, room: int) -> int:
    """The height of a bar in twips: in proportion to the highest figure, at least MIN_BAR, never above the room;
    0 (no bar) for no sale or more returns than sales. VBA CLng rounds half to even, as Python round()."""
    if value <= 0 or max_value <= 0 or room <= 0:
        return 0
    h = round(room * (value / max_value))
    return min(max(h, MIN_BAR), room)


def daily_values(rows: List[Tuple[date, float]], today: date) -> List[float]:
    """The 30 figures, oldest first (rows = SaleDate, NetSalesTotal of DailySalesQuery)."""
    first, out = first_day(today), [0.0] * DAYS
    for d, v in rows:
        k = day_index(d, first)
        if 1 <= k <= DAYS:
            out[k - 1] += v
    return out


def monthly_values(rows: List[Tuple[int, int, float]], today: date) -> List[float]:
    """The 12 figures, oldest first (rows = SalesYear, SalesMonth, NetSalesTotal of MonthlySalesQuery)."""
    first, out = first_month(today), [0.0] * MONTHS
    for y, m, v in rows:
        k = month_index(y, m, first)
        if 1 <= k <= MONTHS:
            out[k - 1] += v
    return out


def heights(values: Sequence[float], room: int) -> Dict[int, int]:
    """The height of every bar (1-based) for a panel of the given room."""
    top = chart_max(values)
    return {i + 1: bar_height(v, top, room) for i, v in enumerate(values)}
