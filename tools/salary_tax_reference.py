"""The Egyptian salary tax (docs/117): Python mirror of modPayroll.AnnualSalaryTax / MonthlySalaryTax and of
PayrollService.AnnualSalaryTax / MonthlySalaryTax (C#).

Brackets = (UpTo, rate, FlatAbove) in order, UpTo 0 = the last bracket with no top. When the yearly income is above
the FlatAbove of a bracket, the brackets before it are dropped: the income up to its top is taxed at its rate (the
last such bracket counts), then what is above at the following brackets (law 7 of 2024)."""

from decimal import Decimal as D, ROUND_HALF_EVEN

# law 7 of 2024: the seed rows of SalaryTaxBrackets
BRACKETS = [(40000, D("0"), 0), (55000, D("0.1"), 600000), (70000, D("0.15"), 700000), (200000, D("0.2"), 800000),
            (400000, D("0.225"), 900000), (1200000, D("0.25"), 1200000), (0, D("0.275"), 0)]
EXEMPTION = 20000


def ordered(brackets):
    """The brackets with a top in ascending order, then the one with no top (UpTo = 0)."""
    tops = sorted((b for b in brackets if D(b[0]) > 0), key=lambda b: D(b[0]))
    return tops + [b for b in brackets if D(b[0]) <= 0][:1]


def annual_tax(income, brackets=BRACKETS) -> D:
    income = D(income)
    if income <= 0:
        return D(0)
    rows = [(D(t), D(r), D(f)) for t, r, f in ordered(brackets)]
    if not rows:
        return D(0)
    k = -1
    for i, (_, _, flat) in enumerate(rows):
        if flat > 0 and income > flat:
            k = i
    tax, lower = D(0), D(0)
    if k >= 0:
        top, rate, _ = rows[k]
        upper = top if 0 < top < income else income
        tax, lower = upper * rate, upper
    for top, rate, _ in rows[k + 1:]:
        if income > lower:
            upper = top if 0 < top < income else income
            if upper > lower:
                tax += (upper - lower) * rate
                lower = upper
    return tax.quantize(D("0.01"), ROUND_HALF_EVEN)


def monthly_tax(taxable, exemption=EXEMPTION, brackets=BRACKETS) -> D:
    """The tax of a month: (taxable x 12 - exemption) rounded down to 10, taxed, / 12 (banker's rounding)."""
    annual = D(taxable) * 12 - D(exemption)
    if annual <= 0:
        return D(0)
    annual = (annual / 10).to_integral_value(rounding="ROUND_FLOOR") * 10
    return (annual_tax(annual, brackets) / 12).quantize(D("0.01"), ROUND_HALF_EVEN)
