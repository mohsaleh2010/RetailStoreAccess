namespace RetailStore.Domain.Sales;

/// <summary>An instalment of a plan with its paid part and what is left of it.</summary>
public sealed record InstallmentPart(int No, DateTime DueDate, decimal Amount, decimal PaidPart, decimal LeftPart)
{
    /// <summary>Late: its due date has passed and something of it is left.</summary>
    public bool IsLate(DateTime today) => LeftPart > 0 && DueDate.Date < today.Date;

    public int DaysLate(DateTime today) => IsLate(today) ? (today.Date - DueDate.Date).Days : 0;

    /// <summary>The state of frmInstallments (lstLines): paid, late, due today or coming.</summary>
    public string StateName(DateTime today) =>
        LeftPart <= 0 ? "مسدَّد" : DueDate.Date < today.Date ? "متأخر" : DueDate.Date == today.Date ? "مستحق اليوم" : "قادم";
}

/// <summary>The schedule of an instalment plan (modInstallments, docs/115; Python tools/installment_reference.py):
/// each instalment = the amount / the count rounded down to the cent, the last one takes the rest; instalment k falls on the
/// first due date + (k - 1) x the interval in months (VBA DateAdd "m" = AddMonths: a day the month does not have becomes its
/// last day, always from the first date); the paid part of the plan pays the instalments in their order
/// (qryInstallmentStatus).</summary>
public static class InstallmentSchedule
{
    public const int MaxCount = 120;

    /// <summary>modInstallments.InstallmentAmount.</summary>
    public static decimal Amount(decimal financed, int count, int no)
    {
        decimal part = Math.Floor(financed * 100 / count) / 100;
        return no < count ? part : financed - part * (count - 1);
    }

    /// <summary>modInstallments.InstallmentDueDate.</summary>
    public static DateTime DueDate(DateTime firstDue, int no, int intervalMonths) => firstDue.Date.AddMonths((no - 1) * intervalMonths);

    /// <summary>The lines of a new plan: (number, due date, amount).</summary>
    public static IReadOnlyList<(int No, DateTime Due, decimal Amount)> Lines(decimal financed, int count, DateTime firstDue,
                                                                             int intervalMonths) =>
        Enumerable.Range(1, count).Select(k => (k, DueDate(firstDue, k, intervalMonths), Amount(financed, count, k))).ToList();

    /// <summary>qryInstallmentPlanPaid: what was linked to the invoice and its returns, never above the plan.</summary>
    public static decimal PlanPaid(decimal financed, decimal allocated, decimal returned) => Math.Min(financed, allocated + returned);

    /// <summary>qryInstallmentStatus: the paid part pays the instalments in their order.</summary>
    public static List<InstallmentPart> Parts(IEnumerable<(int No, DateTime Due, decimal Amount)> lines, decimal paid)
    {
        var parts = new List<InstallmentPart>();
        decimal upTo = 0;
        foreach (var (no, due, amount) in lines.OrderBy(l => l.No))
        {
            upTo += amount;
            if (paid >= upTo)
            {
                parts.Add(new InstallmentPart(no, due, amount, amount, 0));
            }
            else if (paid <= upTo - amount)
            {
                parts.Add(new InstallmentPart(no, due, amount, 0, amount));
            }
            else
            {
                parts.Add(new InstallmentPart(no, due, amount, paid - upTo + amount, upTo - paid));
            }
        }
        return parts;
    }
}
