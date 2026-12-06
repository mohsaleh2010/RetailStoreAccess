using RetailStore.Data.Services;

namespace RetailStore.UI.Services;

/// <summary>The rep day the office works for in this browser session (modVanSales.StartActingAsRep / StopActingAsRep,
/// docs/96): while it is set, the POS, the sales returns, the receipts and the cash closing run as the rep of the day (the van
/// is the warehouse, the custody box takes the cash, the rep of the day sells). Set from /rep-day, ended there, when the day
/// is settled or deleted, or by the bar of the layout.</summary>
public sealed class RepDaySession
{
    public RepDayContext? Day { get; private set; }
    public string DayNumber { get; private set; } = "";
    public string RepName { get; private set; } = "";

    public event Action? Changed;

    public void Start(RepDayContext day, string dayNumber, string repName)
    {
        Day = day;
        DayNumber = dayNumber;
        RepName = repName;
        Changed?.Invoke();
    }

    public void Stop()
    {
        if (Day is null)
        {
            return;
        }
        Day = null;
        DayNumber = RepName = "";
        Changed?.Invoke();
    }

    /// <summary>The user of an operation, acting as the rep of the day when one is set.</summary>
    public ActingUser Apply(ActingUser user) => Day is null ? user : user with { RepDay = Day };
}
