namespace RetailStore.UI.Services;

/// <summary>A customer, supplier, box or bank chosen in a form page (docs/95): its key, name and balance (null = not shown).</summary>
public sealed record PartyOption(int Id, string Name, decimal? Balance = null)
{
    public override string ToString() => Name;

    /// <summary>The options whose name holds the text (any case), at most 50.</summary>
    public static IEnumerable<PartyOption> Find(IEnumerable<PartyOption> all, string? text) =>
        string.IsNullOrWhiteSpace(text) ? all.Take(50) : all.Where(o => o.Name.Contains(text.Trim(), StringComparison.OrdinalIgnoreCase)).Take(50);
}
