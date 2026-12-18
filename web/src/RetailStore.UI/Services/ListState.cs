using RetailStore.Domain.Lists;

namespace RetailStore.UI.Services;

/// <summary>The list as the user left it, per screen, for the time the page is open in the browser (docs/93): the record page
/// moves to the previous and next record of the same list, and "back to the list" opens it as it was.</summary>
public sealed class ListState
{
    private readonly Dictionary<string, ListQuery> queries = [];

    public void Keep(string screen, ListQuery q) => queries[screen] = q.Copy();

    public ListQuery? Get(string screen) => queries.TryGetValue(screen, out var q) ? q.Copy() : null;
}
