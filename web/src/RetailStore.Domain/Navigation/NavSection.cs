namespace RetailStore.Domain.Navigation;

/// <summary>A link of the side menu: the route of its page (without the leading slash), the Access form whose permission
/// opens it (SCREEN_LIST), and its Arabic caption (translated where it is shown).</summary>
public sealed record NavLinkItem(string Route, string FormName, string Caption);

/// <summary>A section of the side menu (SCREEN_LIST ModuleName): its key, Arabic caption, Material icon name and links.</summary>
public sealed record NavSection(string Key, string Caption, string Icon, IReadOnlyList<NavLinkItem> Links);

public static partial class NavTree
{
    /// <summary>Every link of the menu, sections in order.</summary>
    public static IEnumerable<NavLinkItem> AllLinks => Sections.SelectMany(s => s.Links);

    /// <summary>The section and link of a route (the page shown), for the breadcrumbs and the open section; null outside
    /// the menu (the home page, the account pages, a page reached from another one such as /sales/12).</summary>
    public static (NavSection Section, NavLinkItem Link)? Find(string? route)
    {
        string r = (route ?? "").Trim('/');
        int cut = r.IndexOfAny(['?', '#']);
        if (cut >= 0)
        {
            r = r[..cut];
        }
        (NavSection, NavLinkItem)? prefix = null;
        foreach (var s in Sections)
        {
            foreach (var l in s.Links)
            {
                if (string.Equals(l.Route, r, StringComparison.OrdinalIgnoreCase))
                {
                    return (s, l);
                }
                if (prefix is null && r.StartsWith(l.Route + "/", StringComparison.OrdinalIgnoreCase))
                {
                    prefix = (s, l);
                }
            }
        }
        return prefix;
    }

    /// <summary>The menu of one user: the links whose form he may open, the sections with at least one of them.</summary>
    public static async Task<IReadOnlyList<NavSection>> FilterAsync(Func<string, Task<bool>> canOpen)
    {
        var result = new List<NavSection>();
        foreach (var s in Sections)
        {
            var shown = new List<NavLinkItem>();
            foreach (var l in s.Links)
            {
                if (await canOpen(l.FormName))
                {
                    shown.Add(l);
                }
            }
            if (shown.Count > 0)
            {
                result.Add(s with { Links = shown });
            }
        }
        return result;
    }
}
