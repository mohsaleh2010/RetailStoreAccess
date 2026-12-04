using Microsoft.JSInterop;

namespace RetailStore.UI.Layout;

/// <summary>What the side menu remembers for the user in this browser (localStorage through erp.store, never the
/// database): the favourite screens, the screens opened last (most recent first, at most MaxRecent) and whether the
/// menu is folded to its icons. Scoped: one per circuit; loaded by MainLayout after its first render.</summary>
public sealed class NavState
{
    public const int MaxRecent = 6;
    public const int MaxFavorites = 12;

    private readonly IJSRuntime js;
    private string user = "";

    public NavState(IJSRuntime js) => this.js = js;

    public List<string> Favorites { get; private set; } = [];
    public List<string> Recent { get; private set; } = [];
    public bool Folded { get; private set; }
    public bool Loaded { get; private set; }

    /// <summary>Raised when a list or the folding changes (the menu and the star of the app bar repaint).</summary>
    public event Action? Changed;

    public async Task LoadAsync(string userName)
    {
        user = userName;
        Favorites = Split(await js.InvokeAsync<string>("erp.store.get", Key("fav")));
        Recent = Split(await js.InvokeAsync<string>("erp.store.get", Key("recent")));
        Folded = await js.InvokeAsync<string>("erp.store.get", Key("folded")) == "1";
        Loaded = true;
        Changed?.Invoke();
    }

    public bool IsFavorite(string route) => Favorites.Contains(route);

    public async Task ToggleFavoriteAsync(string route)
    {
        Favorites = ToggleFavorite(Favorites, route);
        await js.InvokeVoidAsync("erp.store.set", Key("fav"), string.Join("|", Favorites));
        Changed?.Invoke();
    }

    public async Task OpenedAsync(string route)
    {
        var next = AddRecent(Recent, route);
        if (next.SequenceEqual(Recent))
        {
            return;
        }
        Recent = next;
        if (Loaded)
        {
            await js.InvokeVoidAsync("erp.store.set", Key("recent"), string.Join("|", Recent));
        }
        Changed?.Invoke();
    }

    public async Task SetFoldedAsync(bool folded)
    {
        Folded = folded;
        await js.InvokeVoidAsync("erp.store.set", Key("folded"), folded ? "1" : "0");
        Changed?.Invoke();
    }

    /// <summary>The list after a screen was opened: first, without a second copy, at most MaxRecent.</summary>
    public static List<string> AddRecent(IReadOnlyList<string> recent, string route) =>
        new[] { route }.Concat(recent.Where(r => r != route)).Take(MaxRecent).ToList();

    /// <summary>The favourites after the star of a screen was pressed: removed if there, else added at the end
    /// (a full list keeps its MaxFavorites first ones).</summary>
    public static List<string> ToggleFavorite(IReadOnlyList<string> favorites, string route) =>
        favorites.Contains(route) ? favorites.Where(f => f != route).ToList() : favorites.Append(route).Take(MaxFavorites).ToList();

    /// <summary>The menu route of an address: its first segment ("products/12" -> "products", "" = home).</summary>
    public static string RouteOf(string relativeUri)
    {
        string path = relativeUri.Split('?', '#')[0].Trim('/');
        int slash = path.IndexOf('/');
        return slash < 0 ? path : path[..slash];
    }

    private string Key(string what) => what + "." + user;

    private static List<string> Split(string? value) =>
        string.IsNullOrEmpty(value) ? [] : value.Split('|', StringSplitOptions.RemoveEmptyEntries).Distinct().ToList();
}
