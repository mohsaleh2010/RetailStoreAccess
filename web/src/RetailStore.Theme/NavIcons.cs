using MudBlazor;

namespace RetailStore.Theme;

/// <summary>The icons of the menu sections (docs/90 7, Material Outlined, NavTree.Icon).</summary>
public static class NavIcons
{
    public static readonly IReadOnlyDictionary<string, string> ByName = new Dictionary<string, string>
    {
        ["Home"] = Icons.Material.Outlined.Home,
        ["ShoppingCart"] = Icons.Material.Outlined.ShoppingCart,
        ["People"] = Icons.Material.Outlined.People,
        ["LocalShipping"] = Icons.Material.Outlined.LocalShipping,
        ["Person"] = Icons.Material.Outlined.Person,
        ["Inventory2"] = Icons.Material.Outlined.Inventory2,
        ["AccountBalance"] = Icons.Material.Outlined.AccountBalance,
        ["Receipt"] = Icons.Material.Outlined.Receipt,
        ["Calculate"] = Icons.Material.Outlined.Calculate,
        ["BarChart"] = Icons.Material.Outlined.BarChart,
        ["Settings"] = Icons.Material.Outlined.Settings,
    };

    public static string For(string name) => ByName.TryGetValue(name, out var icon) ? icon : Icons.Material.Outlined.Circle;
}
