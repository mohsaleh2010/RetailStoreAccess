using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Appearance;
using RetailStore.Domain.Navigation;

namespace RetailStore.Data.Services;

/// <summary>The preferences of each user (UserPreferences, docs/91): the look (mode, colour, font, density), the side menu
/// (open or small, favourites), and the colour the administrator sets for everyone (Settings.UiColor). A preference
/// follows the user on every computer.</summary>
public sealed class PreferenceService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string BadValue = "قيمة غير صحيحة لهذا التفضيل.";
    public const string AppColorDenied = "لا تملك صلاحية «إعدادات المحل». راجع مدير النظام.";

    /// <summary>The preferences of a user: key -> value.</summary>
    public async Task<IReadOnlyDictionary<string, string>> LoadAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.UserPreferences.AsNoTracking().Where(p => p.EmployeeID == employeeId && p.PrefValue != null)
            .ToDictionaryAsync(p => p.PrefKey, p => p.PrefValue!);
    }

    /// <summary>Saves one preference of the user ("" or null removes it); "" when saved, else the message.</summary>
    public async Task<string> SetAsync(int employeeId, string key, string? value)
    {
        string? v = AppearanceRules.Validate(key, value);
        if (v is null || employeeId <= 0)
        {
            return BadValue;
        }
        await using var db = await factory.CreateDbContextAsync();
        var row = await db.UserPreferences.FirstOrDefaultAsync(p => p.EmployeeID == employeeId && p.PrefKey == key);
        if (v.Length == 0)
        {
            if (row is not null)
            {
                db.UserPreferences.Remove(row);
            }
        }
        else if (row is null)
        {
            db.UserPreferences.Add(new UserPreferences { EmployeeID = employeeId, PrefKey = key, PrefValue = v, UpdatedAt = DateTime.Now });
        }
        else
        {
            row.PrefValue = v;
            row.UpdatedAt = DateTime.Now;
        }
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>The look of a user, with the colour he sees (his own, else the program's).</summary>
    public async Task<(UserAppearance Look, string Color, IReadOnlyList<string> Favorites)> AppearanceAsync(int employeeId)
    {
        var prefs = await LoadAsync(employeeId);
        var look = AppearanceRules.Read(prefs);
        string color = AppearanceRules.Effective(look.Color, await AppColorAsync());
        prefs.TryGetValue(AppearanceRules.KeyFavorites, out var fav);
        return (look, color, AppearanceRules.SplitRoutes(fav));
    }

    /// <summary>The colour of the program for everyone (Settings.UiColor), "" = blue.</summary>
    public async Task<string> AppColorAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return AppearanceRules.NormalizeColor(await db.Settings.AsNoTracking().Where(s => s.SettingID == 1)
            .Select(s => s.UiColor).FirstOrDefaultAsync());
    }

    /// <summary>Sets the colour of the program for everyone: who has SETTINGS (the administrator), audited as an edit of
    /// Settings like frmSettings. "" when saved, else the message.</summary>
    public async Task<string> SetAppColorAsync(ActingUser user, string? color)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "SETTINGS"))
        {
            return AppColorDenied;
        }
        string v = AppearanceRules.NormalizeColor(color);
        if (v.Length == 0 && (color ?? "").Trim().Length > 0)
        {
            return BadValue;
        }
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.Settings.FirstOrDefaultAsync(x => x.SettingID == 1);
        if (s is null)
        {
            return BadValue;
        }
        string old = s.UiColor ?? "";
        if (old == v)
        {
            return "";
        }
        s.UiColor = v.Length > 0 ? v : null;
        await db.SaveChangesAsync();
        string caption = TableFields.All["Settings"].First(f => f.Field == "UiColor").Caption;
        await Audit.WriteAsync(db, user, "EDIT", "Settings", "1", "", [new AuditChange("UiColor", caption, old, v)]);
        return "";
    }

    /// <summary>Adds the route to the favourites of the user, or takes it out; the new list.</summary>
    public async Task<IReadOnlyList<string>> ToggleFavoriteAsync(int employeeId, string route)
    {
        var prefs = await LoadAsync(employeeId);
        prefs.TryGetValue(AppearanceRules.KeyFavorites, out var fav);
        var list = AppearanceRules.SplitRoutes(fav);
        string r = route.Trim('/');
        if (list.RemoveAll(x => string.Equals(x, r, StringComparison.OrdinalIgnoreCase)) == 0 && r.Length > 0)
        {
            list.Insert(0, r);
        }
        list = AppearanceRules.SplitRoutes(AppearanceRules.JoinRoutes(list));
        await SetAsync(employeeId, AppearanceRules.KeyFavorites, AppearanceRules.JoinRoutes(list));
        return list;
    }
}

public static class MenuExtensions
{
    /// <summary>The side menu of a user (docs/91): NavTree with the links he may open (modSecurity.CanOpenScreen).</summary>
    public static Task<IReadOnlyList<NavSection>> MenuAsync(this PermissionService permissions, int employeeId) =>
        employeeId <= 0
            ? Task.FromResult<IReadOnlyList<NavSection>>([])
            : NavTree.FilterAsync(form => permissions.CanOpenScreenAsync(employeeId, form));
}
