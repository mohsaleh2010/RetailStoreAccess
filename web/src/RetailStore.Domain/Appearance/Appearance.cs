using System.Globalization;

namespace RetailStore.Domain.Appearance;

/// <summary>One of the six ready colours of docs/90 3.2: its key, Arabic name, shade for the light mode (white text on it)
/// and shade for the dark mode (on the dark surface).</summary>
public sealed record BrandColor(string Key, string Name, string Light, string Dark);

/// <summary>The look of the interface for one user (docs/90, docs/91): mode, colour, font, density and the side menu.</summary>
public sealed record UserAppearance(string Mode, string Color, string Font, string Density, bool DrawerMini)
{
    public static readonly UserAppearance Default = new(AppearanceRules.ModeSystem, "", AppearanceRules.FontPlex,
        AppearanceRules.DensityComfortable, false);
    public bool Compact => Density == AppearanceRules.DensityCompact;
}

/// <summary>The values of the design system (docs/90) that code needs, and the rules of the colours: the six ready
/// colours, the free colour made readable (docs/90 3.2), the user's choices read from UserPreferences.</summary>
public static class AppearanceRules
{
    // UserPreferences.PrefKey of the look and of the menu
    public const string KeyMode = "theme.mode";
    public const string KeyColor = "theme.color";
    public const string KeyFont = "theme.font";
    public const string KeyDensity = "theme.density";
    public const string KeyDrawer = "nav.drawer";
    public const string KeyFavorites = "nav.favorites";
    public const string KeyRecent = "nav.recent";
    public static readonly string[] Keys = [KeyMode, KeyColor, KeyFont, KeyDensity, KeyDrawer, KeyFavorites, KeyRecent];

    public const string ModeLight = "light", ModeDark = "dark", ModeSystem = "system";
    public const string FontPlex = "plex", FontCairo = "cairo";
    public const string DensityComfortable = "comfortable", DensityCompact = "compact";
    public const string DrawerOpen = "open", DrawerMini = "mini";
    public const string DefaultColor = "blue";
    public const int MaxFavorites = 12;
    public const int MaxRecent = 8;

    /// <summary>docs/90 3.2, in its order (blue first: the default).</summary>
    public static readonly IReadOnlyList<BrandColor> Colors =
    [
        new("blue", "أزرق", "#1D4ED8", "#7AA7FF"),
        new("teal", "أخضر مزرق", "#0F766E", "#3CCFC0"),
        new("violet", "بنفسجي", "#6D28D9", "#B49BFF"),
        new("graphite", "رمادي داكن", "#334155", "#A9B6C8"),
        new("burgundy", "عنابي", "#9F1239", "#FF8FAB"),
        new("copper", "نحاسي", "#B4410F", "#FFA371"),
    ];

    /// <summary>docs/90 3.1: the surfaces and texts (light, dark).</summary>
    public static class Surfaces
    {
        public const string BgLight = "#F5F7FA", BgDark = "#0F141B";
        public const string SurfaceLight = "#FFFFFF", SurfaceDark = "#171D26";
        public const string Surface2Light = "#F0F3F7", Surface2Dark = "#1E2530";
        public const string BorderLight = "#E1E6ED", BorderDark = "#2A3340";
        public const string BorderStrongLight = "#C9D1DC", BorderStrongDark = "#3A4554";
        public const string TextLight = "#111827", TextDark = "#E5E9F0";
        public const string Text2Light = "#4B5563", Text2Dark = "#9AA6B8";
        public const string Text3Light = "#8A94A3", Text3Dark = "#6B7686";
        public const string OnPrimaryDark = "#0B1220";
    }

    /// <summary>docs/90 3.3: success, warning, error, info (light, dark).</summary>
    public static class States
    {
        public const string SuccessLight = "#15803D", SuccessDark = "#4ADE80";
        public const string WarningLight = "#B45309", WarningDark = "#FBBF24";
        public const string ErrorLight = "#B42318", ErrorDark = "#F97066";
        public const string InfoLight = "#0369A1", InfoDark = "#38BDF8";
    }

    public const double MinContrast = 4.5;

    /// <summary>A colour as #RRGGBB (upper case), or null when it is not one.</summary>
    public static string? NormalizeHex(string? value)
    {
        string v = (value ?? "").Trim();
        if (v.Length == 7 && v[0] == '#' && v.Skip(1).All(Uri.IsHexDigit))
        {
            return v.ToUpperInvariant();
        }
        return null;
    }

    /// <summary>A colour choice as stored: a ready colour's key, a free #RRGGBB, or "" (none).</summary>
    public static string NormalizeColor(string? value)
    {
        string v = (value ?? "").Trim().ToLowerInvariant();
        if (Colors.Any(c => c.Key == v))
        {
            return v;
        }
        return NormalizeHex(value) ?? "";
    }

    /// <summary>The colour of a user: his own choice, else the colour the administrator set for everyone, else blue.</summary>
    public static string Effective(string? userColor, string? appColor)
    {
        string u = NormalizeColor(userColor);
        if (u.Length > 0)
        {
            return u;
        }
        string a = NormalizeColor(appColor);
        return a.Length > 0 ? a : DefaultColor;
    }

    /// <summary>The primary colour shown for a choice in a mode: a ready colour's shade, or the free colour made readable
    /// (docs/90 3.2): in the light mode darkened until white on it reaches 4.5:1, in the dark mode lightened until it
    /// reaches 4.5:1 on the dark surface.</summary>
    public static string PrimaryFor(string? choice, bool dark)
    {
        string c = NormalizeColor(choice);
        var ready = Colors.FirstOrDefault(x => x.Key == c) ?? (c.Length == 0 ? Colors[0] : null);
        if (ready is not null)
        {
            return dark ? ready.Dark : ready.Light;
        }
        return dark ? Lighten(c, Surfaces.SurfaceDark) : Darken(c, "#FFFFFF");
    }

    /// <summary>The text on the primary colour: white in the light mode, #0B1220 in the dark mode.</summary>
    public static string OnPrimary(bool dark) => dark ? Surfaces.OnPrimaryDark : "#FFFFFF";

    private static string Darken(string hex, string against)
    {
        var (r, g, b) = Rgb(hex);
        for (int i = 0; i <= 100 && Contrast(Hex(r, g, b), against) < MinContrast; i++)
        {
            r *= 0.95; g *= 0.95; b *= 0.95;
        }
        return Hex(r, g, b);
    }

    private static string Lighten(string hex, string against)
    {
        var (r, g, b) = Rgb(hex);
        for (int i = 0; i <= 100 && Contrast(Hex(r, g, b), against) < MinContrast; i++)
        {
            r += (255 - r) * 0.08; g += (255 - g) * 0.08; b += (255 - b) * 0.08;
        }
        return Hex(r, g, b);
    }

    private static (double R, double G, double B) Rgb(string hex) =>
        (int.Parse(hex.AsSpan(1, 2), NumberStyles.HexNumber), int.Parse(hex.AsSpan(3, 2), NumberStyles.HexNumber),
         int.Parse(hex.AsSpan(5, 2), NumberStyles.HexNumber));

    private static string Hex(double r, double g, double b) =>
        "#" + Byte(r) + Byte(g) + Byte(b);

    private static string Byte(double v) => ((int)Math.Round(Math.Clamp(v, 0, 255))).ToString("X2", CultureInfo.InvariantCulture);

    /// <summary>WCAG 2 relative luminance of #RRGGBB.</summary>
    public static double Luminance(string hex)
    {
        var (r, g, b) = Rgb(hex);
        static double Lin(double c)
        {
            c /= 255.0;
            return c <= 0.03928 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4);
        }
        return 0.2126 * Lin(r) + 0.7152 * Lin(g) + 0.0722 * Lin(b);
    }

    /// <summary>WCAG 2 contrast ratio of two colours.</summary>
    public static double Contrast(string a, string b)
    {
        double la = Luminance(a), lb = Luminance(b);
        return (Math.Max(la, lb) + 0.05) / (Math.Min(la, lb) + 0.05);
    }

    /// <summary>The look of a user from his UserPreferences rows; an unknown value falls back to the default.</summary>
    public static UserAppearance Read(IReadOnlyDictionary<string, string> prefs)
    {
        string Get(string key) => prefs.TryGetValue(key, out var v) ? v : "";
        string mode = Get(KeyMode) is ModeLight or ModeDark or ModeSystem ? Get(KeyMode) : ModeSystem;
        string font = Get(KeyFont) is FontCairo ? FontCairo : FontPlex;
        string density = Get(KeyDensity) is DensityCompact ? DensityCompact : DensityComfortable;
        return new UserAppearance(mode, NormalizeColor(Get(KeyColor)), font, density, Get(KeyDrawer) == DrawerMini);
    }

    /// <summary>The value to store for a preference, or null when the value is not one the key takes ("" = remove).</summary>
    public static string? Validate(string key, string? value)
    {
        string v = (value ?? "").Trim();
        if (v.Length == 0)
        {
            return "";
        }
        return key switch
        {
            KeyMode => v is ModeLight or ModeDark or ModeSystem ? v : null,
            KeyColor => NormalizeColor(v) is { Length: > 0 } c ? c : null,
            KeyFont => v is FontPlex or FontCairo ? v : null,
            KeyDensity => v is DensityComfortable or DensityCompact ? v : null,
            KeyDrawer => v is DrawerOpen or DrawerMini ? v : null,
            KeyFavorites => JoinRoutes(SplitRoutes(v)) is var f && f.Length <= 255 ? f : null,
            KeyRecent => JoinRoutes(SplitRoutes(v, MaxRecent)) is var r && r.Length <= 255 ? r : null,
            Dashboard.DashboardWidgets.PrefKey => Dashboard.DashboardWidgets.Validate(v),
            _ => Notifications.NotificationRules.Validate(key, v),
        };
    }

    /// <summary>The favourite routes stored as "a|b|c" (no duplicates, at most MaxFavorites).</summary>
    public static List<string> SplitRoutes(string? value, int max = MaxFavorites) =>
        (value ?? "").Split('|', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .Select(r => r.Trim('/')).Where(r => r.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).Take(max).ToList();

    /// <summary>The pages opened last (docs/94): the path opened first, without its query, the same path once, at most
    /// MaxRecent, and short enough for the 255 characters of PrefValue.</summary>
    public static List<string> AddRecent(IEnumerable<string> recent, string path)
    {
        string p = path.Split('?', '#')[0].Trim('/');
        var list = recent.Where(r => !string.Equals(r, p, StringComparison.OrdinalIgnoreCase)).ToList();
        if (p.Length > 0 && p.Length <= 80 && !p.Contains('|'))
        {
            list.Insert(0, p);
        }
        list = list.Take(MaxRecent).ToList();
        while (JoinRoutes(list).Length > 255)
        {
            list.RemoveAt(list.Count - 1);
        }
        return list;
    }

    public static string JoinRoutes(IEnumerable<string> routes) => string.Join('|', routes);
}
