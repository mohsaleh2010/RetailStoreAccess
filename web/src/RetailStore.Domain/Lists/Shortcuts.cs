namespace RetailStore.Domain.Lists;

/// <summary>A keyboard shortcut of the web (docs/89 4.7 item 5): the keys as the browser names them (KeyboardEvent.key, with
/// alt / ctrl / shift), the command it runs and its Arabic description shown by the help (the "?" key).</summary>
public sealed record Shortcut(string Keys, string Command, string Caption, string Scope);

public static class Shortcuts
{
    public const string New = "new", Save = "save", SaveNew = "save-new", Search = "search", Filters = "filters",
        Previous = "previous", Next = "next", Close = "close", Help = "help", Print = "print", Export = "export",
        Palette = "palette";

    public static readonly IReadOnlyList<Shortcut> All =
    [
        new("ctrl+k", Palette, "البحث العام والأوامر", "الكل"),
        new("alt+n", New, "جديد", "القوائم والسجلات"),
        new("ctrl+s", Save, "حفظ", "النماذج"),
        new("ctrl+enter", SaveNew, "حفظ وجديد", "النماذج"),
        new("/", Search, "الانتقال إلى البحث", "القوائم"),
        new("alt+f", Filters, "الفلاتر المتقدمة", "القوائم"),
        new("alt+e", Export, "تصدير", "القوائم"),
        new("alt+p", Print, "طباعة", "السجلات"),
        new("alt+arrowright", Previous, "السجل السابق", "السجلات"),
        new("alt+arrowleft", Next, "السجل التالي", "السجلات"),
        new("escape", Close, "إغلاق اللوحة أو النافذة", "الكل"),
        new("?", Help, "عرض الاختصارات", "الكل"),
    ];

    /// <summary>The command of a key press (null = none). A key typed in a field runs only shortcuts with ctrl / alt or Escape:
    /// "/" and "?" are letters there.</summary>
    public static string? CommandOf(string key, bool ctrl, bool alt, bool shift, bool inField)
    {
        string k = (key ?? "").ToLowerInvariant();
        string name = (ctrl ? "ctrl+" : "") + (alt ? "alt+" : "") + k;
        if (inField && !ctrl && !alt && k != "escape")
        {
            return null;
        }
        return All.FirstOrDefault(s => s.Keys == name)?.Command;
    }

    /// <summary>The keys as shown to the user (Alt+N, Ctrl+S, Alt+→ ...).</summary>
    public static string Display(string keys) => string.Join("+", keys.Split('+').Select(p => p switch
    {
        "alt" => "Alt",
        "ctrl" => "Ctrl",
        "shift" => "Shift",
        "enter" => "Enter",
        "escape" => "Esc",
        "arrowright" => "→",
        "arrowleft" => "←",
        _ => p.ToUpperInvariant(),
    }));
}
