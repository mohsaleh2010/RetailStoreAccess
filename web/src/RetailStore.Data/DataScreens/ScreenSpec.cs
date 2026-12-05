using System.Globalization;

namespace RetailStore.Data.DataScreens;

/// <summary>Where the web opens a record of a data screen: a dialog over the list, or a page of its own (a large record).</summary>
public enum FormMode { Dialog, Page }

/// <summary>How the sections of a record are shown: headed groups one under the other, or one tab per section.</summary>
public enum FormStyle { Sections, Tabs }

public enum FieldKind { Text, Memo, Money, Quantity, Rate, Integer, Bool, Date, DateTime, Choice, Lookup, Info }

/// <summary>A column of the record list: header (Arabic, through Tr), field, width in cm on the Access screen.</summary>
public sealed record ColumnSpec(string Header, string Field, decimal Width);

/// <summary>A choice of a value list: stored value and text.</summary>
public sealed record OptionItem(string Value, string Text);

/// <summary>A look-up list: the table, its key and the name shown (English name when the interface is English).</summary>
public sealed record LookupSpec(string Table, string KeyField, string NameField, string? NameEnField);

public sealed record LookupItem(object Key, string Text, bool Active);

/// <summary>An extra button of the Access screen that opens another screen (forms.DataScreen.extra_buttons): its caption
/// and the form; the web shows it as a link once that form has a page.</summary>
public sealed record ScreenLink(string Caption, string FormName);

/// <summary>A field of a data screen (forms.Fld + its schema field).</summary>
public sealed class FieldSpec<T> where T : class
{
    public required string Name { get; init; }
    public required FieldKind Kind { get; init; }
    /// <summary>The label on the screen (Arabic; the screen shows it through Tr).</summary>
    public required string Label { get; init; }
    /// <summary>The caption of the field in the back-end.</summary>
    public string Caption { get; init; } = "";
    public string Hint { get; init; } = "";
    public int Span { get; init; } = 1;
    /// <summary>The section of the record the field is shown in (Arabic, gen_web.WEB_FORM_LAYOUT); "" = no sections.</summary>
    public string Section { get; init; } = "";
    public bool Locked { get; init; }
    public bool Required { get; init; }
    public int MaxLength { get; init; }
    public decimal? Min { get; init; }
    public bool MinExclusive { get; init; }
    public decimal? Max { get; init; }
    public bool MaxExclusive { get; init; }
    /// <summary>An exact length (Access rule Len([F])=n), refused with the rule's text RuleText.</summary>
    public int Length { get; init; }
    public string RuleText { get; init; } = "";
    public OptionItem[]? Options { get; init; }
    public LookupSpec? Lookup { get; init; }
    public Func<T, object?> Get { get; init; } = _ => null;
    public Action<T, object?> Set { get; init; } = (_, _) => { };

    public bool IsData => Kind != FieldKind.Info;
}

public interface IScreenSpec
{
    string Name { get; }
    string Table { get; }
    string Route { get; }
    string Icon { get; }
    string Caption { get; }
    string Subtitle { get; }
}

/// <summary>A data screen (forms.DataScreen): list + search + detail of one table.</summary>
public sealed class ScreenSpec<T> : IScreenSpec where T : class, new()
{
    public required string Name { get; init; }
    public required string Table { get; init; }
    public required string Key { get; init; }
    public required string Route { get; init; }
    public string Icon { get; init; } = "";
    public required string Caption { get; init; }
    public string Subtitle { get; init; } = "";
    /// <summary>The key of a record: an int (AutoNumber), or its text when TextKey (Currencies.CurrencyCode).</summary>
    public required Func<T, object> KeyOf { get; init; }
    /// <summary>The key is a text the user types (a field of the screen, locked once saved), not an AutoNumber.</summary>
    public bool TextKey { get; init; }
    public required Func<RetailDbContext, object, Task<T?>> FindAsync { get; init; }
    public required Func<RetailDbContext, IQueryable<T>> Query { get; init; }
    public required Func<IQueryable<T>, IOrderedQueryable<T>> OrderBy { get; init; }
    public string[] Search { get; init; } = [];
    public string? ActiveField { get; init; }
    /// <summary>A screen of one record (forms kind SINGLE: settings): no list, the record SingleKey, never added or deleted.</summary>
    public bool Single { get; init; }
    public int SingleKey { get; init; }
    public string? Sequence { get; init; }
    public string? SequenceField { get; init; }
    public string[] Unique { get; init; } = [];
    /// <summary>The name field of a table with English names (master_en): the English interface shows the English one.</summary>
    public string? NameField { get; init; }
    public string? NameEnField { get; init; }
    /// <summary>The record in the titles (the product: "Edit product: ..."), and the title of a new one ("New product").</summary>
    public string RecordNoun { get; init; } = "";
    public string NewTitle { get; init; } = "";
    public FormMode FormMode { get; init; } = FormMode.Dialog;
    public FormStyle FormStyle { get; init; } = FormStyle.Sections;
    /// <summary>The screens the Access screen opens from its extra buttons (shown as links on the web).</summary>
    public ScreenLink[] Links { get; init; } = [];
    public required ColumnSpec[] Columns { get; init; }
    public required FieldSpec<T>[] Fields { get; init; }

    public FieldSpec<T>? Field(string name) => Fields.FirstOrDefault(f => f.Name == name);

    /// <summary>The key of a record as text (a link, a route, the audit trail).</summary>
    public string KeyText(T e) => Convert.ToString(KeyOf(e), CultureInfo.InvariantCulture) ?? "";

    /// <summary>A key written in a route or a link -> the key of the table (int or text); null when it cannot be one.</summary>
    public object? ParseKey(string? text)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return null;
        }
        if (TextKey)
        {
            return text;
        }
        return int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) ? n : null;
    }

    /// <summary>The sections of the record in their order (Arabic); empty when the record has none.</summary>
    public IReadOnlyList<string> Sections => Fields.Select(f => f.Section).Where(s => s.Length > 0).Distinct().ToList();
}

/// <summary>The conversions of the generated setters: a value typed on a screen -> the type of the field.</summary>
public static class ValueConvert
{
    private static bool Empty(object? v) => v is null || (v is string s && s.Trim().Length == 0);

    public static string Text(object? v) => v?.ToString() ?? "";
    public static string? TextN(object? v) => Empty(v) ? null : v!.ToString();
    public static int Int(object? v) => IntN(v) ?? 0;
    public static int? IntN(object? v) => Empty(v) ? null : Convert.ToInt32(v, CultureInfo.InvariantCulture);
    public static short Short(object? v) => ShortN(v) ?? 0;
    public static short? ShortN(object? v) => Empty(v) ? null : Convert.ToInt16(v, CultureInfo.InvariantCulture);
    public static byte Byte(object? v) => ByteN(v) ?? 0;
    public static byte? ByteN(object? v) => Empty(v) ? null : Convert.ToByte(v, CultureInfo.InvariantCulture);
    public static decimal Decimal(object? v) => DecimalN(v) ?? 0m;
    public static decimal? DecimalN(object? v) => Empty(v) ? null : Convert.ToDecimal(v, CultureInfo.InvariantCulture);
    public static bool Bool(object? v) => v is not null && Convert.ToBoolean(v, CultureInfo.InvariantCulture);
    public static DateTime Date(object? v) => DateN(v) ?? DateTime.Today;
    public static DateTime? DateN(object? v) => Empty(v) ? null : Convert.ToDateTime(v, CultureInfo.InvariantCulture);
}
