using System.Globalization;
using System.Linq.Expressions;
using Microsoft.EntityFrameworkCore;
using RetailStore.Domain.Lists;

namespace RetailStore.Data.DataScreens;

public enum FieldKind { Text, Memo, Money, Quantity, Rate, Integer, Bool, Date, DateTime, Choice, Lookup, Info }

/// <summary>A column of the record list: header (Arabic, through Tr), field, width in cm on the Access screen.</summary>
public sealed record ColumnSpec(string Header, string Field, decimal Width);

/// <summary>A choice of a value list: stored value and text.</summary>
public sealed record OptionItem(string Value, string Text);

/// <summary>A look-up list: the table, its key and the name shown (English name when the interface is English).</summary>
public sealed record LookupSpec(string Table, string KeyField, string NameField, string? NameEnField);

public sealed record LookupItem(object Key, string Text, bool Active);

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
    public bool Locked { get; init; }
    public bool Required { get; init; }
    public int MaxLength { get; init; }
    public decimal? Min { get; init; }
    public bool MinExclusive { get; init; }
    public decimal? Max { get; init; }
    public bool MaxExclusive { get; init; }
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
    public required Func<T, int> KeyOf { get; init; }
    /// <summary>A text key (Currencies.CurrencyCode): the text itself, kept by the audit trail as Access keeps it; KeyOf is then
    /// TextKeys.Of of it. Null for a number key.</summary>
    public Func<T, string>? KeyTextOf { get; init; }
    public required Func<RetailDbContext, object, Task<T?>> FindAsync { get; init; }
    public required Func<RetailDbContext, IQueryable<T>> Query { get; init; }
    public required Func<IQueryable<T>, IOrderedQueryable<T>> OrderBy { get; init; }
    public string[] Search { get; init; } = [];
    public string? ActiveField { get; init; }
    public string? Sequence { get; init; }
    public string? SequenceField { get; init; }
    public string[] Unique { get; init; } = [];
    /// <summary>The name field of a table with English names (master_en): the English interface shows the English one.</summary>
    public string? NameField { get; init; }
    public string? NameEnField { get; init; }
    public required ColumnSpec[] Columns { get; init; }
    /// <summary>The columns of the list page (docs/93): every simple field with its kind, total and cell edit.</summary>
    public ListColumn[] ListColumns { get; init; } = [];
    /// <summary>The columns shown before the user chooses (the Access list).</summary>
    public string[] DefaultColumns { get; init; } = [];
    /// <summary>The fields offered as advanced filters (a look-up, a value list, a yes/no).</summary>
    public string[] FilterFields { get; init; } = [];
    public required FieldSpec<T>[] Fields { get; init; }

    public FieldSpec<T>? Field(string name) => Fields.FirstOrDefault(f => f.Name == name);

    /// <summary>The key of a record as the audit trail writes it (AuditLog.RecordKey): the text of a text key, else the number.</summary>
    public string AuditKey(T e) => KeyTextOf?.Invoke(e) ?? KeyOf(e).ToString(CultureInfo.InvariantCulture);
}

/// <summary>The int that stands on the web for a text key (the lists, the pages and the side panel carry an int): a text of up to
/// four printable ASCII characters is written in base 95 (one int per text, never the same for two); another text gets a stable
/// hash above them. The record is found again by comparing the int of each key, so a table with a text key is a small one
/// (Currencies).</summary>
public static class TextKeys
{
    private const int Base = 95, AsciiLimit = 95 * 95 * 95 * 95 + 95 * 95 * 95 + 95 * 95 + 95 + 1;

    public static int Of(string? key)
    {
        string k = key ?? "";
        if (k.Length <= 4 && k.All(c => c >= ' ' && c <= '~'))
        {
            int n = 0;
            foreach (char c in k)
            {
                n = n * Base + (c - ' ' + 1);       // 1..95: "A" and " A" stay apart
            }
            return n;
        }
        uint h = 2166136261;                           // FNV-1a over the UTF-16 units
        foreach (char c in k)
        {
            h = (h ^ c) * 16777619;
        }
        return AsciiLimit + (int)(h % (uint)(int.MaxValue - AsciiLimit));
    }

    public static async Task<T?> FindAsync<T>(IQueryable<T> rows, Expression<Func<T, string>> key, int id) where T : class
    {
        var keyOf = key.Compile();
        foreach (var e in await rows.ToListAsync())
        {
            if (Of(keyOf(e)) == id)
            {
                return e;
            }
        }
        return null;
    }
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
