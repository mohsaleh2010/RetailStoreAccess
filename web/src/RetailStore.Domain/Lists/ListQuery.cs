using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace RetailStore.Domain.Lists;

/// <summary>The ready periods of a list page (docs/89 4.2, docs/93): their key and Arabic caption, in the order shown.</summary>
public static class Periods
{
    public const string Today = "today", Yesterday = "yesterday", Week = "week", Month = "month", Quarter = "quarter",
        Year = "year", Custom = "custom", All = "all";

    public static readonly IReadOnlyList<(string Key, string Caption)> Items =
    [
        (Today, "اليوم"), (Yesterday, "أمس"), (Week, "الأسبوع"), (Month, "الشهر"), (Quarter, "الربع"),
        (Year, "السنة المالية"), (All, "كل الفترات"), (Custom, "فترة محددة"),
    ];

    public static bool IsKnown(string? key) => Items.Any(i => i.Key == key);

    public static string Caption(string key) => Items.FirstOrDefault(i => i.Key == key).Caption ?? "";

    /// <summary>The days of a ready period on a day: the week starts on Saturday (Saudi Arabia and Egypt), the month and the
    /// quarter on their first day, the year on the first day of the fiscal period of the day (modScreens.SetQuickPeriod
    /// "YEAR": FiscalPeriodOf, else 1 January); each ends today. Custom keeps the days given; All has none (null).</summary>
    public static (DateTime From, DateTime To)? Range(string key, DateTime today, DateTime fiscalStart,
                                                      DateTime? from = null, DateTime? to = null)
    {
        var d = today.Date;
        switch (key)
        {
            case Today:
                return (d, d);
            case Yesterday:
                return (d.AddDays(-1), d.AddDays(-1));
            case Week:
                int back = ((int)d.DayOfWeek - (int)DayOfWeek.Saturday + 7) % 7;
                return (d.AddDays(-back), d);
            case Month:
                return (new DateTime(d.Year, d.Month, 1), d);
            case Quarter:
                return (new DateTime(d.Year, (d.Month - 1) / 3 * 3 + 1, 1), d);
            case Year:
                return (fiscalStart.Date, d);
            case Custom:
                var f = (from ?? d).Date;
                var t = (to ?? d).Date;
                return t < f ? (t, f) : (f, t);
            default:
                return null;
        }
    }
}

/// <summary>A column of a list page: its key (the field the server sorts by), Arabic header, kind (how it is shown, aligned and
/// totalled), whether the total row adds it, whether the user may hide it and whether it may be edited in its cell.</summary>
public sealed record ListColumn(string Key, string Header, ColumnKind Kind = ColumnKind.Text, bool Total = false,
                                bool Hideable = true, bool Sortable = true, bool Editable = false, bool Sensitive = false);

public enum ColumnKind { Text, Number, Money, Quantity, Date, DateTime, Bool, Status }

/// <summary>A status tab of a list page with how many rows it holds in the period and filters.</summary>
public sealed record ListTab(string Key, string Caption, int Count);

/// <summary>A card of the indicator bar: caption, value (null = hidden: a cost without VIEW_COST), kind, the tab or filter a
/// click applies.</summary>
public sealed record ListKpi(string Key, string Caption, decimal? Value, ColumnKind Kind = ColumnKind.Money, string? Tab = null);

/// <summary>An advanced filter of a list page: key, Arabic caption, kind and its choices (key, text) for a choice.</summary>
public sealed record ListFilter(string Key, string Caption, FilterKind Kind, IReadOnlyList<(string Value, string Text)>? Choices = null);

public enum FilterKind { Choice, AmountFrom, AmountTo, Text }

/// <summary>A filter applied, shown as a chip that can be removed.</summary>
public sealed record FilterChip(string Key, string Caption, string Value);

/// <summary>What a list page asks the server for: search, period, tab, filters, sort and page (docs/93).</summary>
public sealed class ListQuery
{
    public string Search { get; set; } = "";
    public string Period { get; set; } = Periods.Month;
    public DateTime? From { get; set; }
    public DateTime? To { get; set; }
    public string Tab { get; set; } = "";
    public Dictionary<string, string> Filters { get; set; } = [];
    public string SortBy { get; set; } = "";
    public bool Descending { get; set; }
    [JsonIgnore] public int Page { get; set; }
    [JsonIgnore] public int PageSize { get; set; } = 25;

    public const int MaxPageSize = 200;
    public static readonly int[] PageSizes = [10, 25, 50, 100];

    public int Skip => Math.Max(Page, 0) * Math.Clamp(PageSize, 1, MaxPageSize);
    public int Take => Math.Clamp(PageSize, 1, MaxPageSize);

    public string? Filter(string key) => Filters.TryGetValue(key, out var v) && v.Trim().Length > 0 ? v.Trim() : null;

    public int? FilterInt(string key) => int.TryParse(Filter(key), NumberStyles.Integer, CultureInfo.InvariantCulture, out int v) ? v : null;

    public decimal? FilterAmount(string key) =>
        decimal.TryParse(Filter(key), NumberStyles.Number, CultureInfo.InvariantCulture, out decimal v) ? v : null;

    /// <summary>The chips of the filters applied (search, then each filter in the order of the page), each with the text of its
    /// choice; an empty or unknown value makes no chip.</summary>
    public List<FilterChip> Chips(IEnumerable<ListFilter> filters)
    {
        var chips = new List<FilterChip>();
        if (Search.Trim().Length > 0)
        {
            chips.Add(new FilterChip("search", "بحث", Search.Trim()));
        }
        foreach (var f in filters)
        {
            string? v = Filter(f.Key);
            if (v is null)
            {
                continue;
            }
            if (f.Kind == FilterKind.Choice)
            {
                var c = f.Choices?.FirstOrDefault(x => x.Value == v);
                if (c is null || c.Value.Value is null)
                {
                    continue;
                }
                chips.Add(new FilterChip(f.Key, f.Caption, c.Value.Text));
            }
            else
            {
                chips.Add(new FilterChip(f.Key, f.Caption, v));
            }
        }
        return chips;
    }

    /// <summary>Takes a chip away (the search or one filter).</summary>
    public void Remove(string key)
    {
        if (key == "search")
        {
            Search = "";
        }
        else
        {
            Filters.Remove(key);
        }
    }

    public ListQuery Copy() => new()
    {
        Search = Search, Period = Period, From = From, To = To, Tab = Tab, Filters = new(Filters), SortBy = SortBy,
        Descending = Descending, Page = Page, PageSize = PageSize,
    };
}

/// <summary>A page of a list: its rows, how many rows the query holds, the totals of the columns over all of them, the counts of
/// the tabs and the indicator cards.</summary>
public sealed record ListResult<TRow>(IReadOnlyList<TRow> Rows, int Total, IReadOnlyDictionary<string, decimal> Totals,
                                      IReadOnlyList<ListTab> Tabs, IReadOnlyList<ListKpi> Kpis);

/// <summary>A saved view (SavedViews.Content, docs/93): the period, tab, filters, sort, the columns shown in their order and the
/// page size, as JSON.</summary>
public sealed class SavedViewContent
{
    public string Period { get; set; } = Periods.Month;
    public DateTime? From { get; set; }
    public DateTime? To { get; set; }
    public string Tab { get; set; } = "";
    public Dictionary<string, string> Filters { get; set; } = [];
    public string Search { get; set; } = "";
    public string SortBy { get; set; } = "";
    public bool Descending { get; set; }
    public List<string> Columns { get; set; } = [];
    public int PageSize { get; set; } = 25;

    private static readonly JsonSerializerOptions Json = new() { DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull };

    public static SavedViewContent Of(ListQuery q, IEnumerable<string> columns) => new()
    {
        Period = q.Period, From = q.From, To = q.To, Tab = q.Tab, Filters = new(q.Filters), Search = q.Search,
        SortBy = q.SortBy, Descending = q.Descending, Columns = columns.ToList(), PageSize = q.PageSize,
    };

    public ListQuery ToQuery() => new()
    {
        Period = Periods.IsKnown(Period) ? Period : Periods.Month, From = From, To = To, Tab = Tab, Filters = new(Filters),
        Search = Search, SortBy = SortBy, Descending = Descending,
        PageSize = ListQuery.PageSizes.Contains(PageSize) ? PageSize : 25,
    };

    public string ToJson() => JsonSerializer.Serialize(this, Json);

    /// <summary>The view read back; a broken text gives null (the page then keeps its own defaults).</summary>
    public static SavedViewContent? Parse(string? json)
    {
        if (string.IsNullOrWhiteSpace(json))
        {
            return null;
        }
        try
        {
            return JsonSerializer.Deserialize<SavedViewContent>(json, Json);
        }
        catch (JsonException)
        {
            return null;
        }
    }
}
