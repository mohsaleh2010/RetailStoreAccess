using System.Globalization;
using System.Linq.Expressions;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Domain.Lists;
using RetailStore.Domain.Security;

namespace RetailStore.Data.Services;

/// <summary>A row of the list page of a data screen: its key, active or not, the value of each column and its text.</summary>
public sealed record ErpRow(int Key, bool Active, IReadOnlyDictionary<string, object?> Values, IReadOnlyDictionary<string, string> Texts);

/// <summary>The list pages of the data screens (docs/93, ErpListPage): the columns, tabs (active / inactive / all, and the products
/// under their reorder level), indicator cards, advanced filters (the look-ups, value lists and yes/no fields of the screen), the
/// sort and the pages run on the server; the cell edit goes through DataScreenService.SaveAsync (the same checks, order,
/// messages and audit as the form) and the undo of a deactivation through the save as well.</summary>
public sealed class DataScreenListService(IDbContextFactory<RetailDbContext> factory, DataScreenService screens, PermissionService permissions)
{
    public const string TabActive = "", TabInactive = "inactive", TabAll = "all", TabLow = "low";

    /// <summary>The advanced filters of a screen with their choices (the names in the language of the interface).</summary>
    public async Task<List<ListFilter>> FiltersAsync<T>(ScreenSpec<T> spec, bool english) where T : class, new()
    {
        var list = new List<ListFilter>();
        foreach (var name in spec.FilterFields)
        {
            var f = spec.Field(name);
            if (f is null)
            {
                continue;
            }
            IReadOnlyList<(string, string)> choices;
            if (f.Lookup is not null)
            {
                choices = (await screens.LookupAsync(f.Lookup, english)).Select(i => (Convert.ToString(i.Key, CultureInfo.InvariantCulture) ?? "", i.Text)).ToList();
            }
            else if (f.Options is not null)
            {
                choices = f.Options.Select(o => (o.Value, o.Text)).ToList();
            }
            else
            {
                choices = [("1", "نعم"), ("0", "لا")];
            }
            list.Add(new ListFilter(name, f.Label, FilterKind.Choice, choices));
        }
        return list;
    }

    /// <summary>The columns of the screen the user may see (the costs without VIEW_COST are taken away, docs/92).</summary>
    public async Task<List<ListColumn>> ColumnsAsync<T>(ScreenSpec<T> spec, int employeeId) where T : class, new()
    {
        var hidden = await screens.HiddenFieldsAsync(spec, employeeId);
        return spec.ListColumns.Where(c => !hidden.Contains(c.Key)).ToList();
    }

    private static IQueryable<T> Filtered<T>(RetailDbContext db, ScreenSpec<T> spec, ListQuery q) where T : class, new()
    {
        IQueryable<T> x = spec.Query(db).AsNoTracking();
        string text = q.Search.Trim();
        if (text.Length > 0 && spec.Search.Length > 0)
        {
            x = x.Where(DataScreenService.SearchPredicate<T>(spec.Search, text));
        }
        foreach (var name in spec.FilterFields)
        {
            if (q.Filter(name) is { } v && FieldEquals<T>(name, v) is { } pred)
            {
                x = x.Where(pred);
            }
        }
        return x;
    }

    /// <summary>e => e.Field == value, the value read in the type of the field (null when it is not one).</summary>
    private static Expression<Func<T, bool>>? FieldEquals<T>(string field, string value)
    {
        var prop = typeof(T).GetProperty(field);
        if (prop is null)
        {
            return null;
        }
        var type = Nullable.GetUnderlyingType(prop.PropertyType) ?? prop.PropertyType;
        object? typed;
        try
        {
            typed = type == typeof(bool) ? value is "1" or "true" or "True" : Convert.ChangeType(value, type, CultureInfo.InvariantCulture);
        }
        catch (Exception ex) when (ex is FormatException or InvalidCastException or OverflowException)
        {
            return null;
        }
        var e = Expression.Parameter(typeof(T), "e");
        var body = Expression.Equal(Expression.Property(e, prop), Expression.Constant(typed, prop.PropertyType));
        return Expression.Lambda<Func<T, bool>>(body, e);
    }

    private static IQueryable<T> Tab<T>(IQueryable<T> x, ScreenSpec<T> spec, string tab) where T : class, new()
    {
        if (tab == TabLow && x is IQueryable<Products> products)
        {
            return (IQueryable<T>)products.Where(p => p.IsActive && p.TrackStock && (double)p.CurrentQuantity <= (double)p.MinimumQuantity);
        }
        if (spec.ActiveField is null || tab == TabAll)
        {
            return x;
        }
        bool active = tab != TabInactive;
        return x.Where(e => EF.Property<bool>(e, spec.ActiveField) == active);
    }

    /// <summary>The sort by a column (a money or quantity column as a number on every database), then the key; else the order of
    /// the screen.</summary>
    private static IQueryable<T> Sort<T>(IQueryable<T> x, ScreenSpec<T> spec, string by, bool desc) where T : class, new()
    {
        var prop = spec.ListColumns.Any(c => c.Key == by && c.Sortable) ? typeof(T).GetProperty(by) : null;
        if (prop is null)
        {
            return spec.OrderBy(x);
        }
        var e = Expression.Parameter(typeof(T), "e");
        Expression body = Expression.Property(e, prop);
        if (prop.PropertyType == typeof(decimal))
        {
            body = Expression.Convert(body, typeof(double));
        }
        else if (prop.PropertyType == typeof(decimal?))
        {
            body = Expression.Convert(body, typeof(double?));
        }
        var sorted = Order(x, Expression.Lambda(body, e), desc ? "OrderByDescending" : "OrderBy");
        var key = typeof(T).GetProperty(spec.Key)!;
        return Order(sorted, Expression.Lambda(Expression.Property(e, key), e), desc ? "ThenByDescending" : "ThenBy");
    }

    private static IQueryable<T> Order<T>(IQueryable<T> x, LambdaExpression key, string method) =>
        (IQueryable<T>)typeof(Queryable).GetMethods().First(m => m.Name == method && m.GetParameters().Length == 2)
            .MakeGenericMethod(typeof(T), key.ReturnType).Invoke(null, [x, key])!;

    /// <summary>A page of the list with the count, the totals of the columns marked Total, the tab counts and the cards.</summary>
    public async Task<ListResult<ErpRow>> PageAsync<T>(ScreenSpec<T> spec, ListQuery q, int employeeId, bool english) where T : class, new()
    {
        var columns = await ColumnsAsync(spec, employeeId);
        var lookups = new Dictionary<string, Dictionary<string, string>>();
        foreach (var c in columns)
        {
            if (spec.Field(c.Key)?.Lookup is { } lk)
            {
                lookups[c.Key] = (await screens.LookupAsync(lk, english))
                    .GroupBy(i => Convert.ToString(i.Key, CultureInfo.InvariantCulture) ?? "").ToDictionary(g => g.Key, g => g.First().Text);
            }
        }
        await using var db = await factory.CreateDbContextAsync();
        var filtered = Filtered(db, spec, q);
        var tabs = new List<ListTab>();
        if (spec.ActiveField is not null)
        {
            tabs.Add(new(TabActive, "النشط", await Tab(filtered, spec, TabActive).CountAsync()));
            tabs.Add(new(TabInactive, "غير النشط", await Tab(filtered, spec, TabInactive).CountAsync()));
            tabs.Add(new(TabAll, "الكل", await filtered.CountAsync()));
        }
        if (typeof(T) == typeof(Products))
        {
            tabs.Add(new(TabLow, "تحت حد الطلب", await Tab(filtered, spec, TabLow).CountAsync()));
        }
        var inTab = Tab(filtered, spec, q.Tab);
        int total = await inTab.CountAsync();
        var totals = new Dictionary<string, decimal>();
        foreach (var c in columns.Where(c => c.Total))
        {
            totals[c.Key] = await SumAsync(inTab, c.Key);
        }
        var kpis = new List<ListKpi> { new("count", "عدد السجلات", tabs.Count > 0 ? tabs[0].Count : total, ColumnKind.Number, TabActive) };
        if (typeof(T) == typeof(Products))
        {
            kpis.Add(new("low", "تحت حد الطلب", tabs.First(t => t.Key == TabLow).Count, ColumnKind.Number, TabLow));
            bool cost = await permissions.HasPermissionAsync(employeeId, SensitiveData.ViewCost);
            decimal value = 0;
            if (cost)
            {
                var stock = await ((IQueryable<Products>)Tab(filtered, spec, TabActive)).Where(p => p.TrackStock)
                    .Select(p => new { p.CurrentQuantity, p.AverageCost }).ToListAsync();
                value = stock.Where(s => s.CurrentQuantity > 0).Sum(s => Domain.Common.MoneyMath.RoundMoney(s.CurrentQuantity * s.AverageCost));
            }
            kpis.Add(new("value", "قيمة المخزون بالتكلفة", cost ? value : null, ColumnKind.Money, TabActive));
        }
        foreach (var c in columns.Where(c => c.Total))
        {
            kpis.Add(new("sum." + c.Key, "إجمالي " + c.Header, totals[c.Key], c.Kind, null));
        }
        if (spec.ActiveField is not null)
        {
            kpis.Add(new("inactive", "غير النشط", tabs[1].Count, ColumnKind.Number, TabInactive));
        }
        var page = await Sort(inTab, spec, q.SortBy, q.Descending).Skip(q.Skip).Take(q.Take).ToListAsync();
        var rows = page.Select(e => Row(spec, e, columns, lookups, english)).ToList();
        return new ListResult<ErpRow>(rows, total, totals, tabs, kpis);
    }

    /// <summary>Every row of the list in its order (export), at most max.</summary>
    public async Task<List<ErpRow>> AllAsync<T>(ScreenSpec<T> spec, ListQuery q, int employeeId, bool english, int max = 10000)
        where T : class, new()
    {
        var all = q.Copy();
        all.Page = 0;
        all.PageSize = ListQuery.MaxPageSize;
        var rows = new List<ErpRow>();
        while (rows.Count < max)
        {
            var page = await PageAsync(spec, all, employeeId, english);
            rows.AddRange(page.Rows);
            if (page.Rows.Count < all.PageSize)
            {
                break;
            }
            all.Page++;
        }
        return rows.Take(max).ToList();
    }

    /// <summary>The keys of the list in its order (previous / next on the record page).</summary>
    public async Task<(int? Previous, int? Next, int Position, int Count)> NeighboursAsync<T>(ScreenSpec<T> spec, ListQuery q, int key)
        where T : class, new()
    {
        await using var db = await factory.CreateDbContextAsync();
        var keys = (await Sort(Tab(Filtered(db, spec, q), spec, q.Tab), spec, q.SortBy, q.Descending).Take(20000).ToListAsync())
            .Select(spec.KeyOf).ToList();
        int at = keys.IndexOf(key);
        if (at < 0)
        {
            return (null, null, 0, keys.Count);
        }
        return (at > 0 ? keys[at - 1] : null, at < keys.Count - 1 ? keys[at + 1] : null, at + 1, keys.Count);
    }

    private static async Task<decimal> SumAsync<T>(IQueryable<T> x, string field)
    {
        var prop = typeof(T).GetProperty(field)!;
        var e = Expression.Parameter(typeof(T), "e");
        Expression body = Expression.Property(e, prop);
        if (prop.PropertyType == typeof(decimal))
        {
            body = Expression.Convert(body, typeof(decimal?));
        }
        var values = await x.Select(Expression.Lambda<Func<T, decimal?>>(body, e)).ToListAsync();
        return values.Sum(v => v ?? 0m);
    }

    private static ErpRow Row<T>(ScreenSpec<T> spec, T e, IEnumerable<ListColumn> columns, Dictionary<string, Dictionary<string, string>> lookups,
                                 bool english) where T : class, new()
    {
        var values = new Dictionary<string, object?>();
        var texts = new Dictionary<string, string>();
        foreach (var c in columns)
        {
            object? v = typeof(T).GetProperty(c.Key)?.GetValue(e);
            values[c.Key] = v;
            string text = DataScreenService.Cell(spec, e, c.Key, english);
            if (lookups.TryGetValue(c.Key, out var names) && v is not null &&
                names.TryGetValue(Convert.ToString(v, CultureInfo.InvariantCulture) ?? "", out var name))
            {
                text = name;
            }
            texts[c.Key] = text;
        }
        bool active = spec.ActiveField is null || typeof(T).GetProperty(spec.ActiveField)?.GetValue(e) is not false;
        return new ErpRow(spec.KeyOf(e), active, values, texts);
    }

    // ------------------------------------------------------------------ the cell edit and the undo

    /// <summary>The edit of one cell (docs/89 4.7 item 5): only a column marked Editable, the value read as the form reads it, then
    /// the save of the record with every check of the form (permission, rules, the screen's rules, audit).</summary>
    public async Task<SaveResult> SaveCellAsync<T>(ScreenSpec<T> spec, int key, string field, string? value, ActingUser user,
                                                   bool confirmed = false) where T : class, new()
    {
        var column = spec.ListColumns.FirstOrDefault(c => c.Key == field && c.Editable);
        var f = spec.Field(field);
        if (column is null || f is null || (await screens.HiddenFieldsAsync(spec, user.EmployeeID)).Contains(field))
        {
            return SaveResult.Refuse("لا يُعدَّل هذا الحقل من القائمة.", field);
        }
        var e = await screens.LoadAsync(spec, key);
        if (e is null)
        {
            return SaveResult.Refuse("السجل غير موجود.");
        }
        object? typed;
        string v = (value ?? "").Trim();
        if (v.Length == 0)
        {
            typed = null;
        }
        else if (decimal.TryParse(v, NumberStyles.Number, CultureInfo.InvariantCulture, out var d))
        {
            typed = d;
        }
        else
        {
            return SaveResult.Refuse("القيمة في حقل «" + f.Label + "» غير صحيحة.", field);
        }
        try
        {
            f.Set(e, typed);
        }
        catch (Exception ex) when (ex is FormatException or OverflowException or InvalidCastException)
        {
            return SaveResult.Refuse("القيمة في حقل «" + f.Label + "» غير صحيحة.", field);
        }
        return await screens.SaveAsync(spec, e, false, user, confirmed);
    }

    /// <summary>The undo of a deactivation (within ListRules.UndoSeconds): the record active again through the save.</summary>
    public async Task<SaveResult> ReactivateAsync<T>(ScreenSpec<T> spec, int key, ActingUser user) where T : class, new()
    {
        if (spec.ActiveField is null)
        {
            return SaveResult.Refuse("لا يمكن التراجع.");
        }
        var e = await screens.LoadAsync(spec, key);
        if (e is null)
        {
            return SaveResult.Refuse("السجل غير موجود.");
        }
        typeof(T).GetProperty(spec.ActiveField)!.SetValue(e, true);
        var r = await screens.SaveAsync(spec, e, false, user, confirmed: true);
        return r.Status == SaveStatus.Saved ? r with { Message = "تم التراجع." } : r;
    }

    /// <summary>The value of a column of a row for the export (numbers, dates and yes/no as such, look-ups as their names).</summary>
    public static object? Cell(ErpRow r, ListColumn c) => c.Kind switch
    {
        ColumnKind.Money or ColumnKind.Quantity or ColumnKind.Number when r.Values.GetValueOrDefault(c.Key) is decimal d => d,
        ColumnKind.Number when r.Values.GetValueOrDefault(c.Key) is int i => i,
        ColumnKind.Date or ColumnKind.DateTime => r.Values.GetValueOrDefault(c.Key) as DateTime?,
        ColumnKind.Bool => r.Values.GetValueOrDefault(c.Key) is true,
        _ => r.Texts.GetValueOrDefault(c.Key),
    };
}
