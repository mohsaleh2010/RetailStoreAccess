using Microsoft.EntityFrameworkCore;
using RetailStore.Domain.Common;

namespace RetailStore.Data.Services;

/// <summary>A line of frmEnglishNameLines (tmpEnglishNames): the table and its caption, the key, the Arabic name, the English name
/// typed (EnglishName) and the one saved (OldEnglish), and the size of the English field.</summary>
public sealed class EnglishNameRow
{
    public string Table { get; init; } = "";
    public string TableTitle { get; init; } = "";
    public int Key { get; init; }
    public string ArabicName { get; init; } = "";
    public string? EnglishName { get; set; }
    public string? OldEnglish { get; set; }
    public int MaxLen { get; init; }

    public bool Changed => !string.Equals((EnglishName ?? "").Trim(), OldEnglish ?? "", StringComparison.Ordinal);
}

/// <summary>An English name to save: the table, the key and the name (empty = none).</summary>
public sealed record EnglishNameChange(string Table, int Key, string? EnglishName);

/// <summary>The English names screen of Access on the web (plan 8, batch 8J-1, docs/107): frmEnglishNames and modEnglishNames
/// (EnglishNamesShow, EnglishNamesSuggest = Transliterate, SaveEnglishNameRows) with the same rules and messages. The tables are
/// those of NAME_TABLES (Transliteration.Tables, generated from master_en.names_screen_specs).</summary>
public sealed class EnglishNamesService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string Form = "frmEnglishNames";
    public const string AllTables = "ALL";

    private static EnglishNameTable? Spec(string table) => Transliteration.Tables.FirstOrDefault(t => t.Table == table);

    private static Type EntityType(EnglishNameTable t) =>
        typeof(RetailDbContext).Assembly.GetType("RetailStore.Data.Entities." + t.Table)
        ?? throw new InvalidOperationException("no entity for " + t.Table);

    private static object? Get(object e, string field) => e.GetType().GetProperty(field)!.GetValue(e);

    /// <summary>EnglishNamesShow: the names of the chosen table (or of all, in the order of the tables), each table by its Arabic name;
    /// only those without an English name when missingOnly.</summary>
    public async Task<List<EnglishNameRow>> ListAsync(string? table, bool missingOnly)
    {
        string chosen = string.IsNullOrEmpty(table) ? AllTables : table;
        await using var db = await factory.CreateDbContextAsync();
        var rows = new List<EnglishNameRow>();
        foreach (var t in Transliteration.Tables.Where(t => chosen == AllTables || chosen == t.Table))
        {
            var records = await QueryOf(db, EntityType(t)).ToListAsync();
            var part = records.Select(e => new EnglishNameRow
            {
                Table = t.Table, TableTitle = t.Caption, Key = Convert.ToInt32(Get(e, t.KeyField)),
                ArabicName = (string?)Get(e, t.ArabicField) ?? "", EnglishName = NullIfEmpty((string?)Get(e, t.EnglishField)),
                OldEnglish = NullIfEmpty((string?)Get(e, t.EnglishField)), MaxLen = t.Size,
            });
            if (missingOnly)
            {
                part = part.Where(r => r.OldEnglish is null);
            }
            rows.AddRange(part.OrderBy(r => r.ArabicName, StringComparer.Ordinal).ThenBy(r => r.Key));
        }
        return rows;
    }

    private static string? NullIfEmpty(string? s) => string.IsNullOrEmpty(s) ? null : s;

    private static IQueryable<object> QueryOf(RetailDbContext db, Type type)
    {
        var set = typeof(DbContext).GetMethods().Single(m => m.Name == nameof(DbContext.Set) && m.GetParameters().Length == 0)
            .MakeGenericMethod(type).Invoke(db, null)!;
        return ((IQueryable)set).Cast<object>().AsNoTracking();
    }

    /// <summary>EnglishNamesSuggest: every empty English name of the list gets its transliteration (cut to its field); nothing is saved.
    /// Returns how many were suggested.</summary>
    public static int Suggest(IEnumerable<EnglishNameRow> rows)
    {
        int n = 0;
        foreach (var r in rows.Where(r => string.IsNullOrWhiteSpace(r.EnglishName)))
        {
            string s = Transliteration.Suggest(r.ArabicName);
            s = (s.Length <= r.MaxLen ? s : s[..r.MaxLen]).Trim();
            if (s.Length > 0)
            {
                r.EnglishName = s;
                n++;
            }
        }
        return n;
    }

    /// <summary>SaveEnglishNames / SaveEnglishNameRows: the screen permission, then no name longer than its field (nothing is written
    /// then), then every name that changed, each with its audit line. Returns "" and how many were saved, or the message.</summary>
    public async Task<(string Problem, int Saved)> SaveAsync(ActingUser user, IReadOnlyList<EnglishNameChange> changes)
    {
        string problem = await permissions.ActionProblemAsync(user.EmployeeID, Form, ScreenAction.Edit);
        if (problem.Length > 0)
        {
            return (problem, 0);
        }
        foreach (var c in changes)
        {
            var t = Spec(c.Table);
            if (t is null)
            {
                return ("السجل غير موجود.", 0);
            }
            string name = (c.EnglishName ?? "").Trim();
            if (name.Length > t.Size)
            {
                return ("الاسم الإنجليزي أطول من " + t.Size + " حرفًا: " + name, 0);
            }
        }
        await using var db = await factory.CreateDbContextAsync();
        var found = new List<(EnglishNameTable Spec, object Entity, string Name)>();
        foreach (var c in changes)
        {
            var t = Spec(c.Table)!;
            var e = await db.FindAsync(EntityType(t), c.Key);
            if (e is null)
            {
                return ("السجل غير موجود.", 0);
            }
            found.Add((t, e, (c.EnglishName ?? "").Trim()));
        }
        int saved = 0;
        foreach (var (t, e, name) in found)
        {
            if (string.Equals(name, (string?)Get(e, t.EnglishField) ?? "", StringComparison.Ordinal))
            {
                continue;
            }
            var before = Audit.Snapshot(t.Table, e);
            e.GetType().GetProperty(t.EnglishField)!.SetValue(e, name.Length > 0 ? name : null);
            await db.SaveChangesAsync();
            await LineAudit.EditedAsync(db, user, "EDIT", t.Table, Convert.ToInt32(Get(e, t.KeyField)), before, e);
            saved++;
        }
        return ("", saved);
    }

    /// <summary>The message of EnglishNamesSuggest.</summary>
    public static string SuggestedMessage(int n) => "اقتراحات جديدة: " + n + "\n" + "راجعها وعدّل ما يلزم ثم اضغط حفظ.";

    /// <summary>The message of SaveEnglishNames after a save.</summary>
    public static string SavedMessage(int saved) => "تم حفظ الأسماء الإنجليزية: " + saved;
}
