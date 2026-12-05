namespace RetailStore.Data.Services;

/// <summary>The audit lines of a record a work page changes itself (modAudit): ADD after it is added (AuditFormAfter of a new row),
/// an edit with the fields that changed (AuditSnapshot + AuditEdited), a delete with every field it had (AuditSnapshot +
/// AuditDeleted).</summary>
internal static class LineAudit
{
    private static string Key(int id) => id.ToString(System.Globalization.CultureInfo.InvariantCulture);

    public static Task AddedAsync(RetailDbContext db, ActingUser user, string table, int id, object entity)
    {
        var after = Audit.Snapshot(table, entity);
        var changes = after.Where(s => !Audit.IsEmpty(s.Value))
                           .Select(s => new AuditChange(s.Field, s.Caption, "", Audit.ValueText(s.Value))).ToList();
        return Audit.WriteAsync(db, user, "ADD", table, Key(id), Audit.Label(after.Select(s => (s.Field, s.Value))), changes);
    }

    public static Task EditedAsync(RetailDbContext db, ActingUser user, string action, string table, int id,
                                   List<(string Field, string Caption, object? Value)> before, object entity)
    {
        var after = Audit.Snapshot(table, entity);
        var changes = before.Zip(after).Where(x => !Audit.SameValue(x.First.Value, x.Second.Value))
                            .Select(x => new AuditChange(x.First.Field, x.First.Caption, Audit.ValueText(x.First.Value), Audit.ValueText(x.Second.Value)))
                            .ToList();
        return Audit.WriteAsync(db, user, action, table, Key(id), Audit.Label(after.Select(s => (s.Field, s.Value))), changes);
    }

    public static Task DeletedAsync(RetailDbContext db, ActingUser user, string action, string table, int id,
                                    List<(string Field, string Caption, object? Value)> snapshot)
    {
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList();
        return Audit.WriteAsync(db, user, action, table, Key(id), Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
    }
}
