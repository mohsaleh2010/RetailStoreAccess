using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Lists;

namespace RetailStore.Data.Services;

public sealed record DraftItem(int DraftID, string DocKind, string DocKey, string Content, DateTime SavedAt);

/// <summary>The drafts of documents being written on the web (DocumentDrafts, docs/89 4.7 item 3, docs/93): saved by itself while
/// the user types, offered again when he comes back, deleted once the document is saved or given up. One draft per user,
/// kind of document and document (DocKey "new" or the record).</summary>
public sealed class DraftService(IDbContextFactory<RetailDbContext> factory)
{
    /// <summary>Saves (replaces) the draft; "" when saved, else the message.</summary>
    public async Task<string> SaveAsync(int employeeId, string kind, string? docKey, string content)
    {
        if (!ListRules.DraftKinds.ContainsKey(kind))
        {
            return ListRules.MsgDraftKind;
        }
        if ((content ?? "").Length > ListRules.DraftMaxChars)
        {
            return ListRules.MsgDraftTooLarge;
        }
        string key = Key(docKey);
        await using var db = await factory.CreateDbContextAsync();
        var row = await db.DocumentDrafts.FirstOrDefaultAsync(d => d.EmployeeID == employeeId && d.DocKind == kind && d.DocKey == key);
        if (row is null)
        {
            row = new DocumentDrafts { EmployeeID = employeeId, DocKind = kind, DocKey = key };
            db.DocumentDrafts.Add(row);
        }
        row.Content = content;
        row.SavedAt = DateTime.Now;
        await db.SaveChangesAsync();
        return "";
    }

    public async Task<DraftItem?> LoadAsync(int employeeId, string kind, string? docKey)
    {
        string key = Key(docKey);
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.DocumentDrafts.AsNoTracking().FirstOrDefaultAsync(x => x.EmployeeID == employeeId && x.DocKind == kind && x.DocKey == key);
        return d is null ? null : new DraftItem(d.DraftID, d.DocKind, d.DocKey, d.Content ?? "", d.SavedAt ?? DateTime.MinValue);
    }

    /// <summary>The drafts of the user, newest first (what he left unfinished).</summary>
    public async Task<List<DraftItem>> ListAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.DocumentDrafts.AsNoTracking().Where(x => x.EmployeeID == employeeId).ToListAsync();
        return rows.OrderByDescending(x => x.SavedAt ?? DateTime.MinValue).Select(d => new DraftItem(d.DraftID, d.DocKind, d.DocKey, d.Content ?? "", d.SavedAt ?? DateTime.MinValue)).ToList();
    }

    /// <summary>Deletes the draft (after the save or when the user gives it up); returns what it held, for the undo.</summary>
    public async Task<DraftItem?> DeleteAsync(int employeeId, string kind, string? docKey)
    {
        string key = Key(docKey);
        await using var db = await factory.CreateDbContextAsync();
        var d = await db.DocumentDrafts.FirstOrDefaultAsync(x => x.EmployeeID == employeeId && x.DocKind == kind && x.DocKey == key);
        if (d is null)
        {
            return null;
        }
        db.DocumentDrafts.Remove(d);
        await db.SaveChangesAsync();
        return new DraftItem(d.DraftID, d.DocKind, d.DocKey, d.Content ?? "", d.SavedAt ?? DateTime.MinValue);
    }

    private static string Key(string? docKey) => string.IsNullOrWhiteSpace(docKey) ? ListRules.NewDocKey : docKey.Trim();
}
