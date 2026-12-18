using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Lists;

namespace RetailStore.Data.Services;

/// <summary>A saved view of a list page as the user sees it: his own or shared by an administrator.</summary>
public sealed record SavedViewItem(int ViewID, string ViewName, bool IsShared, bool Mine, SavedViewContent Content);

/// <summary>The saved views of the list pages (SavedViews, docs/93): a name for the period, tab, filters, columns and order of a
/// screen, for the user alone or, for an administrator, for everyone. The list = the user's own views then the shared views of
/// others, by name.</summary>
public sealed class SavedViewService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public async Task<List<SavedViewItem>> ListAsync(int employeeId, string screen)
    {
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.SavedViews.AsNoTracking()
            .Where(v => v.ScreenKey == screen && (v.EmployeeID == employeeId || v.IsShared))
            .ToListAsync();
        return rows.OrderBy(v => v.EmployeeID == employeeId ? 0 : 1).ThenBy(v => v.ViewName)
            .Select(v => new SavedViewItem(v.ViewID, v.ViewName, v.IsShared, v.EmployeeID == employeeId,
                                           SavedViewContent.Parse(v.Content) ?? new SavedViewContent()))
            .ToList();
    }

    /// <summary>Saves a view under its name (the user's view of the same name is replaced). Shared = administrators only.
    /// Returns (message, view id); the id is 0 when it was refused.</summary>
    public async Task<(string Message, int ViewID)> SaveAsync(ActingUser user, string screen, string name, SavedViewContent content,
                                                             bool shared)
    {
        string problem = ListRules.ViewNameProblem(name);
        if (problem.Length > 0)
        {
            return (problem, 0);
        }
        if (shared && !await permissions.IsAdministratorAsync(user.EmployeeID))
        {
            return (ListRules.MsgViewShared, 0);
        }
        string n = name.Trim();
        await using var db = await factory.CreateDbContextAsync();
        var row = await db.SavedViews.FirstOrDefaultAsync(v => v.EmployeeID == user.EmployeeID && v.ScreenKey == screen && v.ViewName == n);
        if (row is null)
        {
            if (await db.SavedViews.CountAsync(v => v.EmployeeID == user.EmployeeID && v.ScreenKey == screen) >= ListRules.MaxViewsPerScreen)
            {
                return (ListRules.MsgViewTooMany, 0);
            }
            row = new SavedViews { EmployeeID = user.EmployeeID, ScreenKey = screen, ViewName = n, CreatedAt = DateTime.Now };
            db.SavedViews.Add(row);
        }
        row.Content = content.ToJson();
        row.IsShared = shared;
        row.UpdatedAt = DateTime.Now;
        await db.SaveChangesAsync();
        return (ListRules.MsgViewSaved, row.ViewID);
    }

    /// <summary>Deletes a view: the user's own; a shared view of another user only by an administrator.</summary>
    public async Task<string> DeleteAsync(ActingUser user, int viewId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var row = await db.SavedViews.FirstOrDefaultAsync(v => v.ViewID == viewId);
        if (row is null)
        {
            return "السجل غير موجود";
        }
        if (row.EmployeeID != user.EmployeeID && !(row.IsShared && await permissions.IsAdministratorAsync(user.EmployeeID)))
        {
            return ListRules.MsgViewNotYours;
        }
        db.SavedViews.Remove(row);
        await db.SaveChangesAsync();
        return ListRules.MsgViewDeleted;
    }
}
