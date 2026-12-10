using Microsoft.EntityFrameworkCore;

namespace RetailStore.Data.Services;

/// <summary>A computer on which Access is activated (lstMachines of frmActivation).</summary>
public sealed record ActivationRow(int ActivationID, string MachineID, string ComputerName, DateTime? ActivatedAt, string ActivatedBy);

/// <summary>The activation screen of Access on the web (plan 8, batch 8K, docs/109; docs/89 decision 1): the site is on the
/// customer's host and needs no activation, and the license secret never goes to a server, so the web makes no code and checks none. An
/// administrator sees the activated computers and removes one (modActivation.RemoveActivation, the same checks and messages); a
/// computer is activated in Access, with the code the programmer sends for its machine id.</summary>
public sealed class ActivationService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string Form = "frmActivation";

    /// <summary>The message of the page to a user who is not an administrator.</summary>
    public const string AdminOnly = "تفعيل البرنامج لمدير النظام فقط.";

    /// <summary>The question of RemoveSelectedActivation.</summary>
    public const string RemoveQuestion = "إلغاء تفعيل الجهاز المحدد؟ لن يعمل عليه البرنامج حتى يُفعَّل بكود جديد.";

    /// <summary>lstMachines: the activated computers, the latest first.</summary>
    public async Task<List<ActivationRow>> ListAsync()
    {
        await using var db = await factory.CreateDbContextAsync();
        return await (from a in db.Activations.AsNoTracking()
                      join e in db.Employees.AsNoTracking() on a.EmployeeID equals (int?)e.EmployeeID into who
                      from e in who.DefaultIfEmpty()
                      orderby a.ActivatedAt descending, a.ActivationID descending
                      select new ActivationRow(a.ActivationID, a.MachineID, a.ComputerName ?? "", a.ActivatedAt, e != null ? e.EmployeeName : ""))
            .ToListAsync();
    }

    /// <summary>modActivation.RemoveActivation: "" when removed.</summary>
    public async Task<string> RemoveAsync(ActingUser user, int? activationId)
    {
        if (!await permissions.IsAdministratorAsync(user.EmployeeID))
        {
            return "إلغاء التفعيل لمدير النظام فقط.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var a = activationId is { } id ? await db.Activations.SingleOrDefaultAsync(x => x.ActivationID == id) : null;
        if (a is null)
        {
            return "اختر الجهاز من القائمة.";
        }
        db.Activations.Remove(a);
        Audit.LogAction(db, user, "DEACTIVATE", "Activations", a.MachineID);
        await db.SaveChangesAsync();
        return "";
    }
}
