using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain;

namespace RetailStore.Data.Services;

/// <summary>A role of cboRole of frmRoles: its users (active, not the programmer) and its description.</summary>
public sealed record RoleRow(int RoleID, string RoleName, string Description, int Users);

/// <summary>A line of frmRolePermLines (tmpRolePermissions): the permission, its group and whether the role has it.</summary>
public sealed record RolePermissionRow(string PermissionKey, string PermissionName, string ModuleName, int SortOrder, bool Granted);

/// <summary>A user of cboUser of frmUserScreens (USER_ROWS: not the programmer) with his role.</summary>
public sealed record ScreenUserRow(int EmployeeID, string EmployeeName, string Username, int RoleID, string RoleName, bool CustomScreens);

/// <summary>A line of frmUserScreenLines (tmpUserScreens): the screen, the actions it has and what the user may do in it.</summary>
public sealed class UserScreenRow
{
    public string ScreenName { get; init; } = "";
    public string ScreenTitle { get; init; } = "";
    public string ModuleName { get; init; } = "";
    public int SortOrder { get; init; }
    public bool HasAdd { get; init; }
    public bool HasEdit { get; init; }
    public bool HasDelete { get; init; }
    public bool CanOpen { get; set; }
    public bool CanAdd { get; set; }
    public bool CanEdit { get; set; }
    public bool CanDelete { get; set; }

    /// <summary>ActionsNote of FillUserScreens: the actions of the screen, else "open and view only".</summary>
    public string ActionsNote => HasAdd || HasEdit || HasDelete
        ? string.Join("، ", new[] { HasAdd ? "إضافة" : "", HasEdit ? "تعديل" : "", HasDelete ? "حذف" : "" }.Where(x => x.Length > 0))
        : "فتح وعرض فقط";
}

/// <summary>The users screens of modSecurityScreens (plan 8, batch 8I, docs/106): the permissions of each role (frmRoles: RolePicked,
/// SaveRolePermissionSet), the screens of one user (frmUserScreens: FillUserScreens, UserScreenLineChanged, SaveUserScreensFor), the
/// password an administrator sets for a user (frmChangePassword opened from frmUsers: SaveChangedPassword) and the unlock of a locked
/// account (UnlockUser). Same checks, order and Arabic messages as the module; the rows are those of the same tables.</summary>
public sealed class UserAdminService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, SecurityService security)
{
    public const string UsersForm = "frmUsers";
    public const string RolesForm = "frmRoles";
    public const string ScreensForm = "frmUserScreens";
    /// <summary>RolesLoad: the role shown first (the cashier, the role most often adjusted).</summary>
    public const int FirstRole = 3;

    // ------------------------------------------------------------------ roles (frmRoles)

    /// <summary>The roles of cboRole (ROLE_ROWS) with the line lblRoleInfo of RolePicked.</summary>
    public async Task<List<RoleRow>> RolesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var users = await db.Employees.AsNoTracking().Where(e => e.IsActive && !e.IsDeveloper)
            .GroupBy(e => e.RoleID).Select(g => new { g.Key, N = g.Count() }).ToDictionaryAsync(x => x.Key, x => x.N);
        return (await db.Roles.AsNoTracking().OrderBy(r => r.RoleID).ToListAsync())
            .Select(r => new RoleRow(r.RoleID, english ? r.RoleNameEn ?? r.RoleName : r.RoleName, r.Description ?? "",
                                     users.GetValueOrDefault(r.RoleID))).ToList();
    }

    /// <summary>RolePicked: every permission ([@Permissions], in the interface language) with Granted when the role has it.</summary>
    public async Task<List<RolePermissionRow>> RolePermissionsAsync(int roleId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var granted = (await db.RolePermissions.AsNoTracking().Where(r => r.RoleID == roleId).Select(r => r.PermissionKey).ToListAsync())
            .ToHashSet();
        return (await db.Permissions.AsNoTracking().OrderBy(p => p.SortOrder).ToListAsync())
            .Select(p => new RolePermissionRow(p.PermissionKey, english ? p.PermissionNameEn ?? p.PermissionName : p.PermissionName,
                                               (english ? p.ModuleNameEn ?? p.ModuleName : p.ModuleName) ?? "", p.SortOrder,
                                               granted.Contains(p.PermissionKey))).ToList();
    }

    /// <summary>SaveRolePermissions (CanScreenAction EDIT of the screen) then SaveRolePermissionSet: the permission USERS, never the
    /// administrator role, a role that exists; the old set replaced in one transaction; ROLE_PERMISSIONS in the audit trail.</summary>
    public async Task<string> SaveRolePermissionsAsync(ActingUser user, int roleId, IEnumerable<string> keys)
    {
        string denied = await permissions.ActionProblemAsync(user.EmployeeID, RolesForm, ScreenAction.Edit);
        if (denied.Length > 0)
        {
            return denied;
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
        {
            return "لا تملك صلاحية إدارة الصلاحيات.";
        }
        if (roleId == AppData.AdminRoleId)
        {
            return "دور مدير النظام يملك كل الصلاحيات دائمًا.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.Roles.AnyAsync(r => r.RoleID == roleId))
        {
            return "اختر الدور.";
        }
        var known = (await db.Permissions.AsNoTracking().Select(p => p.PermissionKey).ToListAsync()).ToHashSet();
        var list = keys.Select(k => k.Trim()).Where(known.Contains).Distinct().ToList();
        await using var tx = await db.Database.BeginTransactionAsync();
        await db.RolePermissions.Where(r => r.RoleID == roleId).ExecuteDeleteAsync();
        foreach (string k in list)
        {
            db.RolePermissions.Add(new RolePermissions { RoleID = roleId, PermissionKey = k });
        }
        Audit.LogAction(db, user, "ROLE_PERMISSIONS", "Roles", roleId.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        string.Join(",", list));
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return "";
    }

    // ------------------------------------------------------------------ the screens of a user (frmUserScreens)

    /// <summary>The users of cboUser (USER_ROWS: every user but the programmer, by name) with their role.</summary>
    public async Task<List<ScreenUserRow>> ScreenUsersAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await (from e in db.Employees.AsNoTracking()
                      join r in db.Roles.AsNoTracking() on e.RoleID equals r.RoleID
                      where !e.IsDeveloper
                      orderby e.EmployeeName, e.EmployeeID
                      select new ScreenUserRow(e.EmployeeID, e.EmployeeName, e.Username, e.RoleID,
                                               english ? r.RoleNameEn ?? r.RoleName : r.RoleName, e.CustomScreens)).ToListAsync();
    }

    /// <summary>UserScreensLoad: the first user who is not an administrator, else the first one.</summary>
    public static int FirstScreenUser(IReadOnlyList<ScreenUserRow> users) =>
        users.FirstOrDefault(u => u.RoleID != AppData.AdminRoleId)?.EmployeeID ?? users.FirstOrDefault()?.EmployeeID ?? 0;

    /// <summary>modSecurity.UsesCustomScreens for any user.</summary>
    public async Task<bool> UsesCustomScreensAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.Employees.AnyAsync(e => e.EmployeeID == employeeId && e.IsActive && !e.IsDeveloper &&
                                                e.RoleID != AppData.AdminRoleId && e.CustomScreens);
    }

    /// <summary>FillUserScreens: every screen ([@Screens]) with what the user may do: his own lines (UserScreens, an action only
    /// where the screen has it), or from his role (an administrator opens all; else a screen without a permission or whose
    /// permission the role has), each action where the screen has it.</summary>
    public async Task<List<UserScreenRow>> UserScreensAsync(int employeeId, bool fromRole, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        int roleId = await db.Employees.AsNoTracking().Where(e => e.EmployeeID == employeeId).Select(e => e.RoleID).FirstOrDefaultAsync();
        var screens = await db.Screens.AsNoTracking().OrderBy(s => s.SortOrder).ToListAsync();
        var rows = screens.Select(s => new UserScreenRow
        {
            ScreenName = s.ScreenName, ScreenTitle = english ? s.ScreenTitleEn ?? s.ScreenTitle : s.ScreenTitle,
            ModuleName = (english ? s.ModuleNameEn ?? s.ModuleName : s.ModuleName) ?? "", SortOrder = s.SortOrder,
            HasAdd = s.HasAdd, HasEdit = s.HasEdit, HasDelete = s.HasDelete,
        }).ToList();
        if (!fromRole)
        {
            var own = await db.UserScreens.AsNoTracking().Where(u => u.EmployeeID == employeeId).ToDictionaryAsync(u => u.ScreenName);
            foreach (var r in rows)
            {
                if (own.TryGetValue(r.ScreenName, out var u))
                {
                    r.CanOpen = u.CanOpen;
                    r.CanAdd = u.CanAdd && r.HasAdd;
                    r.CanEdit = u.CanEdit && r.HasEdit;
                    r.CanDelete = u.CanDelete && r.HasDelete;
                }
            }
            return rows;
        }
        if (roleId == AppData.AdminRoleId)
        {
            rows.ForEach(r => r.CanOpen = true);
        }
        else
        {
            var granted = (await db.RolePermissions.AsNoTracking().Where(p => p.RoleID == roleId).Select(p => p.PermissionKey).ToListAsync())
                .ToHashSet();
            var keyOf = screens.ToDictionary(s => s.ScreenName, s => s.PermissionKey);
            foreach (var r in rows)
            {
                string? key = keyOf[r.ScreenName];
                r.CanOpen = key is null || granted.Contains(key);
            }
        }
        foreach (var r in rows)
        {
            r.CanAdd = r.CanOpen && r.HasAdd;
            r.CanEdit = r.CanOpen && r.HasEdit;
            r.CanDelete = r.CanOpen && r.HasDelete;
        }
        return rows;
    }

    /// <summary>UserScreenLineChanged: closing a screen takes its actions away; an action the screen does not have is refused with
    /// its message; an action given opens the screen. Returns "" or the message (ShowInfo).</summary>
    public static string LineChanged(UserScreenRow row, string field, bool value)
    {
        if (field == "CanOpen")
        {
            row.CanOpen = value;
            if (!value)
            {
                row.CanAdd = false;
                row.CanEdit = false;
                row.CanDelete = false;
            }
            return "";
        }
        bool has = field switch { "CanAdd" => row.HasAdd, "CanEdit" => row.HasEdit, _ => row.HasDelete };
        if (value && !has)
        {
            return "هذا الإجراء غير موجود في شاشة «" + row.ScreenTitle + "».";
        }
        switch (field)
        {
            case "CanAdd": row.CanAdd = value; break;
            case "CanEdit": row.CanEdit = value; break;
            default: row.CanDelete = value; break;
        }
        if (value)
        {
            row.CanOpen = true;
        }
        return "";
    }

    /// <summary>UserScreensAll: every screen opened (or closed) with every action it has.</summary>
    public static void SetAll(IEnumerable<UserScreenRow> rows, bool granted)
    {
        foreach (var r in rows)
        {
            r.CanOpen = granted;
            r.CanAdd = granted && r.HasAdd;
            r.CanEdit = granted && r.HasEdit;
            r.CanDelete = granted && r.HasDelete;
        }
    }

    /// <summary>SaveUserScreens (CanScreenAction EDIT of the screen) then SaveUserScreensFor: the permission USERS; a user who is not the
    /// programmer, not an administrator, not oneself; with own screens at least one screen opened; the lines replaced and
    /// Employees.CustomScreens set in one transaction; USER_SCREENS in the audit trail.</summary>
    public async Task<string> SaveUserScreensAsync(ActingUser user, int employeeId, bool custom, IReadOnlyCollection<UserScreenRow> rows)
    {
        string denied = await permissions.ActionProblemAsync(user.EmployeeID, ScreensForm, ScreenAction.Edit);
        if (denied.Length > 0)
        {
            return denied;
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
        {
            return "لا تملك صلاحية إدارة المستخدمين.";
        }
        await using var db = await factory.CreateDbContextAsync();
        int? roleId = await db.Employees.AsNoTracking().Where(e => e.EmployeeID == employeeId && !e.IsDeveloper)
            .Select(e => (int?)e.RoleID).FirstOrDefaultAsync();
        if (roleId is null)
        {
            return "اختر المستخدم.";
        }
        if (roleId == AppData.AdminRoleId)
        {
            return "مدير النظام يفتح كل الشاشات بكل الصلاحيات دائمًا.";
        }
        if (employeeId == user.EmployeeID)
        {
            return "لا يمكنك تغيير صلاحياتك بنفسك.";
        }
        if (custom && !rows.Any(r => r.CanOpen))
        {
            return "اختر شاشة واحدة على الأقل، أو ألغِ «صلاحيات شاشات خاصة».";
        }
        var screens = await db.Screens.AsNoTracking().ToDictionaryAsync(s => s.ScreenName);
        await using var tx = await db.Database.BeginTransactionAsync();
        await db.UserScreens.Where(u => u.EmployeeID == employeeId).ExecuteDeleteAsync();
        if (custom)
        {
            foreach (var r in rows.Where(r => screens.ContainsKey(r.ScreenName)).DistinctBy(r => r.ScreenName))
            {
                var s = screens[r.ScreenName];
                db.UserScreens.Add(new UserScreens
                {
                    EmployeeID = employeeId, ScreenName = r.ScreenName, CanOpen = r.CanOpen, CanAdd = r.CanOpen && r.CanAdd && s.HasAdd,
                    CanEdit = r.CanOpen && r.CanEdit && s.HasEdit, CanDelete = r.CanOpen && r.CanDelete && s.HasDelete,
                });
            }
        }
        var e = await db.Employees.FirstAsync(x => x.EmployeeID == employeeId);
        e.CustomScreens = custom;
        Audit.LogAction(db, user, "USER_SCREENS", "Employees", employeeId.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        custom ? "custom" : "role");
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return "";
    }

    // ------------------------------------------------------------------ the password and the lock of a user (frmUsers)

    /// <summary>UserCurrent: the line lblPasswordState of the users screen.</summary>
    public static string PasswordState(Employees? e, bool isNew, DateTime now)
    {
        if (isNew || e is null)
        {
            return "بعد الحفظ عيّن كلمة المرور من زر «كلمة المرور».";
        }
        if (e.PasswordHash is null)
        {
            return "لم تُعيَّن كلمة مرور بعد، ولا يستطيع هذا المستخدم الدخول.";
        }
        if (e.LockedUntil is { } until && until > now)
        {
            return "الحساب مقفل حتى " + until.ToString("HH:mm", System.Globalization.CultureInfo.InvariantCulture) + " بسبب محاولات خاطئة.";
        }
        return e.MustChangePassword ? "كلمة مرور مؤقتة: سيُطلب تغييرها عند الدخول." : "كلمة المرور معيّنة.";
    }

    /// <summary>SaveChangedPassword for another user (frmChangePassword opened from frmUsers): the confirmation, the permission USERS,
    /// then modSecurity.SetUserPassword; his own password is ChangeOwnPassword (the current one asked first) (a temporary password by default: the user changes it at his next login).</summary>
    public async Task<string> SetPasswordAsync(ActingUser user, int employeeId, string newPassword, string confirm, bool mustChangeNext)
    {
        if (employeeId == user.EmployeeID)
        {
            // his own password: ChangeOwnPassword, which asks the current one (the page "change password" of the web)
            return await security.ChangeOwnPasswordAsync(user, "", newPassword ?? "", confirm ?? "");
        }
        if ((newPassword ?? "") != (confirm ?? ""))
        {
            return "تأكيد كلمة المرور لا يطابق كلمة المرور الجديدة.";
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
        {
            return "لا تملك صلاحية تعيين كلمات المرور.";
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            if (!await db.Employees.AnyAsync(e => e.EmployeeID == employeeId && !e.IsDeveloper))
            {
                return "المستخدم غير موجود.";
            }
        }
        return await security.SetUserPasswordAsync(employeeId, newPassword ?? "", mustChangeNext, user);
    }

    /// <summary>UnlockUser: the permission USERS, then the failed logins and the lock cleared; USER_UNLOCK in the audit trail.</summary>
    public async Task<string> UnlockAsync(ActingUser user, int employeeId)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
        {
            return "لا تملك صلاحية إدارة المستخدمين.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.FirstOrDefaultAsync(x => x.EmployeeID == employeeId && !x.IsDeveloper);
        if (e is null)
        {
            return "المستخدم غير موجود.";
        }
        e.FailedLoginCount = 0;
        e.LockedUntil = null;
        Audit.LogAction(db, user, "USER_UNLOCK", "Employees", employeeId.ToString(System.Globalization.CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return "";
    }
}
