using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Domain;
using RetailStore.Domain.Navigation;

namespace RetailStore.Data.Services;

/// <summary>A user in the list of frmUsers: his state (active, disabled, locked, no password yet), role and last login.</summary>
public sealed record UserRow(int EmployeeID, string Username, string EmployeeName, int RoleID, string RoleName, string State,
                             DateTime? LastLoginAt, bool TwoFactor, bool CustomScreens, bool IsActive);

/// <summary>A role (frmRoles cboRole) with its active users.</summary>
public sealed record RoleRow(int RoleID, string RoleCode, string RoleName, string? Description, int Users);

/// <summary>A line of the permissions of a role (tmpRolePermissions).</summary>
public sealed record PermissionLine(string PermissionKey, string PermissionName, string ModuleName, short SortOrder, bool Granted);

/// <summary>A line of the screens of a user (tmpUserScreens): what the screen has and what the user may do there.</summary>
public sealed record ScreenLine(string ScreenName, string ScreenTitle, string ModuleName, short SortOrder, bool HasAdd, bool HasEdit,
                                bool HasDelete, bool CanOpen, bool CanAdd, bool CanEdit, bool CanDelete);

/// <summary>A new role: its code, names, description, and the role whose permissions it starts with (0 = none).</summary>
public sealed record RoleInput(string? RoleCode, string? RoleName, string? RoleNameEn, string? Description, int CopyFromRoleID = 0);

/// <summary>The permissions module of the web (plan 8, phase 8B, docs/92): the users (frmUsers), the roles and their
/// permissions (frmRoles), the screens of a user (frmUserScreens) and the preview of a user's menu. The rules and Arabic
/// messages are those of modSecurity / modSecurityScreens, in their order (tests/test_user_admin.py compares them); the
/// tables are the same, so a change made here applies in Access too, and the reverse.</summary>
public sealed class UserAdminService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, DataScreenService screens,
                                     SecurityService security)
{
    public const string UsersForm = "frmUsers";
    public const string RolesForm = "frmRoles";
    public const string UserScreensForm = "frmUserScreens";

    // modSecurityScreens / modSecurity messages
    public const string NoUsersPermission = "لا تملك صلاحية إدارة المستخدمين.";
    public const string NoPasswordPermission = "لا تملك صلاحية تعيين كلمات المرور.";
    public const string NoRolesPermission = "لا تملك صلاحية إدارة الصلاحيات.";
    public const string AdminRoleFixed = "دور مدير النظام يملك كل الصلاحيات دائمًا.";
    public const string ChooseRole = "اختر الدور.";
    public const string ChooseUser = "اختر المستخدم.";
    public const string AdminAllScreens = "مدير النظام يفتح كل الشاشات بكل الصلاحيات دائمًا.";
    public const string NotOwnPermissions = "لا يمكنك تغيير صلاحياتك بنفسك.";
    public const string OneScreenAtLeast = "اختر شاشة واحدة على الأقل، أو ألغِ «صلاحيات شاشات خاصة».";
    public const string ConfirmMismatch = "تأكيد كلمة المرور لا يطابق كلمة المرور الجديدة.";
    public const string UserMissing = "المستخدم غير موجود.";
    // the web only (Access has no screen that adds a role)
    public const string RoleCodeRule = "رمز الدور من 2 إلى 20 حرفًا: حروف إنجليزية كبيرة أو أرقام أو شرطة سفلية.";
    public const string RoleNameNeeded = "اكتب اسم الدور.";
    public const string RoleCodeUsed = "رمز الدور مستخدم لدور آخر.";
    public const string RoleNameUsed = "اسم الدور مستخدم لدور آخر.";

    // ------------------------------------------------------------------ users (frmUsers)

    /// <summary>The users of frmUsers (the programmer only for the programmer), by name: a search in the name, user name or
    /// mobile, the inactive ones on request.</summary>
    public async Task<List<UserRow>> UsersAsync(int viewer, string? search, bool showInactive, bool english, DateTime? now = null)
    {
        DateTime at = now ?? DateTime.Now;
        await using var db = await factory.CreateDbContextAsync();
        bool developer = await IsDeveloperAsync(db, viewer);
        string s = (search ?? "").Trim();
        var q = from e in db.Employees.AsNoTracking()
                join r in db.Roles on e.RoleID equals r.RoleID
                where (developer || !e.IsDeveloper) && (showInactive || e.IsActive)
                select new { e, r.RoleName, r.RoleNameEn };
        if (s.Length > 0)
        {
            q = q.Where(x => x.e.EmployeeName.Contains(s) || x.e.Username.Contains(s) || (x.e.Mobile != null && x.e.Mobile.Contains(s)));
        }
        var rows = await q.OrderBy(x => x.e.EmployeeName).Take(DataScreenService.MaxListRows).ToListAsync();
        return rows.Select(x => new UserRow(x.e.EmployeeID, x.e.Username, x.e.EmployeeName, x.e.RoleID,
                                            english ? x.RoleNameEn ?? x.RoleName : x.RoleName, StateOf(x.e, at), x.e.LastLoginAt,
                                            x.e.TwoFactorEnabled, x.e.CustomScreens, x.e.IsActive)).ToList();
    }

    /// <summary>The state of an account: disabled, locked (until LockedUntil), no password yet, temporary password, active.</summary>
    public static string StateOf(Employees e, DateTime at) =>
        !e.IsActive ? "DISABLED"
        : e.LockedUntil is { } l && l > at ? "LOCKED"
        : e.PasswordHash is null ? "NO_PASSWORD"
        : e.MustChangePassword ? "TEMPORARY"
        : "ACTIVE";

    /// <summary>modSecurityScreens.UserCurrent: the line about the password under the user's fields.</summary>
    public static string PasswordState(Employees? e, DateTime at)
    {
        if (e is null || e.EmployeeID == 0)
        {
            return "بعد الحفظ عيّن كلمة المرور من زر «كلمة المرور».";
        }
        if (e.PasswordHash is null)
        {
            return "لم تُعيَّن كلمة مرور بعد، ولا يستطيع هذا المستخدم الدخول.";
        }
        if (e.LockedUntil is { } l && l > at)
        {
            return "الحساب مقفل حتى " + l.ToString("HH:mm") + " بسبب محاولات خاطئة.";
        }
        return e.MustChangePassword ? "كلمة مرور مؤقتة: سيُطلب تغييرها عند الدخول." : "كلمة المرور معيّنة.";
    }

    /// <summary>One user for his page (null for the programmer seen by anyone else).</summary>
    public async Task<Employees?> UserAsync(int viewer, int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (await AccountSecurityService.HiddenDeveloperAsync(db, viewer, employeeId))
        {
            return null;
        }
        return await db.Employees.AsNoTracking().FirstOrDefaultAsync(e => e.EmployeeID == employeeId);
    }

    /// <summary>Saves the user typed on his page: the data screen frmUsers (its required fields, sizes, the rules of
    /// modSecurity.ValidateEmployee, the unique user name, the audit trail). A user disabled here leaves every session.</summary>
    public async Task<SaveResult> SaveUserAsync(ActingUser user, Employees edited, bool isNew)
    {
        if (!isNew)
        {
            await using var db = await factory.CreateDbContextAsync();
            if (await AccountSecurityService.HiddenDeveloperAsync(db, user.EmployeeID, edited.EmployeeID))
            {
                return SaveResult.Refuse(UserMissing);
            }
        }
        return await screens.SaveAsync(ScreenSpecs.Employees, edited, isNew, user);   // a disabled user leaves his sessions there
    }

    /// <summary>Disables a user instead of deleting him (allow_delete = False: his operations keep their user), or enables
    /// him again; through the same rules as a save.</summary>
    public async Task<SaveResult> SetActiveAsync(ActingUser user, int employeeId, bool active)
    {
        var e = await UserAsync(user.EmployeeID, employeeId);
        if (e is null)
        {
            return SaveResult.Refuse(UserMissing);
        }
        e.IsActive = active;
        return await SaveUserAsync(user, e, false);
    }

    /// <summary>modSecurityScreens.SaveChangedPassword for another user (frmChangePassword with an EmployeeID): the confirmation,
    /// then USERS, then modSecurity.SetUserPassword. His sessions end and his API tokens stop working.</summary>
    public async Task<string> SetPasswordAsync(ActingUser user, int employeeId, string newPassword, string confirm, bool mustChange)
    {
        if (employeeId == user.EmployeeID)
        {
            return await security.ChangeOwnPasswordAsync(user, "", newPassword, confirm, requireOld: true);
        }
        if (newPassword != confirm)
        {
            return ConfirmMismatch;
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
        {
            return NoPasswordPermission;
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            if (await AccountSecurityService.HiddenDeveloperAsync(db, user.EmployeeID, employeeId))
            {
                return UserMissing;
            }
        }
        return await security.SetUserPasswordAsync(employeeId, newPassword, mustChange, user);
    }

    /// <summary>modSecurityScreens.UnlockUser.</summary>
    public async Task<string> UnlockAsync(ActingUser user, int employeeId)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
        {
            return NoUsersPermission;
        }
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.FirstOrDefaultAsync(x => x.EmployeeID == employeeId);
        if (e is null || await AccountSecurityService.HiddenDeveloperAsync(db, user.EmployeeID, employeeId))
        {
            return UserMissing;
        }
        e.FailedLoginCount = 0;
        e.LockedUntil = null;
        Audit.LogAction(db, user, "USER_UNLOCK", "Employees", employeeId.ToString());
        await db.SaveChangesAsync();
        return "";
    }

    // ------------------------------------------------------------------ roles (frmRoles)

    public async Task<List<RoleRow>> RolesAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var counts = await db.Employees.Where(e => e.IsActive && !e.IsDeveloper).GroupBy(e => e.RoleID)
            .Select(g => new { g.Key, N = g.Count() }).ToDictionaryAsync(x => x.Key, x => x.N);
        var roles = await db.Roles.AsNoTracking().OrderBy(r => r.RoleID).ToListAsync();
        return roles.Select(r => new RoleRow(r.RoleID, r.RoleCode, english ? r.RoleNameEn ?? r.RoleName : r.RoleName, r.Description,
                                             counts.GetValueOrDefault(r.RoleID))).ToList();
    }

    /// <summary>modSecurityScreens.RolePicked: every permission (in the interface language) and whether the role has it.</summary>
    public async Task<List<PermissionLine>> RolePermissionsAsync(int roleId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var granted = (await db.RolePermissions.AsNoTracking().Where(r => r.RoleID == roleId).Select(r => r.PermissionKey).ToListAsync()).ToHashSet();
        var all = await db.Permissions.AsNoTracking().OrderBy(p => p.SortOrder).ThenBy(p => p.PermissionKey).ToListAsync();
        return all.Select(p => new PermissionLine(p.PermissionKey, english ? p.PermissionNameEn ?? p.PermissionName : p.PermissionName,
                                                  english ? p.ModuleNameEn ?? p.ModuleName ?? "" : p.ModuleName ?? "", p.SortOrder,
                                                  granted.Contains(p.PermissionKey))).ToList();
    }

    /// <summary>modSecurityScreens.SaveRolePermissions + SaveRolePermissionSet: the action EDIT of frmRoles (a user with his own
    /// screens), USERS, the administrator role is fixed, the role exists; then the permissions are replaced in one
    /// transaction and audited ROLE_PERMISSIONS with each permission granted or taken back.</summary>
    public async Task<string> SaveRolePermissionsAsync(ActingUser user, int roleId, IEnumerable<string> keys)
    {
        if (await permissions.ActionProblemAsync(user.EmployeeID, RolesForm, ScreenAction.Edit) is { Length: > 0 } denied)
        {
            return denied;
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
        {
            return NoRolesPermission;
        }
        if (roleId == AppData.AdminRoleId)
        {
            return AdminRoleFixed;
        }
        await using var db = await factory.CreateDbContextAsync();
        var role = await db.Roles.AsNoTracking().FirstOrDefaultAsync(r => r.RoleID == roleId);
        if (role is null)
        {
            return ChooseRole;
        }
        var names = await db.Permissions.AsNoTracking().ToDictionaryAsync(p => p.PermissionKey, p => p.PermissionName);
        var want = keys.Select(k => k.Trim()).Where(names.ContainsKey).ToHashSet();
        var had = (await db.RolePermissions.Where(r => r.RoleID == roleId).Select(r => r.PermissionKey).ToListAsync()).ToHashSet();
        await using var tx = await db.Database.BeginTransactionAsync();
        db.RolePermissions.RemoveRange(await db.RolePermissions.Where(r => r.RoleID == roleId).ToListAsync());
        await db.SaveChangesAsync();
        foreach (var k in want.OrderBy(k => k, StringComparer.Ordinal))
        {
            db.RolePermissions.Add(new RolePermissions { RoleID = roleId, PermissionKey = k });
        }
        await db.SaveChangesAsync();
        var changes = names.Keys.Where(k => had.Contains(k) != want.Contains(k)).OrderBy(k => k, StringComparer.Ordinal)
            .Select(k => new AuditChange(k, names[k], Audit.ValueText(had.Contains(k)), Audit.ValueText(want.Contains(k)))).ToList();
        await Audit.WriteAsync(db, user, "ROLE_PERMISSIONS", "Roles", roleId.ToString(), role.RoleName, changes);
        await tx.CommitAsync();
        return "";
    }

    /// <summary>A new role (the web only), its permissions copied from another role when chosen; audited ADD on Roles.</summary>
    public async Task<SaveResult> CreateRoleAsync(ActingUser user, RoleInput input)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
        {
            return SaveResult.Refuse(NoRolesPermission);
        }
        string code = (input.RoleCode ?? "").Trim().ToUpperInvariant();
        string name = (input.RoleName ?? "").Trim();
        if (code.Length < 2 || code.Length > 20 || !code.All(c => c is >= 'A' and <= 'Z' or >= '0' and <= '9' or '_'))
        {
            return SaveResult.Refuse(RoleCodeRule, "RoleCode");
        }
        if (name.Length == 0)
        {
            return SaveResult.Refuse(RoleNameNeeded, "RoleName");
        }
        await using var db = await factory.CreateDbContextAsync();
        if (await db.Roles.AnyAsync(r => r.RoleCode == code))
        {
            return SaveResult.Refuse(RoleCodeUsed, "RoleCode");
        }
        if (await db.Roles.AnyAsync(r => r.RoleName == name))
        {
            return SaveResult.Refuse(RoleNameUsed, "RoleName");
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        int id = (await db.Roles.MaxAsync(r => (int?)r.RoleID) ?? 0) + 1;
        var role = new Roles
        {
            RoleID = id, RoleCode = code, RoleName = name, RoleNameEn = string.IsNullOrWhiteSpace(input.RoleNameEn) ? null : input.RoleNameEn.Trim(),
            Description = string.IsNullOrWhiteSpace(input.Description) ? null : input.Description.Trim(),
        };
        db.Roles.Add(role);
        await db.SaveChangesAsync();
        if (input.CopyFromRoleID > 0)
        {
            var keys = await db.RolePermissions.Where(r => r.RoleID == input.CopyFromRoleID).Select(r => r.PermissionKey).ToListAsync();
            db.RolePermissions.AddRange(keys.Select(k => new RolePermissions { RoleID = id, PermissionKey = k }));
            await db.SaveChangesAsync();
        }
        var changes = new List<AuditChange>
        {
            new("RoleCode", "رمز الدور", "", code), new("RoleName", "اسم الدور", "", name),
        };
        await Audit.WriteAsync(db, user, "ADD", "Roles", id.ToString(), name, changes);
        await tx.CommitAsync();
        return new SaveResult(SaveStatus.Saved, "تم الحفظ", "", id);
    }

    // ------------------------------------------------------------------ the screens of a user (frmUserScreens)

    /// <summary>Does the user set his screens one by one (Employees.CustomScreens, never an administrator nor the programmer)?</summary>
    public async Task<bool> UsesCustomScreensAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await db.Employees.AnyAsync(e => e.EmployeeID == employeeId && e.IsActive && !e.IsDeveloper &&
                                                e.RoleID != AppData.AdminRoleId && e.CustomScreens);
    }

    /// <summary>modSecurityScreens.FillUserScreens: every screen with what the user may do there: his own rows (UserScreens) or
    /// what his role gives (the role permission of the screen, and every action of a screen it opens).</summary>
    public async Task<List<ScreenLine>> UserScreensAsync(int employeeId, bool fromRole, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        int roleId = await db.Employees.Where(e => e.EmployeeID == employeeId).Select(e => e.RoleID).FirstOrDefaultAsync();
        var all = await db.Screens.AsNoTracking().OrderBy(s => s.SortOrder).ToListAsync();
        var own = fromRole ? [] : await db.UserScreens.AsNoTracking().Where(u => u.EmployeeID == employeeId).ToDictionaryAsync(u => u.ScreenName);
        var keys = (await db.RolePermissions.Where(r => r.RoleID == roleId).Select(r => r.PermissionKey).ToListAsync()).ToHashSet();
        var lines = new List<ScreenLine>();
        foreach (var s in all)
        {
            bool open, add, edit, del;
            if (!fromRole)
            {
                own.TryGetValue(s.ScreenName, out var u);
                open = u?.CanOpen ?? false;
                add = (u?.CanAdd ?? false) && s.HasAdd;
                edit = (u?.CanEdit ?? false) && s.HasEdit;
                del = (u?.CanDelete ?? false) && s.HasDelete;
            }
            else
            {
                open = roleId == AppData.AdminRoleId || s.PermissionKey is null || keys.Contains(s.PermissionKey);
                add = open && s.HasAdd;
                edit = open && s.HasEdit;
                del = open && s.HasDelete;
            }
            lines.Add(new ScreenLine(s.ScreenName, english ? s.ScreenTitleEn ?? s.ScreenTitle : s.ScreenTitle,
                                     english ? s.ModuleNameEn ?? s.ModuleName ?? "" : s.ModuleName ?? "", s.SortOrder,
                                     s.HasAdd, s.HasEdit, s.HasDelete, open, add, edit, del));
        }
        return lines;
    }

    /// <summary>What is saved of a line (SaveUserScreensFor): an action only on an open screen that has it.</summary>
    public static ScreenLine Normalize(ScreenLine l) =>
        l with
        {
            CanAdd = l.CanOpen && l.CanAdd && l.HasAdd,
            CanEdit = l.CanOpen && l.CanEdit && l.HasEdit,
            CanDelete = l.CanOpen && l.CanDelete && l.HasDelete,
        };

    /// <summary>modSecurityScreens.UserScreenLineChanged: a change of one box on the grid. Closing the screen takes its actions
    /// away; an action the screen lacks stays off (message); an action opens the screen.</summary>
    public static (ScreenLine Line, string Message) Change(ScreenLine l, string field, bool value)
    {
        if (field == "CanOpen")
        {
            return (value ? l with { CanOpen = true } : l with { CanOpen = false, CanAdd = false, CanEdit = false, CanDelete = false }, "");
        }
        bool has = field switch { "CanAdd" => l.HasAdd, "CanEdit" => l.HasEdit, _ => l.HasDelete };
        if (value && !has)
        {
            return (l, "هذا الإجراء غير موجود في شاشة «" + l.ScreenTitle + "».");
        }
        var n = field switch
        {
            "CanAdd" => l with { CanAdd = value },
            "CanEdit" => l with { CanEdit = value },
            _ => l with { CanDelete = value },
        };
        return (value ? n with { CanOpen = true } : n, "");
    }

    /// <summary>modSecurityScreens.SaveUserScreens + SaveUserScreensFor: the action EDIT of frmUserScreens, USERS, a user that
    /// exists (not the programmer), not an administrator, not oneself, one screen at least; then one transaction (his rows,
    /// Employees.CustomScreens), audited USER_SCREENS with each screen changed.</summary>
    public async Task<string> SaveUserScreensAsync(ActingUser user, int employeeId, bool custom, IReadOnlyList<ScreenLine> lines)
    {
        if (await permissions.ActionProblemAsync(user.EmployeeID, UserScreensForm, ScreenAction.Edit) is { Length: > 0 } denied)
        {
            return denied;
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
        {
            return NoUsersPermission;
        }
        await using var db = await factory.CreateDbContextAsync();
        var target = await db.Employees.FirstOrDefaultAsync(e => e.EmployeeID == employeeId && !e.IsDeveloper);
        if (target is null)
        {
            return ChooseUser;
        }
        if (target.RoleID == AppData.AdminRoleId)
        {
            return AdminAllScreens;
        }
        if (employeeId == user.EmployeeID)
        {
            return NotOwnPermissions;
        }
        var screensOf = await db.Screens.AsNoTracking().ToDictionaryAsync(s => s.ScreenName);
        var wanted = lines.Where(l => screensOf.ContainsKey(l.ScreenName)).Select(l =>
        {
            var s = screensOf[l.ScreenName];                           // what the screen has: the table, never the client
            return Normalize(l with { HasAdd = s.HasAdd, HasEdit = s.HasEdit, HasDelete = s.HasDelete });
        }).ToDictionary(l => l.ScreenName);
        if (custom && !wanted.Values.Any(l => l.CanOpen))
        {
            return OneScreenAtLeast;
        }
        var before = await db.UserScreens.Where(u => u.EmployeeID == employeeId).ToListAsync();
        bool wasCustom = target.CustomScreens;
        await using var tx = await db.Database.BeginTransactionAsync();
        db.UserScreens.RemoveRange(before);
        await db.SaveChangesAsync();
        if (custom)
        {
            foreach (var l in wanted.Values.OrderBy(l => l.SortOrder))
            {
                db.UserScreens.Add(new UserScreens
                {
                    EmployeeID = employeeId, ScreenName = l.ScreenName, CanOpen = l.CanOpen, CanAdd = l.CanOpen && l.CanAdd,
                    CanEdit = l.CanOpen && l.CanEdit, CanDelete = l.CanOpen && l.CanDelete,
                });
            }
        }
        target.CustomScreens = custom;
        await db.SaveChangesAsync();
        var changes = new List<AuditChange>();
        if (wasCustom != custom)
        {
            changes.Add(new AuditChange("CustomScreens", "صلاحيات شاشات خاصة", Audit.ValueText(wasCustom), Audit.ValueText(custom)));
        }
        var old = before.ToDictionary(u => u.ScreenName);
        foreach (var s in screensOf.Values.OrderBy(s => s.SortOrder))
        {
            string a = old.TryGetValue(s.ScreenName, out var o) ? Rights(o.CanOpen, o.CanAdd, o.CanEdit, o.CanDelete) : "";
            string b = custom && wanted.TryGetValue(s.ScreenName, out var w) ? Rights(w.CanOpen, w.CanAdd, w.CanEdit, w.CanDelete) : "";
            if (a != b)
            {
                changes.Add(new AuditChange(s.ScreenName, s.ScreenTitle, a, b));
            }
        }
        await Audit.WriteAsync(db, user, "USER_SCREENS", "Employees", employeeId.ToString(), target.EmployeeName, changes);
        await tx.CommitAsync();
        return "";
    }

    /// <summary>The rights of a screen in the audit trail: فتح، إضافة، تعديل، حذف (empty = closed).</summary>
    public static string Rights(bool open, bool add, bool edit, bool del) =>
        !open ? "" : string.Join("، ", new[] { "فتح", add ? "إضافة" : "", edit ? "تعديل" : "", del ? "حذف" : "" }.Where(x => x.Length > 0));

    // ------------------------------------------------------------------ the preview of the menu

    /// <summary>The side menu a user would see (docs/89 5): with his role and screens as saved (lines null) or with the
    /// grid typed on frmUserScreens before it is saved (custom + lines); roleKeys = the permissions of a role typed on
    /// frmRoles before it is saved (null = as saved). modSecurity.CanOpenScreen decides each link.</summary>
    public async Task<IReadOnlyList<NavSection>> PreviewMenuAsync(int employeeId, bool? custom = null, IReadOnlyList<ScreenLine>? lines = null,
                                                                  int? roleId = null, IReadOnlySet<string>? roleKeys = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.AsNoTracking().FirstOrDefaultAsync(x => x.EmployeeID == employeeId && x.IsActive);
        if (e is null && roleId is null)
        {
            return [];
        }
        bool developer = e?.IsDeveloper ?? false;
        int role = roleId ?? e!.RoleID;
        var keys = roleKeys ?? (await db.RolePermissions.Where(r => r.RoleID == role).Select(r => r.PermissionKey).ToListAsync()).ToHashSet();
        bool usesCustom = (custom ?? e?.CustomScreens ?? false) && !developer && role != AppData.AdminRoleId;
        var open = lines is not null
            ? lines.Where(l => l.CanOpen).Select(l => l.ScreenName).ToHashSet()
            : (await db.UserScreens.Where(u => u.EmployeeID == employeeId && u.CanOpen).Select(u => u.ScreenName).ToListAsync()).ToHashSet();
        var known = (await db.Screens.Select(s => s.ScreenName).ToListAsync()).ToHashSet();
        var screenKeys = (await db.Screens.Where(s => s.PermissionKey != null).Select(s => s.PermissionKey!).Distinct().ToListAsync()).ToHashSet();
        var keyScreens = await db.Screens.Where(s => s.PermissionKey != null).Select(s => new { s.ScreenName, s.PermissionKey }).ToListAsync();
        bool Has(string key) =>
            developer || (usesCustom && screenKeys.Contains(key)
                ? keyScreens.Any(s => s.PermissionKey == key && open.Contains(s.ScreenName))     // modCommon.HasPermission
                : keys.Contains(key));
        bool CanOpen(string form)
        {
            if (developer)
            {
                return true;
            }
            if (known.Contains(form) && usesCustom)
            {
                return open.Contains(form);
            }
            return !AppData.ScreenPermissions.TryGetValue(form, out var key) || Has(key);
        }
        return await NavTree.FilterAsync(form => Task.FromResult(CanOpen(form)));
    }

    // ------------------------------------------------------------------ helpers

    private static Task<bool> IsDeveloperAsync(RetailDbContext db, int employeeId) =>
        db.Employees.AnyAsync(e => e.EmployeeID == employeeId && e.IsDeveloper && e.IsActive);
}
