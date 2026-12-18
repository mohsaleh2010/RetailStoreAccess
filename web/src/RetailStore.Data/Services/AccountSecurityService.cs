using System.Security.Cryptography;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain;
using RetailStore.Domain.Security;

namespace RetailStore.Data.Services;

/// <summary>Encrypts a secret kept in the database (the TOTP secret of two-step verification): the web protects it with its
/// Data Protection keys (App_Data/keys), so a copy of the database alone does not give the codes.</summary>
public interface ISecretProtector
{
    string Protect(string plain);

    /// <summary>The secret, or null when it cannot be read (other keys).</summary>
    string? Unprotect(string protectedText);
}

/// <summary>An open session of a user (UserSessions): who, from where, since when, the last activity.</summary>
public sealed record SessionRow(int SessionID, int EmployeeID, string EmployeeName, string Channel, string Computer, string Agent,
                                DateTime CreatedAt, DateTime? LastSeenAt, DateTime? ExpiresAt, bool Current);

/// <summary>A login of the user (AuditLog LOGIN / LOGIN_FAILED / LOGOUT / TWO_FACTOR_FAILED).</summary>
public sealed record LoginRow(DateTime When, string Action, bool Ok, string Computer, string Details);

/// <summary>The start of two-step verification: the secret (shown in groups and as a QR code) before the first code confirms it.</summary>
public sealed record TwoFactorSetup(string Secret, string Grouped, string Uri);

/// <summary>The account security of the web (docs/92, docs/89 4.7 item 10): the sessions of each user (web and API) and their
/// end, two-step verification (TOTP with one-time recovery codes; required for an administrator on the web) and the login
/// history read from AuditLog.</summary>
public sealed class AccountSecurityService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions, ISecretProtector protector)
{
    public const string Issuer = "RetailStore";
    /// <summary>LastSeenAt is written at most once a minute (every request of the API would otherwise write a row).</summary>
    public static readonly TimeSpan TouchEvery = TimeSpan.FromMinutes(1);

    public const string NotSignedIn = "سجّل الدخول أولًا.";
    public const string WrongCode = "رمز التحقق غير صحيح. اكتب الرمز الظاهر الآن في تطبيق المصادقة أو رمز استرداد.";
    public const string CodeNeeded = "اكتب رمز التحقق من تطبيق المصادقة.";
    public const string AlreadyOn = "التحقق بخطوتين مفعّل لهذا الحساب.";
    public const string NotOn = "التحقق بخطوتين غير مفعّل لهذا الحساب.";
    public const string SetupFirst = "ابدأ التفعيل أولًا ثم اكتب الرمز الظاهر في التطبيق.";
    public const string AdminMustKeep = "التحقق بخطوتين إلزامي لمدير النظام ولا يمكن إيقافه.";
    public const string WrongPassword = "كلمة المرور الحالية غير صحيحة.";
    public const string NoUsersPermission = "لا تملك صلاحية إدارة المستخدمين.";
    public const string SessionGone = "الجلسة غير موجودة أو انتهت.";
    public const string UserMissing = "المستخدم غير موجود.";

    // ------------------------------------------------------------------ sessions

    /// <summary>A new session at login (channel WEB or API): its key goes into the cookie or the token.</summary>
    public async Task<string> StartSessionAsync(int employeeId, string channel, string computer, string? agent, DateTime? expires,
                                                DateTime? now = null)
    {
        DateTime at = now ?? DateTime.Now;
        string key = Convert.ToHexString(RandomNumberGenerator.GetBytes(16));
        await using var db = await factory.CreateDbContextAsync();
        db.UserSessions.Add(new UserSessions
        {
            EmployeeID = employeeId, SessionKey = key, Channel = channel == "API" ? "API" : "WEB", ComputerName = Left(computer, 50),
            UserAgent = string.IsNullOrEmpty(agent) ? null : Left(agent, 255), CreatedAt = at, LastSeenAt = at, ExpiresAt = expires,
        });
        await db.SaveChangesAsync();
        return key;
    }

    /// <summary>Is the session still open (not ended, not expired, its user active)? Its activity is noted (once a minute).
    /// Every request of the web (the cookie) and of the API (the token) asks.</summary>
    public async Task<bool> SessionAliveAsync(int employeeId, string? key, DateTime? now = null)
    {
        if (string.IsNullOrEmpty(key) || employeeId <= 0)
        {
            return false;
        }
        DateTime at = now ?? DateTime.Now;
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.UserSessions.FirstOrDefaultAsync(x => x.SessionKey == key);
        if (s is null || s.EmployeeID != employeeId || s.EndedAt is not null || (s.ExpiresAt is { } exp && exp <= at))
        {
            return false;
        }
        if (!await db.Employees.AnyAsync(e => e.EmployeeID == employeeId && e.IsActive))
        {
            return false;
        }
        if (s.LastSeenAt is null || at - s.LastSeenAt.Value >= TouchEvery)
        {
            s.LastSeenAt = at;
            await db.SaveChangesAsync();
        }
        return true;
    }

    /// <summary>The open sessions of a user (0 = every user: the administrator's list), newest activity first. Current = the
    /// session of this request.</summary>
    public async Task<List<SessionRow>> SessionsAsync(int employeeId, string? currentKey, DateTime? now = null)
    {
        DateTime at = now ?? DateTime.Now;
        await using var db = await factory.CreateDbContextAsync();
        var rows = await (from s in db.UserSessions.AsNoTracking()
                          join e in db.Employees on s.EmployeeID equals e.EmployeeID
                          where s.EndedAt == null && (s.ExpiresAt == null || s.ExpiresAt > at) && (employeeId == 0 || s.EmployeeID == employeeId)
                          orderby s.LastSeenAt descending, s.SessionID descending
                          select new { s, e.EmployeeName, e.IsDeveloper }).Take(500).ToListAsync();
        return rows.Select(x => new SessionRow(x.s.SessionID, x.s.EmployeeID, x.EmployeeName, x.s.Channel, x.s.ComputerName ?? "",
                                               x.s.UserAgent ?? "", x.s.CreatedAt ?? at, x.s.LastSeenAt, x.s.ExpiresAt,
                                               x.s.SessionKey == currentKey)).ToList();
    }

    /// <summary>Ends a session: its owner (his own sessions) or a user with USERS (any session, the programmer's aside).
    /// "" on success.</summary>
    public async Task<string> EndSessionAsync(ActingUser user, int sessionId, string reason = "USER")
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = await db.UserSessions.FirstOrDefaultAsync(x => x.SessionID == sessionId && x.EndedAt == null);
        if (s is null)
        {
            return SessionGone;
        }
        if (s.EmployeeID != user.EmployeeID)
        {
            if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
            {
                return NoUsersPermission;
            }
            if (await HiddenDeveloperAsync(db, user.EmployeeID, s.EmployeeID))
            {
                return SessionGone;
            }
            reason = "ADMIN";
        }
        s.EndedAt = DateTime.Now;
        s.EndedByID = user.EmployeeID;
        s.EndReason = reason;
        Audit.LogAction(db, user, "SESSION_END", "Employees", s.EmployeeID.ToString(), s.Channel + " " + (s.ComputerName ?? ""));
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>Ends the sessions of a user (a new password, a disabled account, "end my other sessions"), but keepKey.</summary>
    public async Task<int> EndAllAsync(int employeeId, int endedBy, string reason, string? keepKey = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await EndAllAsync(db, employeeId, endedBy, reason, keepKey);
    }

    internal static async Task<int> EndAllAsync(RetailDbContext db, int employeeId, int endedBy, string reason, string? keepKey = null)
    {
        var open = await db.UserSessions.Where(s => s.EmployeeID == employeeId && s.EndedAt == null && s.SessionKey != keepKey).ToListAsync();
        DateTime at = DateTime.Now;
        foreach (var s in open)
        {
            s.EndedAt = at;
            s.EndedByID = endedBy;
            s.EndReason = reason;
        }
        await db.SaveChangesAsync();
        return open.Count;
    }

    /// <summary>The logout of the web: its session ends (audit LOGOUT, as modSecurityScreens.LogoutUser).</summary>
    public async Task LogoutAsync(ActingUser user, string? key)
    {
        await using var db = await factory.CreateDbContextAsync();
        var s = string.IsNullOrEmpty(key) ? null : await db.UserSessions.FirstOrDefaultAsync(x => x.SessionKey == key && x.EndedAt == null);
        if (s is not null)
        {
            s.EndedAt = DateTime.Now;
            s.EndedByID = user.EmployeeID;
            s.EndReason = "LOGOUT";
        }
        if (user.EmployeeID > 0)
        {
            Audit.LogAction(db, user, "LOGOUT", "Employees", user.EmployeeID.ToString());
        }
        await db.SaveChangesAsync();
    }

    // ------------------------------------------------------------------ login history

    /// <summary>The logins of a user from the audit trail (newest first): LOGIN, LOGIN_FAILED, TWO_FACTOR_FAILED, LOGOUT.</summary>
    public async Task<List<LoginRow>> LoginHistoryAsync(int employeeId, int take = 50)
    {
        string id = employeeId.ToString();
        string[] actions = ["LOGIN", "LOGIN_FAILED", "TWO_FACTOR_FAILED", "LOGOUT"];
        await using var db = await factory.CreateDbContextAsync();
        var rows = await db.AuditLog.AsNoTracking()
            .Where(a => actions.Contains(a.ActionType) && a.ObjectName == "Employees" && a.RecordID == id)
            .OrderByDescending(a => a.LogDate).ThenByDescending(a => a.LogID).Take(take).ToListAsync();
        return rows.Select(a => new LoginRow(a.LogDate, a.ActionType ?? "", a.ActionType is "LOGIN" or "LOGOUT", a.ComputerName ?? "",
                                             a.Details ?? "")).ToList();
    }

    // ------------------------------------------------------------------ two-step verification

    /// <summary>Is two-step verification on for the user; Required = an administrator (it cannot be turned off and the web
    /// asks him to turn it on at his first login).</summary>
    public async Task<(bool Enabled, bool Required, int RecoveryLeft)> TwoFactorStateAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.AsNoTracking().FirstOrDefaultAsync(x => x.EmployeeID == employeeId);
        if (e is null)
        {
            return (false, false, 0);
        }
        return (e.TwoFactorEnabled, e.RoleID == AppData.AdminRoleId && !e.IsDeveloper, RecoveryCodes.Left(e.RecoveryCodes));
    }

    /// <summary>A new secret for the user (kept encrypted, not yet on): the app reads it from the QR code, then the first
    /// code typed turns it on (EnableAsync).</summary>
    public async Task<(string Message, TwoFactorSetup? Setup)> BeginSetupAsync(int employeeId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.FirstOrDefaultAsync(x => x.EmployeeID == employeeId && x.IsActive);
        if (e is null)
        {
            return (NotSignedIn, null);
        }
        if (e.TwoFactorEnabled)
        {
            return (AlreadyOn, null);
        }
        string secret = Totp.NewSecret();
        e.TwoFactorSecret = protector.Protect(secret);
        e.TwoFactorLastStep = 0;
        await db.SaveChangesAsync();
        return ("", new TwoFactorSetup(secret, Totp.Grouped(secret), Totp.ProvisioningUri(Issuer, e.Username, secret)));
    }

    /// <summary>The first code turns two-step verification on; the ten recovery codes are returned once (only their digests
    /// are kept).</summary>
    public async Task<(string Message, List<string> RecoveryCodes)> EnableAsync(ActingUser user, string? code, DateTimeOffset? now = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.FirstOrDefaultAsync(x => x.EmployeeID == user.EmployeeID && x.IsActive);
        if (e is null)
        {
            return (NotSignedIn, []);
        }
        if (e.TwoFactorEnabled)
        {
            return (AlreadyOn, []);
        }
        string? secret = e.TwoFactorSecret is null ? null : protector.Unprotect(e.TwoFactorSecret);
        if (secret is null)
        {
            return (SetupFirst, []);
        }
        long step = Totp.Verify(secret, code, now ?? DateTimeOffset.Now, e.TwoFactorLastStep ?? 0);
        if (step < 0)
        {
            return (WrongCode, []);
        }
        var codes = RecoveryCodes.New();
        e.TwoFactorEnabled = true;
        e.TwoFactorLastStep = (int)step;
        e.RecoveryCodes = RecoveryCodes.Store(codes);
        Audit.LogAction(db, user, "TWO_FACTOR_ON", "Employees", e.EmployeeID.ToString());
        await db.SaveChangesAsync();
        return ("", codes);
    }

    /// <summary>New recovery codes (the old ones stop working): with a code of the app.</summary>
    public async Task<(string Message, List<string> RecoveryCodes)> NewRecoveryCodesAsync(ActingUser user, string? code, DateTimeOffset? now = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.FirstOrDefaultAsync(x => x.EmployeeID == user.EmployeeID && x.IsActive);
        if (e is null || !e.TwoFactorEnabled)
        {
            return (e is null ? NotSignedIn : NotOn, []);
        }
        if (!CheckCode(e, code, now ?? DateTimeOffset.Now, allowRecovery: false))
        {
            return (WrongCode, []);
        }
        var codes = RecoveryCodes.New();
        e.RecoveryCodes = RecoveryCodes.Store(codes);
        Audit.LogAction(db, user, "TWO_FACTOR_CODES", "Employees", e.EmployeeID.ToString());
        await db.SaveChangesAsync();
        return ("", codes);
    }

    /// <summary>The user turns it off himself: his password and a code (an administrator cannot).</summary>
    public async Task<string> DisableAsync(ActingUser user, string password, string? code, DateTimeOffset? now = null)
    {
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.FirstOrDefaultAsync(x => x.EmployeeID == user.EmployeeID && x.IsActive);
        if (e is null)
        {
            return NotSignedIn;
        }
        if (!e.TwoFactorEnabled)
        {
            return NotOn;
        }
        if (e.RoleID == AppData.AdminRoleId && !e.IsDeveloper)
        {
            return AdminMustKeep;
        }
        if (e.PasswordHash is null || !PasswordHasher.Matches(password, e.PasswordSalt ?? "", e.PasswordHash))
        {
            return WrongPassword;
        }
        if (!CheckCode(e, code, now ?? DateTimeOffset.Now, allowRecovery: true))
        {
            return WrongCode;
        }
        Clear(e);
        Audit.LogAction(db, user, "TWO_FACTOR_OFF", "Employees", e.EmployeeID.ToString());
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>A user with USERS resets the verification of another user who lost his phone and his codes: it is set up again
    /// at his next login (an administrator) or when he chooses. His sessions end.</summary>
    public async Task<string> ResetAsync(ActingUser user, int employeeId)
    {
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "USERS"))
        {
            return NoUsersPermission;
        }
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.FirstOrDefaultAsync(x => x.EmployeeID == employeeId);
        if (e is null || await HiddenDeveloperAsync(db, user.EmployeeID, employeeId))
        {
            return UserMissing;
        }
        if (!e.TwoFactorEnabled && e.TwoFactorSecret is null)
        {
            return NotOn;
        }
        Clear(e);
        Audit.LogAction(db, user, "TWO_FACTOR_RESET", "Employees", e.EmployeeID.ToString());
        await db.SaveChangesAsync();
        await EndAllAsync(db, employeeId, user.EmployeeID, "2FA_RESET");
        return "";
    }

    /// <summary>The second step of a login: a code of the app or a recovery code (used once). "" when right; a wrong code is
    /// audited TWO_FACTOR_FAILED and counts like a wrong password (the account locks after AppData.MaxFailedLogins).</summary>
    public async Task<string> VerifyLoginAsync(int employeeId, string? code, string computer, DateTimeOffset? now = null)
    {
        DateTimeOffset at = now ?? DateTimeOffset.Now;
        await using var db = await factory.CreateDbContextAsync();
        var e = await db.Employees.FirstOrDefaultAsync(x => x.EmployeeID == employeeId && x.IsActive);
        if (e is null)
        {
            return NotSignedIn;
        }
        if (!e.TwoFactorEnabled)
        {
            return "";
        }
        if (e.LockedUntil is { } locked && locked > at.LocalDateTime)
        {
            return "الحساب مقفل مؤقتًا بسبب محاولات دخول خاطئة حتى الساعة " + locked.ToString("HH:mm") + ".";
        }
        if (string.IsNullOrWhiteSpace(code))
        {
            return CodeNeeded;
        }
        var acting = new ActingUser(0, computer);
        if (!CheckCode(e, code, at, allowRecovery: true))
        {
            e.FailedLoginCount++;
            string message = WrongCode;
            if (AppData.MaxFailedLogins - e.FailedLoginCount <= 0)
            {
                e.LockedUntil = at.LocalDateTime.AddMinutes(AppData.LockMinutes);
                e.FailedLoginCount = 0;
                message = "رمز التحقق غير صحيح. تم قفل الحساب " + AppData.LockMinutes + " دقيقة.";
            }
            Audit.LogAction(db, acting, "TWO_FACTOR_FAILED", "Employees", e.EmployeeID.ToString());
            await db.SaveChangesAsync();
            return message;
        }
        e.FailedLoginCount = 0;
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>A code of the app (not used before) or, when allowed, a recovery code (then taken off the list).</summary>
    private bool CheckCode(Employees e, string? code, DateTimeOffset at, bool allowRecovery)
    {
        string? secret = e.TwoFactorSecret is null ? null : protector.Unprotect(e.TwoFactorSecret);
        if (secret is not null)
        {
            long step = Totp.Verify(secret, code, at, e.TwoFactorLastStep ?? 0);
            if (step >= 0)
            {
                e.TwoFactorLastStep = (int)step;
                return true;
            }
        }
        if (allowRecovery && RecoveryCodes.Use(e.RecoveryCodes, code) is { } left)
        {
            e.RecoveryCodes = left;
            return true;
        }
        return false;
    }

    private static void Clear(Employees e)
    {
        e.TwoFactorEnabled = false;
        e.TwoFactorSecret = null;
        e.RecoveryCodes = null;
        e.TwoFactorLastStep = 0;
    }

    /// <summary>The programmer stays hidden from every other user (modForms: Employees WHERE IsDeveloper = 0).</summary>
    internal static async Task<bool> HiddenDeveloperAsync(RetailDbContext db, int viewer, int employeeId) =>
        await db.Employees.AnyAsync(x => x.EmployeeID == employeeId && x.IsDeveloper) &&
        !await db.Employees.AnyAsync(x => x.EmployeeID == viewer && x.IsDeveloper);

    private static string Left(string s, int n) => s.Length <= n ? s : s[..n];
}
