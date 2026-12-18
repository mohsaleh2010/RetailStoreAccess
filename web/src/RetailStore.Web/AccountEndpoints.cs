using System.Security.Claims;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.DataProtection;
using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web;

/// <summary>The cookie of a signed-in user, the logout and the language switch.</summary>
public static class AccountEndpoints
{
    /// <summary>The cookie of a signed-in user; sessionKey = his session (UserSessions, docs/92), a new one when empty.</summary>
    public static async Task SignInAsync(HttpContext http, int employeeId, string name, string computer, bool mustChange,
                                         string? sessionKey = null)
    {
        if (string.IsNullOrEmpty(sessionKey))
        {
            var sessions = http.RequestServices.GetRequiredService<AccountSecurityService>();
            sessionKey = await sessions.StartSessionAsync(employeeId, "WEB", computer, http.Request.Headers.UserAgent.ToString(), null);
        }
        var claims = new List<Claim>
        {
            new(UserInfo.EmployeeIdClaim, employeeId.ToString()),
            new(ClaimTypes.Name, name),
            new(UserInfo.ComputerClaim, computer),
            new(UserInfo.SessionClaim, sessionKey),
        };
        if (mustChange)
        {
            claims.Add(new Claim(UserInfo.MustChangeClaim, "1"));
        }
        var identity = new ClaimsIdentity(claims, CookieAuthenticationDefaults.AuthenticationScheme);
        await http.SignInAsync(CookieAuthenticationDefaults.AuthenticationScheme, new ClaimsPrincipal(identity));
    }

    /// <summary>The cookie between the password and the code of a user with two-step verification (docs/92): who, his name,
    /// "must change" and the computer, encrypted and valid five minutes. Never a sign-in by itself.</summary>
    public const string PendingCookie = "RetailStore.TwoFactor";
    public static readonly TimeSpan PendingLifetime = TimeSpan.FromMinutes(5);

    private static ITimeLimitedDataProtector PendingProtector(HttpContext http) =>
        http.RequestServices.GetRequiredService<IDataProtectionProvider>()
            .CreateProtector("RetailStore.TwoFactor.Login.v1").ToTimeLimitedDataProtector();

    public static void SetPendingLogin(HttpContext http, LoginResult r, string computer)
    {
        string payload = string.Join('\n', r.EmployeeID, r.MustChangePassword ? "1" : "0", computer, r.EmployeeName);
        http.Response.Cookies.Append(PendingCookie, PendingProtector(http).Protect(payload, PendingLifetime),
            new CookieOptions { HttpOnly = true, IsEssential = true, SameSite = SameSiteMode.Strict, Secure = http.Request.IsHttps,
                                MaxAge = PendingLifetime, Path = "/account" });
    }

    /// <summary>The waiting login of this browser, or null (none, changed or older than five minutes).</summary>
    public static (int EmployeeID, bool MustChange, string Computer, string Name)? PendingLogin(HttpContext http)
    {
        if (!http.Request.Cookies.TryGetValue(PendingCookie, out string? value) || string.IsNullOrEmpty(value))
        {
            return null;
        }
        try
        {
            var parts = PendingProtector(http).Unprotect(value).Split('\n', 4);
            return parts.Length == 4 && int.TryParse(parts[0], out int id) && id > 0
                ? (id, parts[1] == "1", parts[2], parts[3]) : null;
        }
        catch (System.Security.Cryptography.CryptographicException)
        {
            return null;
        }
    }

    public static void ClearPendingLogin(HttpContext http) =>
        http.Response.Cookies.Delete(PendingCookie, new CookieOptions { Path = "/account" });

    /// <summary>The cookie stays valid only while its session (UserSessions) is open: ended by the user, by an administrator,
    /// by a new password or a disabled account, it signs the browser out at its next request.</summary>
    public static async Task ValidateSessionAsync(CookieValidatePrincipalContext context)
    {
        var sessions = context.HttpContext.RequestServices.GetRequiredService<AccountSecurityService>();
        var user = context.Principal;
        if (!await sessions.SessionAliveAsync(UserInfo.EmployeeId(user), UserInfo.SessionKey(user)))
        {
            context.RejectPrincipal();
            await context.HttpContext.SignOutAsync(CookieAuthenticationDefaults.AuthenticationScheme);
        }
    }

    /// <summary>AuditLog.ComputerName of a web operation: "WEB " + the address of the browser.</summary>
    public static string ComputerOf(HttpContext http)
    {
        string computer = "WEB " + (http.Connection.RemoteIpAddress?.ToString() ?? "");
        return computer.Length <= 50 ? computer : computer[..50];
    }

    /// <summary>Only a local path: never send the user to another site after the login.</summary>
    public static string SafeReturn(string? returnUrl) =>
        !string.IsNullOrEmpty(returnUrl) && returnUrl.StartsWith('/') && !returnUrl.StartsWith("//") && !returnUrl.StartsWith("/\\")
            ? returnUrl : "/";

    public static void MapAccountEndpoints(this WebApplication app)
    {
        app.MapPost("/account/logout", async (HttpContext http, AccountSecurityService sessions) =>
        {
            await sessions.LogoutAsync(UserInfo.Acting(http.User), UserInfo.SessionKey(http.User));   // the session ends, LOGOUT
            await http.SignOutAsync(CookieAuthenticationDefaults.AuthenticationScheme);
            return Results.LocalRedirect("~/account/login");
        });
        app.MapGet("/lang/{code}", (string code, string? returnUrl, HttpContext http) =>
        {
            http.Response.Cookies.Append(UiLanguage.CookieName, code == "en" ? "en" : "ar",
                new CookieOptions { Expires = DateTimeOffset.Now.AddYears(1), IsEssential = true, HttpOnly = true, SameSite = SameSiteMode.Lax });
            return Results.LocalRedirect("~" + SafeReturn(returnUrl));
        });
    }
}
