using System.Security.Claims;
using RetailStore.Data.Services;

namespace RetailStore.UI.Services;

/// <summary>The claims of the signed-in user (set at login, RetailStore.Web).</summary>
public static class UserInfo
{
    public const string EmployeeIdClaim = ClaimTypes.NameIdentifier;
    public const string ComputerClaim = "computer";
    public const string MustChangeClaim = "must_change_password";
    /// <summary>The key of the session (UserSessions, docs/92) of the cookie or the API token.</summary>
    public const string SessionClaim = "sid";

    public static int EmployeeId(ClaimsPrincipal? user) =>
        int.TryParse(user?.FindFirst(EmployeeIdClaim)?.Value, out int id) ? id : 0;

    public static string Name(ClaimsPrincipal? user) => user?.Identity?.Name ?? "";

    public static bool MustChangePassword(ClaimsPrincipal? user) => user?.FindFirst(MustChangeClaim)?.Value == "1";

    public static string? SessionKey(ClaimsPrincipal? user) => user?.FindFirst(SessionClaim)?.Value;

    public static ActingUser Acting(ClaimsPrincipal? user) =>
        new(EmployeeId(user), user?.FindFirst(ComputerClaim)?.Value ?? "WEB");
}
