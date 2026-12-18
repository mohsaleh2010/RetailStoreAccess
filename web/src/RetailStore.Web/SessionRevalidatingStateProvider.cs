using System.Security.Claims;
using Microsoft.AspNetCore.Components.Authorization;
using Microsoft.AspNetCore.Components.Server;
using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web;

/// <summary>An open page keeps its user only while his session is open (docs/92): every minute it asks UserSessions,
/// so a session ended by an administrator, a new password or a disabled account stops the page too.</summary>
public sealed class SessionRevalidatingStateProvider(ILoggerFactory loggerFactory, IServiceScopeFactory scopes)
    : RevalidatingServerAuthenticationStateProvider(loggerFactory)
{
    protected override TimeSpan RevalidationInterval => AccountSecurityService.TouchEvery;

    protected override async Task<bool> ValidateAuthenticationStateAsync(AuthenticationState state, CancellationToken cancellationToken)
    {
        ClaimsPrincipal user = state.User;
        if (user.Identity?.IsAuthenticated != true)
        {
            return true;
        }
        await using var scope = scopes.CreateAsyncScope();
        var sessions = scope.ServiceProvider.GetRequiredService<AccountSecurityService>();
        return await sessions.SessionAliveAsync(UserInfo.EmployeeId(user), UserInfo.SessionKey(user));
    }
}
