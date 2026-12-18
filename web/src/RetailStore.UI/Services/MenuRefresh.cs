namespace RetailStore.UI.Services;

/// <summary>Tells the frame of the open page that the permissions changed (docs/92): the side menu is read again at once,
/// as Access rebuilds frmMain after frmRoles / frmUserScreens are saved.</summary>
public sealed class MenuRefresh
{
    public event Func<Task>? Changed;

    public async Task NotifyAsync()
    {
        if (Changed is { } handler)
        {
            foreach (Func<Task> h in handler.GetInvocationList().Cast<Func<Task>>())
            {
                await h();
            }
        }
    }
}
