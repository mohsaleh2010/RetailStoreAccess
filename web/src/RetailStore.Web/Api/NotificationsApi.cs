using System.ComponentModel;
using RetailStore.Data.Services;
using RetailStore.Domain.Appearance;
using RetailStore.Domain.Dashboard;
using RetailStore.Domain.Localization;
using RetailStore.Domain.Notifications;
using RetailStore.Domain.Search;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

public sealed record NotificationItem(int Id, string Kind, string Title, string? Link, DateTime CreatedAt, bool IsRead);

public sealed record NotificationPrefsRequest(
    [property: Description("Kind -> APP (in the program), BOTH (and by e-mail) or OFF")] Dictionary<string, string>? Channels,
    [property: Description("The address the e-mails go to; empty = none")] string? Email);

public sealed record DashboardLayoutRequest([property: Description("The keys of the cards in their order; empty = no card")] List<string> Widgets);

/// <summary>The user's own notification centre, global search and dashboard layout (docs/94), under /me/: every user, each sees
/// only what his permissions allow (the services check them).</summary>
public static class NotificationsApi
{
    public static void Map(RouteGroupBuilder secured)
    {
        var me = secured.MapGroup("").WithTags("RetailStore");

        me.MapGet("/me/notifications", async (HttpContext http, NotificationService service, bool? unread, int? skip, int? take) =>
        {
            int id = UserInfo.EmployeeId(http.User);
            await service.RefreshAsync(id, DateTime.Now);
            bool english = ApiResults.English(http);
            var rows = await service.ListAsync(id, unread == true, skip ?? 0, take ?? 50);
            return Results.Ok(rows.Select(r => new NotificationItem(r.Id, r.Kind,
                NotificationRules.Show(r.Title, t => english ? Translator.ToEnglish(t) : t), r.Link, r.CreatedAt, r.IsRead)).ToList());
        })
        .WithName("MyNotifications").WithSummary("The user's notifications, newest first (brought up to date first); unread=true for the unread only")
        .Produces<List<NotificationItem>>();

        me.MapGet("/me/notifications/count", async (HttpContext http, NotificationService service) =>
            Results.Ok(new { unread = await service.UnreadCountAsync(UserInfo.EmployeeId(http.User)) }))
        .WithName("MyUnreadCount").WithSummary("How many of the user's notifications are unread");

        me.MapPost("/me/notifications/{id:int}/read", async (int id, HttpContext http, NotificationService service, bool? unread) =>
            await service.MarkReadAsync(UserInfo.EmployeeId(http.User), id, unread != true) ? Results.NoContent() : Results.NotFound())
        .WithName("ReadMyNotification").WithSummary("Mark one of the user's notifications read (unread=true: unread again)")
        .Produces(StatusCodes.Status204NoContent).Produces(StatusCodes.Status404NotFound);

        me.MapPost("/me/notifications/read-all", async (HttpContext http, NotificationService service) =>
            Results.Ok(new { marked = await service.MarkAllReadAsync(UserInfo.EmployeeId(http.User)) }))
        .WithName("ReadAllMyNotifications").WithSummary("Mark every notification of the user read");

        me.MapGet("/me/notification-prefs", async (HttpContext http, NotificationService service) =>
        {
            var (kinds, prefs) = await service.PrefsAsync(UserInfo.EmployeeId(http.User));
            return Results.Ok(new { kinds = kinds.Select(k => k.Key), prefs.Channels, prefs.Email, prefs.MailReady });
        })
        .WithName("MyNotificationPrefs").WithSummary("The kinds the user may receive, the channel of each and his e-mail address");

        me.MapPut("/me/notification-prefs", async (NotificationPrefsRequest body, HttpContext http, NotificationService service, PreferenceService prefs) =>
        {
            int id = UserInfo.EmployeeId(http.User);
            var (kinds, _) = await service.PrefsAsync(id);
            foreach (var (kind, channel) in body.Channels ?? [])
            {
                if (kinds.All(k => k.Key != kind))
                {
                    return ApiResults.Refused(http, PreferenceService.BadValue, kind);
                }
                string msg = await prefs.SetAsync(id, NotificationRules.KeyOf(kind), channel);
                if (msg.Length > 0)
                {
                    return ApiResults.Refused(http, msg, kind);
                }
            }
            if (body.Email is not null)
            {
                string msg = await prefs.SetAsync(id, NotificationRules.KeyEmail, body.Email);
                if (msg.Length > 0)
                {
                    return ApiResults.Refused(http, msg, "email");
                }
            }
            return Results.NoContent();
        })
        .WithName("SaveMyNotificationPrefs").WithSummary("Choose where each kind of notification reaches the user, and his e-mail address")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        me.MapGet("/me/search", async (HttpContext http, SearchService search, string? q) =>
        {
            bool english = ApiResults.English(http);
            string Tr(string s) => english ? Translator.ToEnglish(s) : s;
            var hits = await search.SearchAsync(UserInfo.EmployeeId(http.User), q, english);
            return Results.Ok(hits.Select(h => new SearchHit(Tr(h.Group), h.Group is SearchRules.Commands or SearchRules.Screens ? Tr(h.Title) : h.Title,
                                                             Tr(h.Sub), h.Route)).ToList());
        })
        .WithName("Search").WithSummary("The global search: commands, screens, products (barcode too), customers, suppliers, invoices and vouchers the user may open")
        .Produces<List<SearchHit>>();

        me.MapGet("/me/dashboard", async (HttpContext http, PreferenceService prefs, DashboardWidgetService widgets) =>
        {
            int id = UserInfo.EmployeeId(http.User);
            var all = await prefs.LoadAsync(id);
            all.TryGetValue(DashboardWidgets.PrefKey, out var v);
            var shown = await widgets.VisibleAsync(id, DashboardWidgets.Read(v));
            var available = await widgets.AvailableAsync(id);
            return Results.Ok(new { widgets = shown.Select(w => w.Key), available = available.Select(w => w.Key) });
        })
        .WithName("MyDashboard").WithSummary("The cards of the user's dashboard in his order, and the cards he may add");

        me.MapPut("/me/dashboard", async (DashboardLayoutRequest body, HttpContext http, PreferenceService prefs) =>
        {
            var keys = body.Widgets ?? [];
            string msg = await prefs.SetAsync(UserInfo.EmployeeId(http.User), DashboardWidgets.PrefKey, keys.Count == 0 ? "-" : string.Join('|', keys));
            return msg.Length == 0 ? Results.NoContent() : ApiResults.Refused(http, msg, "widgets");
        })
        .WithName("SaveMyDashboard").WithSummary("Choose the cards of the dashboard and their order")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        me.MapGet("/me/recent", async (HttpContext http, PreferenceService prefs) =>
        {
            var all = await prefs.LoadAsync(UserInfo.EmployeeId(http.User));
            all.TryGetValue(AppearanceRules.KeyRecent, out var v);
            return Results.Ok(AppearanceRules.SplitRoutes(v, AppearanceRules.MaxRecent));
        })
        .WithName("MyRecentPages").WithSummary("The web pages the user opened last, newest first");
    }
}
