using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Appearance;
using RetailStore.Domain.Dashboard;
using RetailStore.Domain.Lists;
using RetailStore.Domain.Notifications;
using RetailStore.Domain.Search;

namespace RetailStore.Tests;

/// <summary>Phase 8D (docs/94): the dashboard cards and their order, the global search (Ctrl+K) and its commands, the notification
/// centre (who receives what, no repeat, a cause that ended, the summary, the channels and the e-mail), the recent pages.</summary>
public class DashboardNotificationsTests
{
    private static readonly DateTime Now = new(2026, 12, 18, 10, 0, 0);

    private sealed class FakeMailer : INotificationMailer
    {
        public List<(string To, string Subject, string Body)> Sent { get; } = [];
        public bool Ready => true;

        public Task SendAsync(string to, string subject, string body, CancellationToken cancel = default)
        {
            Sent.Add((to, subject, body));
            return Task.CompletedTask;
        }
    }

    private static NotificationService Service(TestDb t, NotificationBus? bus = null, INotificationMailer? mailer = null) =>
        new(t, t.Permissions, new StockService(t, t.Permissions), new TreasuryService(t, t.Permissions),
            new DashboardService(t, t.Permissions), bus ?? new NotificationBus(), mailer ?? new NoMailer());

    /// <summary>A user who sees no screen at all (his own screens, none granted).</summary>
    private static async Task<int> AddNobodyAsync(TestDb t)
    {
        await using var db = t.CreateDbContext();
        var e = new Employees { EmployeeName = "بلا شاشات", Username = "none", RoleID = 3, CustomScreens = true, IsActive = true, PasswordHash = "x" };
        db.Employees.Add(e);
        await db.SaveChangesAsync();
        return e.EmployeeID;
    }

    private static async Task<int> AddProductAsync(TestDb t, string code, decimal qty, decimal min)
    {
        await using var db = t.CreateDbContext();
        var p = new Products { ProductCode = code, ProductName = "صنف " + code, SellingPrice = 10, CurrentQuantity = qty, MinimumQuantity = min };
        db.Products.Add(p);
        await db.SaveChangesAsync();
        return p.ProductID;
    }

    // ------------------------------------------------------------------ rules

    [Fact]
    public void Notification_titles_keep_their_values_and_are_shown_in_the_users_language()
    {
        string title = NotificationRules.Title("التحويل {0} بانتظار استلامك", "TR-7");
        Assert.Equal("التحويل {0} بانتظار استلامك\tTR-7", title);
        Assert.Equal("التحويل TR-7 بانتظار استلامك", NotificationRules.Show(title, s => s));
        Assert.Equal("Transfer TR-7 awaits your receipt", NotificationRules.Show(title, RetailStore.Domain.Localization.Translator.ToEnglish));
        Assert.Equal("بلا قيم", NotificationRules.Show("بلا قيم", s => s));
        Assert.Equal("{0} {1} x", NotificationRules.Show("{0} {1}\tx", s => s));        // a bad template never throws
        Assert.Equal("a b", NotificationRules.Show(NotificationRules.Title("{0}", "a\tb"), s => s));
    }

    [Fact]
    public void Channels_emails_summaries_and_retired_keys()
    {
        var prefs = new Dictionary<string, string> { ["notify.LOW_STOCK"] = "OFF", ["notify.CHEQUE_DUE"] = "BOTH", ["notify.CREDIT_LIMIT"] = "X" };
        Assert.Equal("OFF", NotificationRules.Channel(prefs, NotificationRules.LowStock));
        Assert.Equal("BOTH", NotificationRules.Channel(prefs, NotificationRules.ChequeDue));
        Assert.Equal("APP", NotificationRules.Channel(prefs, NotificationRules.CreditLimit));
        Assert.Equal("", NotificationRules.Validate("notify.LOW_STOCK", "APP"));          // the default is not stored
        Assert.Equal("OFF", NotificationRules.Validate("notify.LOW_STOCK", "OFF"));
        Assert.Null(NotificationRules.Validate("notify.LOW_STOCK", "SMS"));
        Assert.Null(NotificationRules.Validate("notify.NO_SUCH", "OFF"));
        Assert.Equal("a@b.co", NotificationRules.Validate(NotificationRules.KeyEmail, "a@b.co"));
        Assert.Null(NotificationRules.Validate(NotificationRules.KeyEmail, "not an email"));
        Assert.Equal("", AppearanceRules.Validate(NotificationRules.KeyEmail, " "));
        var items = Enumerable.Range(1, 6).Select(i => new NotificationCandidate("K", "K:" + i, "t", null)).ToList();
        var limited = NotificationRules.Limit("K", items, "{0} عناصر", "x");
        Assert.Equal("K:*", Assert.Single(limited).SourceKey);
        Assert.Equal("6 عناصر", NotificationRules.Show(limited[0].Title, s => s));
        Assert.Equal(5, NotificationRules.Limit("K", items.Take(5).ToList(), "", null).Count);
        Assert.Equal("K:1#12", NotificationRules.Retired("K:1", 12));
        Assert.True(NotificationRules.IsRetired("K:1#12"));
        Assert.All(NotificationRules.Kinds, k => Assert.True(NotificationRules.KeyOf(k.Key).Length <= 50));
    }

    [Fact]
    public void An_old_period_is_one_that_ended_45_days_ago_and_is_not_closed()
    {
        var first = new DateTime(2025, 1, 5);
        Assert.Equal(new DateTime(2026, 10, 31), NotificationRules.OldOpenPeriod(new DateTime(2026, 12, 18), null, first));
        Assert.Equal(new DateTime(2026, 9, 30), NotificationRules.OldOpenPeriod(new DateTime(2026, 11, 14), null, first));
        Assert.Equal(new DateTime(2026, 10, 31), NotificationRules.OldOpenPeriod(new DateTime(2026, 12, 15), null, first));   // 45 days after the end
        Assert.Null(NotificationRules.OldOpenPeriod(new DateTime(2026, 12, 18), new DateTime(2026, 10, 31), first));
        Assert.Null(NotificationRules.OldOpenPeriod(new DateTime(2026, 12, 18), null, new DateTime(2026, 11, 2)));  // nothing before it
        Assert.Null(NotificationRules.OldOpenPeriod(new DateTime(2026, 12, 18), null, null));
    }

    [Fact]
    public void Dashboard_cards_recent_pages_search_texts_and_the_ctrl_k_shortcut()
    {
        Assert.Equal(DashboardWidgets.Default, DashboardWidgets.Read(null));
        Assert.Equal(["chart.sales", "figures"], DashboardWidgets.Read("chart.sales|figures|nothing|figures"));
        Assert.Empty(DashboardWidgets.Read("-"));
        Assert.Equal("list.low|figures", DashboardWidgets.Validate("list.low|figures"));
        Assert.Null(DashboardWidgets.Validate("list.low|list.low"));
        Assert.Null(DashboardWidgets.Validate("unknown"));
        Assert.Equal("-", AppearanceRules.Validate(DashboardWidgets.PrefKey, "-"));
        Assert.Equal(["b", "a", "c"], DashboardWidgets.Move(["a", "b", "c"], "a", 1));
        Assert.Equal(["a", "b", "c"], DashboardWidgets.Move(["a", "b", "c"], "a", -1));
        Assert.All(DashboardWidgets.All, w => Assert.InRange(w.Span, 1, 3));

        var recent = AppearanceRules.AddRecent(["sales", "products/3"], "/products/3?tab=1");
        Assert.Equal(["products/3", "sales"], recent);
        for (int i = 0; i < 12; i++)
        {
            recent = AppearanceRules.AddRecent(recent, "sales/" + i);
        }
        Assert.Equal(AppearanceRules.MaxRecent, recent.Count);
        Assert.Equal("sales/11", recent[0]);
        Assert.Equal(recent, AppearanceRules.AddRecent(recent, "a|b"));               // never a separator
        Assert.NotNull(AppearanceRules.Validate(AppearanceRules.KeyRecent, string.Join('|', recent)));

        Assert.Equal("احمد علي", SearchRules.Normalize("  أحمد عليّ "));
        Assert.Equal("مدرسه", SearchRules.Normalize("مدرسة"));
        Assert.Equal("123", SearchRules.Normalize("١٢٣"));
        Assert.True(SearchRules.Matches("فاتورة بيع جديدة", "جديده فاتوره"));
        Assert.False(SearchRules.Matches("فاتورة بيع", "شراء"));
        Assert.Equal("%_حمد%", SearchRules.LikePattern("أحمد"));
        Assert.Equal("%10\\%\\_x%", SearchRules.LikePattern("10%_x"));
        Assert.Equal("barcode123", SearchRules.FirstWord("a barcode123"));

        Assert.Equal(Shortcuts.Palette, Shortcuts.CommandOf("k", ctrl: true, alt: false, shift: false, inField: true));
    }

    // ------------------------------------------------------------------ the notification centre

    [Fact]
    public async Task A_notification_reaches_only_who_may_open_its_screen_and_is_never_repeated()
    {
        using var t = new TestDb();
        int nobody = await AddNobodyAsync(t);
        int product = await AddProductAsync(t, "L1", 1, 5);
        var bus = new NotificationBus();
        var told = new List<int>();
        bus.Arrived += told.Add;
        var svc = Service(t, bus);
        Assert.Equal(1, await svc.RefreshAsync(1, Now));
        Assert.Equal(0, await svc.RefreshAsync(1, Now));                                // the same cause: no second notification
        Assert.Equal(0, await svc.RefreshAsync(nobody, Now));                           // no screen: no notification
        Assert.Equal([1], told);
        var rows = await svc.ListAsync(1, unreadOnly: true);
        var n = Assert.Single(rows);
        Assert.Equal((NotificationRules.LowStock, "products/" + product), (n.Kind, n.Link));
        Assert.Equal("الصنف «صنف L1» تحت حد الطلب: الرصيد 1", NotificationRules.Show(n.Title, s => s));
        Assert.Equal(1, await svc.UnreadCountAsync(1));
        Assert.False(await svc.MarkReadAsync(nobody, n.Id));                            // another user's notification
        Assert.True(await svc.MarkReadAsync(1, n.Id));
        Assert.Equal(0, await svc.UnreadCountAsync(1));

        // the cause ends: the row stays as history; it comes back: a new notification
        await using (var db = t.CreateDbContext())
        {
            await db.Products.Where(p => p.ProductID == product).ExecuteUpdateAsync(u => u.SetProperty(p => p.CurrentQuantity, 50m));
        }
        Assert.Equal(0, await svc.RefreshAsync(1, Now));
        await using (var db = t.CreateDbContext())
        {
            Assert.True(NotificationRules.IsRetired((await db.Notifications.SingleAsync()).SourceKey));
            await db.Products.Where(p => p.ProductID == product).ExecuteUpdateAsync(u => u.SetProperty(p => p.CurrentQuantity, 0m));
        }
        Assert.Equal(1, await svc.RefreshAsync(1, Now));
        Assert.Equal(2, (await svc.ListAsync(1, false)).Count);
        Assert.Equal(1, await svc.MarkAllReadAsync(1));
    }

    [Fact]
    public async Task Many_causes_become_one_summary_and_a_kind_turned_off_is_not_given()
    {
        using var t = new TestDb();
        for (int i = 0; i < 7; i++)
        {
            await AddProductAsync(t, "M" + i, 0, 3);
        }
        var svc = Service(t);
        await svc.RefreshAsync(1, Now);
        var low = (await svc.ListAsync(1, false)).Where(r => r.Kind == NotificationRules.LowStock).ToList();
        Assert.Equal("7 أصناف تحت حد الطلب", NotificationRules.Show(Assert.Single(low).Title, s => s));
        await AddProductAsync(t, "M7", 0, 3);
        Assert.Equal(0, await svc.RefreshAsync(1, Now));                                // the same summary, its count updated
        Assert.Equal("8 أصناف تحت حد الطلب", NotificationRules.Show((await svc.ListAsync(1, false)).Single(r => r.Kind == NotificationRules.LowStock).Title, s => s));

        var prefs = new PreferenceService(t, t.Permissions);
        Assert.Equal("", await prefs.SetAsync(1, NotificationRules.KeyOf(NotificationRules.LowStock), NotificationRules.ChannelOff));
        Assert.DoesNotContain(await svc.CandidatesAsync(1, Now), c => c.Kind == NotificationRules.LowStock);
        Assert.Equal(PreferenceService.BadValue, await prefs.SetAsync(1, NotificationRules.KeyOf(NotificationRules.LowStock), "SMS"));
    }

    [Fact]
    public async Task The_other_kinds_follow_their_tables_and_the_email_goes_only_to_who_chose_it()
    {
        using var t = new TestDb();
        await using (var db = t.CreateDbContext())
        {
            var c = new Customers { CustomerName = "مدين", CreditLimit = 100, CurrentBalance = 250 };
            db.Customers.Add(c);
            await db.SaveChangesAsync();
            db.Cheques.Add(new Cheques { ChequeRef = "CH-1", Direction = "IN", CustomerID = c.CustomerID, ChequeNo = "778", DueDate = Now.Date.AddDays(1),
                                         IssueDate = Now.Date, Amount = 500, Status = "PENDING", EmployeeID = 1 });
            db.Cheques.Add(new Cheques { ChequeRef = "CH-2", Direction = "IN", CustomerID = c.CustomerID, ChequeNo = "779", DueDate = Now.Date.AddDays(9),
                                         IssueDate = Now.Date, Amount = 500, Status = "PENDING", EmployeeID = 1 });
            db.SalesOrders.Add(new SalesOrders { OrderNumber = "SO-1", OrderDate = Now.Date, CustomerID = c.CustomerID, WarehouseID = 1, Status = "DRAFT", EmployeeID = 1 });
            db.SalesInvoices.Add(new SalesInvoices { InvoiceNumber = "INV-9", InvoiceDate = new DateTime(2026, 9, 1), CustomerID = c.CustomerID, EmployeeID = 1,
                                                     PaymentType = "CASH", TotalAmount = 10, PaidAmount = 10, WarehouseID = 1, ZatcaStatus = "REJECTED" });
            db.StockTransfers.Add(new StockTransfers { TransferNumber = "TR-1", TransferDate = Now.Date, FromWarehouseID = 1, ToWarehouseID = 1,
                                                       Status = "SENT", InTransit = true, EmployeeID = 1 });
            await db.SaveChangesAsync();
        }
        var mailer = new FakeMailer();
        var svc = Service(t, mailer: mailer);
        var prefs = new PreferenceService(t, t.Permissions);
        Assert.Equal("", await prefs.SetAsync(1, NotificationRules.KeyOf(NotificationRules.ChequeDue), NotificationRules.ChannelBoth));
        Assert.Equal("", await prefs.SetAsync(1, NotificationRules.KeyEmail, "owner@example.com"));
        await svc.RefreshAsync(1, Now);
        var kinds = (await svc.ListAsync(1, false)).Select(r => r.Kind).ToHashSet();
        Assert.Contains(NotificationRules.ChequeDue, kinds);
        Assert.Contains(NotificationRules.CreditLimit, kinds);
        Assert.Contains(NotificationRules.SalesOrderApproval, kinds);
        Assert.Contains(NotificationRules.EInvoiceRejected, kinds);
        Assert.Contains(NotificationRules.StockTransferIn, kinds);
        Assert.Contains(NotificationRules.OpenPeriod, kinds);                           // an invoice in September, nothing closed
        Assert.Single(await svc.ListAsync(1, false), r => r.Kind == NotificationRules.ChequeDue);   // the cheque due in 9 days waits
        var mail = Assert.Single(mailer.Sent);                                          // only the kind he chose BOTH for
        Assert.Equal("owner@example.com", mail.To);
        Assert.Contains("778", mail.Body);
        await using (var db = t.CreateDbContext())
        {
            Assert.True((await db.Notifications.SingleAsync(n => n.Kind == NotificationRules.ChequeDue)).Emailed);
        }
        var (offered, p) = await svc.PrefsAsync(1);
        Assert.Equal(NotificationRules.Kinds.Count, offered.Count);                     // the administrator may open every screen
        Assert.Equal(NotificationRules.ChannelBoth, p.Channels[NotificationRules.ChequeDue]);
        Assert.False((await Service(t).PrefsAsync(1)).Prefs.MailReady);
        Assert.Empty((await svc.PrefsAsync(await AddNobodyAsync(t))).Kinds);
    }

    [Fact]
    public async Task The_scheduled_run_covers_every_user_and_removes_old_read_notifications()
    {
        using var t = new TestDb();
        await AddProductAsync(t, "S1", 0, 2);
        var svc = Service(t);
        Assert.True(await svc.RefreshAllAsync(Now) >= 1);
        await using (var db = t.CreateDbContext())
        {
            db.Notifications.Add(new Notifications { EmployeeID = 1, Kind = "X", SourceKey = "X:1#1", Title = "قديم", CreatedAt = Now.AddDays(-90),
                                                     IsRead = true, ReadAt = Now.AddDays(-80) });
            await db.SaveChangesAsync();
        }
        await svc.RefreshAllAsync(Now);
        await using (var db = t.CreateDbContext())
        {
            Assert.False(await db.Notifications.AnyAsync(n => n.Kind == "X"));
        }
    }

    // ------------------------------------------------------------------ the global search and the dashboard

    [Fact]
    public async Task The_search_finds_by_name_barcode_and_number_and_only_what_the_user_may_open()
    {
        using var t = new TestDb();
        await using (var db = t.CreateDbContext())
        {
            var p = new Products { ProductCode = "Q1", Barcode = "6281000000017", ProductName = "أرز بسمتي", SellingPrice = 30 };
            db.Products.Add(p);
            var c = new Customers { CustomerName = "أحمد سالم", Mobile = "0500000001" };
            db.Customers.Add(c);
            var w = new Warehouses { WarehouseName = "فرع البحث" };
            db.Warehouses.Add(w);
            await db.SaveChangesAsync();
            int unit = await db.Units.Select(u => u.UnitID).FirstAsync();
            db.ProductUnits.Add(new ProductUnits { ProductID = p.ProductID, UnitID = unit, UnitFactor = 12, Barcode = "6281000000024" });
            db.SalesInvoices.Add(new SalesInvoices { InvoiceNumber = "INV-000123", InvoiceDate = Now.Date, CustomerID = c.CustomerID, EmployeeID = 1,
                                                     PaymentType = "CASH", TotalAmount = 50, PaidAmount = 50, WarehouseID = w.WarehouseID });
            await db.SaveChangesAsync();
        }
        var search = new SearchService(t, t.Permissions);
        Assert.Empty(await search.SearchAsync(1, "أ", false));                          // one letter: nothing
        var byName = await search.SearchAsync(1, "ارز", false);                         // without the hamza
        Assert.Contains(byName, h => h.Group == SearchRules.Products && h.Title == "أرز بسمتي" && h.Route.StartsWith("products/"));
        Assert.Contains(await search.SearchAsync(1, "6281000000024", false), h => h.Group == SearchRules.Products);   // a unit barcode
        Assert.Contains(await search.SearchAsync(1, "احمد", false), h => h.Group == SearchRules.Customers && h.Route.StartsWith("customers?open="));
        Assert.Contains(await search.SearchAsync(1, "٠٠٠١٢٣", false), h => h.Group == SearchRules.SalesInvoices);    // Arabic digits
        Assert.Contains(await search.SearchAsync(1, "فاتورة جديدة", false), h => h.Group == SearchRules.Commands && h.Route == "pos");
        Assert.Contains(await search.SearchAsync(1, "new sales", true), h => h.Route == "pos");                     // in English too
        Assert.Contains(await search.SearchAsync(1, "المخزون", false), h => h.Group == SearchRules.Screens && h.Route == "stock");

        int nobody = await AddNobodyAsync(t);
        Assert.Empty(await search.SearchAsync(nobody, "ارز", false));
        Assert.Empty(await search.SearchAsync(nobody, "فاتورة جديدة", false));

        // docs/92: without ALL_WAREHOUSES the invoices of another warehouse are not found
        int manager;
        await using (var db = t.CreateDbContext())
        {
            var role = new Roles { RoleName = "بحث" };
            db.Roles.Add(role);
            await db.SaveChangesAsync();
            db.RolePermissions.Add(new RolePermissions { RoleID = role.RoleID, PermissionKey = "SALES_VIEW" });
            var e = new Employees { EmployeeName = "مدير فرع", Username = "branch", RoleID = role.RoleID, IsActive = true, PasswordHash = "x", WarehouseID = 1 };
            db.Employees.Add(e);
            await db.SaveChangesAsync();
            manager = e.EmployeeID;
        }
        Assert.DoesNotContain(await search.SearchAsync(manager, "INV-000123", false), h => h.Group == SearchRules.SalesInvoices);
    }

    [Fact]
    public async Task The_dashboard_shows_the_cards_the_user_may_see_and_counts_without_the_financial_figures()
    {
        using var t = new TestDb();
        await using (var db = t.CreateDbContext())
        {
            db.SalesInvoices.Add(new SalesInvoices { InvoiceNumber = "INV-1", InvoiceDate = Now.Date, CustomerID = 1, EmployeeID = 1, PaymentType = "CREDIT",
                                                     TotalAmount = 115, RemainingAmount = 115, WarehouseID = 1, DueDate = Now.Date.AddDays(-40) });
            await db.SaveChangesAsync();
        }
        var widgets = new DashboardWidgetService(t, t.Permissions, new StockService(t, t.Permissions));
        Assert.Equal(DashboardWidgets.Default.Count, (await widgets.VisibleAsync(1, DashboardWidgets.Default)).Count);
        int nobody = await AddNobodyAsync(t);
        var mine = await widgets.VisibleAsync(nobody, DashboardWidgets.Default);
        Assert.All(mine, w => Assert.Null(w.FormName));                                // only the cards that need no screen
        var sales = await widgets.SalesByDayAsync(1, Now.Date);
        Assert.Equal(30, sales.Points.Count);
        Assert.True(sales.Amounts);
        Assert.Equal(115, sales.Points[^1].Value);
        Assert.Equal(1, (await widgets.SalesByDayAsync(nobody, Now.Date)).Points[^1].Value);   // a count without the figures
        var aging = await widgets.AgingAsync(1, Now.Date);
        Assert.Equal(115, aging.Points[1].Value);                                     // 31 - 60 days
        Assert.Equal(DashboardWidgetService.Credit, (await widgets.SalesByPaymentAsync(1, Now.Date, false)).Points.Single().Label);
        Assert.Equal("INV-1", (await widgets.LastInvoicesAsync(1)).Single().Title);
        Assert.Empty(await widgets.RejectedEInvoicesAsync());
    }
}

public class DashboardNotificationsApiTests
{
    [Fact]
    public async Task Notifications_search_dashboard_and_recent_pages_through_the_api()
    {
        using var host = new ApiHost();
        await using (var db = host.Db.CreateDbContext())
        {
            db.Products.Add(new Products { ProductCode = "API1", ProductName = "ملح", SellingPrice = 2, CurrentQuantity = 0, MinimumQuantity = 4 });
            await db.SaveChangesAsync();
        }
        var c = await host.AdminAsync();
        var list = await c.GetFromJsonAsync<JsonElement>("/api/v1/me/notifications");
        Assert.Contains(list.EnumerateArray(), n => n.GetProperty("kind").GetString() == NotificationRules.LowStock);
        int id = list[0].GetProperty("id").GetInt32();
        Assert.True((await c.GetFromJsonAsync<JsonElement>("/api/v1/me/notifications/count")).GetProperty("unread").GetInt32() >= 1);
        Assert.Equal(HttpStatusCode.NoContent, (await c.PostAsync($"/api/v1/me/notifications/{id}/read", null)).StatusCode);
        Assert.Equal(HttpStatusCode.NotFound, (await c.PostAsync("/api/v1/me/notifications/999999/read", null)).StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await c.PostAsync("/api/v1/me/notifications/read-all", null)).StatusCode);

        var bad = await c.PutAsJsonAsync("/api/v1/me/notification-prefs", new { channels = new Dictionary<string, string> { ["LOW_STOCK"] = "SMS" } });
        Assert.Equal(HttpStatusCode.UnprocessableEntity, bad.StatusCode);
        Assert.Equal(HttpStatusCode.NoContent,
                     (await c.PutAsJsonAsync("/api/v1/me/notification-prefs", new { channels = new Dictionary<string, string> { ["LOW_STOCK"] = "OFF" } })).StatusCode);
        var prefs = await c.GetFromJsonAsync<JsonElement>("/api/v1/me/notification-prefs");
        Assert.Equal("OFF", prefs.GetProperty("channels").GetProperty("LOW_STOCK").GetString());

        var hits = await c.GetFromJsonAsync<JsonElement>("/api/v1/me/search?q=" + Uri.EscapeDataString("ملح"));
        Assert.Contains(hits.EnumerateArray(), h => h.GetProperty("route").GetString()!.StartsWith("products/"));

        Assert.Equal(HttpStatusCode.UnprocessableEntity, (await c.PutAsJsonAsync("/api/v1/me/dashboard", new { widgets = new[] { "nothing" } })).StatusCode);
        Assert.Equal(HttpStatusCode.NoContent, (await c.PutAsJsonAsync("/api/v1/me/dashboard", new { widgets = new[] { "list.low", "figures" } })).StatusCode);
        var dash = await c.GetFromJsonAsync<JsonElement>("/api/v1/me/dashboard");
        Assert.Equal(["list.low", "figures"], dash.GetProperty("widgets").EnumerateArray().Select(w => w.GetString()));
        Assert.Equal(0, (await c.GetFromJsonAsync<JsonElement>("/api/v1/me/recent")).GetArrayLength());
    }
}
