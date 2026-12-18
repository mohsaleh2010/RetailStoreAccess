using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Appearance;
using RetailStore.Domain.Navigation;

namespace RetailStore.Tests;

/// <summary>Phase 8A (docs/91): the side menu filtered by the permissions, the preferences of each user and the colour
/// of the program, and the colour rules of docs/90.</summary>
public class FrameTests
{
    private static async Task AddUserAsync(TestDb t, int id, int role, bool custom = false, bool developer = false)
    {
        await using var db = t.CreateDbContext();
        db.Employees.Add(new Employees
        {
            EmployeeID = id, EmployeeName = "U" + id, Username = "u" + id, RoleID = role, CustomScreens = custom, IsDeveloper = developer,
        });
        await db.SaveChangesAsync();
    }

    private static PreferenceService Prefs(TestDb t) => new(t, t.Permissions);

    private static List<string> Routes(IReadOnlyList<NavSection> menu) => menu.SelectMany(s => s.Links).Select(l => l.Route).ToList();

    [Fact]
    public async Task The_administrator_sees_every_link_of_the_tree()
    {
        using var t = new TestDb();
        var menu = await t.Permissions.MenuAsync(1);
        Assert.Equal(NavTree.AllLinks.Select(l => l.Route), Routes(menu));
        Assert.Equal(["users", "roles", "user-screens"], menu.Single(s => s.Key == "النظام").Links.Select(l => l.Route));   // docs/92
        Assert.Empty(await t.Permissions.MenuAsync(0));              // nobody signed in
    }

    [Fact]
    public async Task The_cashier_sees_only_the_links_of_his_role_and_sections_with_none_are_hidden()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 2, 3);       // cashier: SALES_POS, SALES_VIEW, CUSTOMERS, CUSTOMER_PAYMENTS, CASH_CLOSING
        var menu = await t.Permissions.MenuAsync(2);
        var routes = Routes(menu);
        Assert.Contains("pos", routes);
        Assert.Contains("sales", routes);
        Assert.Contains("customers", routes);
        Assert.Contains("payments", routes);
        Assert.Contains("cash-closing", routes);
        Assert.Contains("treasury", routes);           // frmTreasury opens with CASH_CLOSING
        Assert.DoesNotContain("products", routes);
        Assert.DoesNotContain("journal", routes);
        Assert.DoesNotContain(menu, s => s.Key is "المشتريات" or "الموردون" or "المخزون" or "الحسابات" or "التقارير");
        Assert.All(menu, s => Assert.NotEmpty(s.Links));
        foreach (var r in routes)
        {
            var form = NavTree.AllLinks.First(l => l.Route == r).FormName;
            Assert.True(await t.Permissions.CanOpenScreenAsync(2, form), r);
        }
    }

    [Fact]
    public async Task A_user_with_his_own_screens_sees_only_those_and_the_developer_sees_all()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 2, 2, custom: true);
        await AddUserAsync(t, 3, 3, developer: true);
        await using (var db = t.CreateDbContext())
        {
            db.UserScreens.Add(new UserScreens { EmployeeID = 2, ScreenName = "frmProducts", CanOpen = true });
            db.UserScreens.Add(new UserScreens { EmployeeID = 2, ScreenName = "frmJournal", CanOpen = false });
            await db.SaveChangesAsync();
        }
        Assert.Equal(["products"], Routes(await t.Permissions.MenuAsync(2)));
        Assert.Equal(NavTree.AllLinks.Count(), Routes(await t.Permissions.MenuAsync(3)).Count);
    }

    [Fact]
    public void Find_gives_the_section_and_link_of_a_page()
    {
        Assert.Equal("فواتير المبيعات", NavTree.Find("sales")!.Value.Link.Caption);
        Assert.Equal("sales", NavTree.Find("/sales/12?x=1")!.Value.Link.Route);
        Assert.Equal("sales-returns", NavTree.Find("sales-returns")!.Value.Link.Route);
        Assert.Equal("الحسابات", NavTree.Find("trial-balance")!.Value.Section.Key);
        Assert.Null(NavTree.Find(""));
        Assert.Null(NavTree.Find("account/login"));
    }

    [Fact]
    public async Task Preferences_are_saved_per_user_and_checked()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 2, 3);
        var p = Prefs(t);
        Assert.Equal("", await p.SetAsync(1, AppearanceRules.KeyMode, "dark"));
        Assert.Equal("", await p.SetAsync(1, AppearanceRules.KeyColor, "Violet"));
        Assert.Equal("", await p.SetAsync(1, AppearanceRules.KeyFont, "cairo"));
        Assert.Equal("", await p.SetAsync(1, AppearanceRules.KeyDensity, "compact"));
        Assert.Equal("", await p.SetAsync(1, AppearanceRules.KeyDrawer, "mini"));
        Assert.Equal(PreferenceService.BadValue, await p.SetAsync(1, AppearanceRules.KeyMode, "pink"));
        Assert.Equal(PreferenceService.BadValue, await p.SetAsync(1, AppearanceRules.KeyColor, "#12345"));
        Assert.Equal(PreferenceService.BadValue, await p.SetAsync(1, "something.else", "1"));
        var (look, color, _) = await p.AppearanceAsync(1);
        Assert.Equal(new UserAppearance("dark", "violet", "cairo", "compact", true), look);
        Assert.Equal("violet", color);
        Assert.Equal(UserAppearance.Default, (await p.AppearanceAsync(2)).Look);   // another user keeps the defaults
        Assert.Equal("", await p.SetAsync(1, AppearanceRules.KeyColor, "#00aa55"));
        Assert.Equal("#00AA55", (await p.AppearanceAsync(1)).Color);
        Assert.Equal("", await p.SetAsync(1, AppearanceRules.KeyMode, ""));      // removed: back to the default
        await using var db = t.CreateDbContext();
        Assert.False(await db.UserPreferences.AnyAsync(x => x.EmployeeID == 1 && x.PrefKey == AppearanceRules.KeyMode));
        Assert.Equal(4, await db.UserPreferences.CountAsync(x => x.EmployeeID == 1));
    }

    [Fact]
    public async Task Favourites_toggle_and_keep_their_order()
    {
        using var t = new TestDb();
        var p = Prefs(t);
        Assert.Equal(["sales"], await p.ToggleFavoriteAsync(1, "/sales"));
        Assert.Equal(["pos", "sales"], await p.ToggleFavoriteAsync(1, "pos"));
        Assert.Equal(["pos"], await p.ToggleFavoriteAsync(1, "sales"));
        Assert.Equal(["pos"], (await p.AppearanceAsync(1)).Favorites);
    }

    [Fact]
    public async Task The_colour_of_the_program_is_set_by_who_has_settings_and_audited()
    {
        using var t = new TestDb();
        await AddUserAsync(t, 2, 3);
        var p = Prefs(t);
        Assert.Equal("", await p.AppColorAsync());
        Assert.Equal("blue", (await p.AppearanceAsync(2)).Color);
        Assert.Equal(PreferenceService.AppColorDenied, await p.SetAppColorAsync(new ActingUser(2, "TEST"), "teal"));
        Assert.Equal("", await p.SetAppColorAsync(TestDb.Admin, "teal"));
        Assert.Equal("teal", await p.AppColorAsync());
        Assert.Equal("teal", (await p.AppearanceAsync(2)).Color);                 // everyone without his own colour
        Assert.Equal("", await p.SetAsync(2, AppearanceRules.KeyColor, "copper"));
        Assert.Equal("copper", (await p.AppearanceAsync(2)).Color);               // his own colour wins
        Assert.Equal(PreferenceService.BadValue, await p.SetAppColorAsync(TestDb.Admin, "rainbow"));
        await using var db = t.CreateDbContext();
        var log = await db.AuditLog.SingleAsync(a => a.ObjectName == "Settings");
        Assert.Equal("EDIT", log.ActionType);
        var change = await db.AuditChanges.SingleAsync(c => c.LogID == log.LogID);
        Assert.Equal(("UiColor", null, "teal"), (change.FieldName, change.OldValue, change.NewValue));
    }

    [Theory]
    [InlineData("#FFEE00")]
    [InlineData("#00FF00")]
    [InlineData("#101010")]
    [InlineData("#808080")]
    [InlineData("#FF0000")]
    public void A_free_colour_is_made_readable_in_both_modes(string free)
    {
        string light = AppearanceRules.PrimaryFor(free, false);
        string dark = AppearanceRules.PrimaryFor(free, true);
        Assert.True(AppearanceRules.Contrast(light, "#FFFFFF") >= 4.5, light);
        Assert.True(AppearanceRules.Contrast(dark, AppearanceRules.Surfaces.SurfaceDark) >= 4.5, dark);
    }

    [Fact]
    public void The_ready_colours_pass_their_contrast()
    {
        foreach (var c in AppearanceRules.Colors)
        {
            Assert.Equal(c.Light, AppearanceRules.PrimaryFor(c.Key, false));
            Assert.True(AppearanceRules.Contrast(c.Light, "#FFFFFF") >= 4.5, c.Key);
            Assert.True(AppearanceRules.Contrast(c.Dark, AppearanceRules.Surfaces.SurfaceDark) >= 4.5, c.Key);
            Assert.True(AppearanceRules.Contrast(c.Dark, AppearanceRules.Surfaces.OnPrimaryDark) >= 4.5, c.Key);
        }
        Assert.Equal("blue", AppearanceRules.Effective(null, ""));
        Assert.Equal("teal", AppearanceRules.Effective("", "teal"));
        Assert.Equal("#ABCDEF", AppearanceRules.Effective("#abcdef", "teal"));
    }

    [Fact]
    public void The_theme_follows_docs_90()
    {
        var theme = RetailStore.Theme.AppThemes.Build("teal", AppearanceRules.FontCairo);
        Assert.Equal("#0F766E", theme.PaletteLight.Primary.ToString(MudBlazor.Utilities.MudColorOutputFormats.Hex).ToUpperInvariant());
        Assert.Equal("#3CCFC0", theme.PaletteDark.Primary.ToString(MudBlazor.Utilities.MudColorOutputFormats.Hex).ToUpperInvariant());
        Assert.Equal("Cairo", theme.Typography.Default.FontFamily![0]);
        Assert.Equal("none", theme.Typography.Button.TextTransform);
        Assert.Equal("264px", theme.LayoutProperties.DrawerWidthLeft);
        Assert.Equal("56px", theme.LayoutProperties.AppbarHeight);
    }
}
