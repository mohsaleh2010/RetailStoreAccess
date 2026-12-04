using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.UI.Components;
using RetailStore.UI.Components.Shared;
using RetailStore.UI.Layout;
using RetailStore.UI.Pages.Accounting;
using RetailStore.UI.Services;

namespace RetailStore.Tests;

/// <summary>Batch 8.0 (docs/89): the side menu memory, the sections and titles of a data screen, and the logic of the
/// components of the new templates E (settings), F (tree), G (state cycle) and T (touch).</summary>
public class DesignSystemTests
{
    [Fact]
    public void Recent_screens_come_first_once_and_are_limited()
    {
        var recent = NavState.AddRecent(["stock", "pos", "sales"], "sales");
        Assert.Equal(["sales", "stock", "pos"], recent);
        var many = Enumerable.Range(1, 10).Select(i => "p" + i).ToList();
        Assert.Equal(NavState.MaxRecent, NavState.AddRecent(many, "x").Count);
        Assert.Equal("x", NavState.AddRecent(many, "x")[0]);
    }

    [Fact]
    public void The_star_adds_then_removes_a_favourite()
    {
        var fav = NavState.ToggleFavorite([], "pos");
        Assert.Equal(["pos"], fav);
        Assert.Equal(["pos", "stock"], NavState.ToggleFavorite(fav, "stock"));
        Assert.Empty(NavState.ToggleFavorite(fav, "pos"));
        var full = Enumerable.Range(1, NavState.MaxFavorites).Select(i => "p" + i).ToList();
        Assert.Equal(full, NavState.ToggleFavorite(full, "more"));
    }

    [Theory]
    [InlineData("products/12", "products")]
    [InlineData("/sales/3/print?x=1", "sales")]
    [InlineData("", "")]
    [InlineData("pos#top", "pos")]
    public void The_menu_route_is_the_first_segment(string uri, string route) => Assert.Equal(route, NavState.RouteOf(uri));

    [Fact]
    public void Every_group_has_a_section_page_and_every_menu_page_a_subtitle()
    {
        var sections = NavGroups.Sections().ToList();
        Assert.Contains(sections, s => s.Key == "settings");
        Assert.Equal(sections.Count, sections.Select(s => s.Key).Distinct().Count());
        Assert.Equal("section/sales", NavGroups.SectionHref("المبيعات"));
        Assert.Null(NavGroups.SectionHref("لا يوجد"));
        Assert.Equal("المبيعات", NavGroups.GroupOf("touch"));
        Assert.Equal("الحسابات", NavGroups.GroupOf("accounts"));
        Assert.Equal("الإعدادات", NavGroups.GroupOf("label-settings"));
        Assert.All(NavGroups.AllItems(), i => Assert.False(string.IsNullOrWhiteSpace(i.Subtitle), i.Route));
    }

    [Fact]
    public void A_data_screen_has_its_sections_noun_and_mode()
    {
        var p = ScreenSpecs.Products;
        Assert.Equal(FormMode.Page, p.FormMode);
        Assert.Equal(FormStyle.Tabs, p.FormStyle);
        Assert.Equal("البيانات الأساسية", p.Sections[0]);
        Assert.Equal("ProductName", p.Fields.First(f => f.Section == "البيانات الأساسية" && f.Kind == FieldKind.Text && f.Name == "ProductName").Name);
        Assert.Equal(FormMode.Dialog, ScreenSpecs.Customers.FormMode);
        Assert.Equal(FormStyle.Sections, ScreenSpecs.Suppliers.FormStyle);
        Assert.Empty(ScreenSpecs.Warehouses.Sections);
        var s = ScreenSpecs.LabelSettings;
        Assert.True(s.Single);
        Assert.Equal(1, s.SingleKey);
        Assert.Equal(3, s.Sections.Count);
        Assert.All(p.Fields, f => Assert.False(string.IsNullOrEmpty(f.Section), f.Name));
        Assert.All(ScreenSpecs.Customers.Fields, f => Assert.False(string.IsNullOrEmpty(f.Section), f.Name));
        Assert.All(ScreenSpecs.Suppliers.Fields, f => Assert.False(string.IsNullOrEmpty(f.Section), f.Name));
    }

    [Fact]
    public void The_title_of_a_record_names_it()
    {
        var lang = new UiLanguage();
        var c = ScreenSpecs.Customers;
        var customer = new Customers { CustomerName = "سوبرماركت الهدى", Mobile = "0501112233" };
        Assert.Equal("عميل جديد", DataScreenTitles.Of(c, customer, true, lang));
        Assert.Equal("تعديل العميل: سوبرماركت الهدى - 0501112233", DataScreenTitles.Of(c, customer, false, lang));
        lang.Set("en");
        Assert.StartsWith("Edit customer", DataScreenTitles.Of(c, customer, false, lang), StringComparison.OrdinalIgnoreCase);
        Assert.Equal("new customer", DataScreenTitles.Of(c, customer, true, lang).ToLowerInvariant());
    }

    [Fact]
    public void The_tree_keeps_every_node_and_a_search_shows_the_parents()
    {
        List<TreeNode> nodes =
        [
            new("1", null, "الأصول", "1"), new("11", "1", "النقدية", "11"), new("110001", "11", "الصندوق الرئيسي", "110001"),
            new("9", "404", "يتيم", "9"),
        ];
        var children = TreeNodes.Children(nodes);
        Assert.Equal(["1", "9"], children[""].Select(n => n.Key));
        Assert.Equal(["110001"], children["11"].Select(n => n.Key));
        Assert.Null(TreeNodes.Matching(nodes, "  "));
        Assert.Equal(new HashSet<string> { "110001", "11", "1" }, TreeNodes.Matching(nodes, "الصندوق"));
        Assert.Equal(new HashSet<string> { "110001", "11", "1" }, TreeNodes.Matching(nodes, "110001"));
    }

    [Fact]
    public void The_main_account_is_the_last_one_a_level_above()
    {
        List<AccountChoice> accounts =
        [
            new(1, "الأصول", "ASSET", false, 1), new(11, "النقدية", "ASSET", false, 2), new(110001, "الصندوق", "ASSET", true, 3),
            new(12, "البنوك", "ASSET", false, 2), new(2, "الخصوم", "LIABILITY", false, 1), new(21, "الموردون", "LIABILITY", true, 2),
        ];
        var parents = AccountsPage.ParentsOf(accounts);
        Assert.Equal(11, parents[110001]);
        Assert.Equal(1, parents[12]);
        Assert.Equal(2, parents[21]);
        Assert.False(parents.ContainsKey(1));
        Assert.Equal("خصوم", AccountTypes.Name("LIABILITY"));
    }

    private static readonly (string, string, string)[] Cycle = [("DRAFT", "مسودة", ""), ("SENT", "بالطريق", ""), ("RECEIVED", "مستلم", "")];

    [Fact]
    public void The_stages_of_a_document()
    {
        Assert.Equal([LifecycleState.Done, LifecycleState.Current, LifecycleState.Pending],
                     Lifecycle.Steps(Cycle, "SENT").Select(s => s.State));
        Assert.All(Lifecycle.Steps(Cycle, "RECEIVED"), s => Assert.Equal(LifecycleState.Done, s.State));
        var direct = Lifecycle.Steps(Cycle, "RECEIVED", c => c == "DRAFT" ? "2026-12-01" : null, skipped: ["SENT"]);
        Assert.Equal([LifecycleState.Done, LifecycleState.Skipped, LifecycleState.Done], direct.Select(s => s.State));
        Assert.Equal("2026-12-01", direct[0].Stamp);
        Assert.Null(direct[1].Stamp);
        var cancelled = Lifecycle.Steps(Cycle, "CANCELLED", reachedBefore: "DRAFT", endCaption: "ملغي");
        Assert.Equal(["DRAFT", "CANCELLED"], cancelled.Select(s => s.Code));
        Assert.Equal(LifecycleState.Failed, cancelled[1].State);
        Assert.Equal("ملغي", cancelled[1].Caption);
    }

    [Theory]
    [InlineData("", "5", "5")]
    [InlineData("0", "7", "7")]
    [InlineData("12", ".", "12.")]
    [InlineData("", ".", "0.")]
    [InlineData("1.5", ".", "1.5")]
    [InlineData("1.255", "9", "1.255")]
    [InlineData("1.25", "9", "1.259")]
    [InlineData("125", "<", "12")]
    [InlineData("", "<", "")]
    [InlineData("125", "C", "")]
    public void The_number_pad(string value, string key, string after) => Assert.Equal(after, NumPad.Apply(value, key));
}
