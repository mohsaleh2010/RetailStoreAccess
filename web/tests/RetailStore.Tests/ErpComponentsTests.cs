using System.Net.Http.Json;
using System.IO.Compression;
using System.Text;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.DataScreens;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Lists;

namespace RetailStore.Tests;

/// <summary>Phase 8C (docs/93): the rules of the list pages (periods, filters and chips, saved views, export, shortcuts, undo),
/// the saved views and drafts of each user, the history of a record, the sales list (tabs, totals, cards, filters, warehouse scope,
/// previous / next, related documents), the paged data screens (sort, filters, cell edit, reactivate) and the product page.</summary>
public class ErpComponentsTests
{
    private static readonly DateTime Today = new(2026, 12, 16);   // a Wednesday

    [Fact]
    public void Periods_start_the_week_on_saturday_and_the_year_on_the_fiscal_start()
    {
        var fiscal = new DateTime(2026, 7, 1);
        Assert.Equal((Today, Today), Periods.Range(Periods.Today, Today, fiscal));
        Assert.Equal((Today.AddDays(-1), Today.AddDays(-1)), Periods.Range(Periods.Yesterday, Today, fiscal));
        Assert.Equal((new DateTime(2026, 12, 12), Today), Periods.Range(Periods.Week, Today, fiscal));
        Assert.Equal((new DateTime(2026, 12, 12), new DateTime(2026, 12, 12)), Periods.Range(Periods.Week, new DateTime(2026, 12, 12), fiscal));
        Assert.Equal((new DateTime(2026, 12, 1), Today), Periods.Range(Periods.Month, Today, fiscal));
        Assert.Equal((new DateTime(2026, 10, 1), Today), Periods.Range(Periods.Quarter, Today, fiscal));
        Assert.Equal((fiscal, Today), Periods.Range(Periods.Year, Today, fiscal));
        Assert.Equal((new DateTime(2026, 1, 1), new DateTime(2026, 2, 1)),
                     Periods.Range(Periods.Custom, Today, fiscal, new DateTime(2026, 2, 1), new DateTime(2026, 1, 1)));
        Assert.Null(Periods.Range(Periods.All, Today, fiscal));
        Assert.True(Periods.IsKnown(Periods.Quarter));
        Assert.False(Periods.IsKnown("decade"));
    }

    [Fact]
    public void A_query_reads_its_filters_shows_them_as_chips_and_keeps_its_page_in_bounds()
    {
        var filters = new List<ListFilter>
        {
            new("customer", "العميل", FilterKind.Choice, [("7", "علي")]),
            new("amountFrom", "المبلغ من", FilterKind.AmountFrom),
            new("product", "صنف في الفاتورة", FilterKind.Text),
        };
        var q = new ListQuery { Filters = new() { ["customer"] = "7", ["amountFrom"] = "1,500.5", ["product"] = "  ", ["x"] = "1" } };
        Assert.Equal(7, q.FilterInt("customer"));
        Assert.Equal(1500.5m, q.FilterAmount("amountFrom"));
        Assert.Null(q.Filter("product"));
        var chips = q.Chips(filters);
        Assert.Equal(["customer", "amountFrom"], chips.Select(c => c.Key));
        Assert.Equal("علي", chips[0].Value);
        q.Remove("customer");
        Assert.Null(q.FilterInt("customer"));
        q.PageSize = 5000;
        q.Page = -3;
        Assert.Equal(ListQuery.MaxPageSize, q.Take);
        Assert.Equal(0, q.Skip);
        var copy = q.Copy();
        copy.Filters["amountFrom"] = "1";
        Assert.Equal(1500.5m, q.FilterAmount("amountFrom"));
    }

    [Fact]
    public void A_saved_view_keeps_the_query_and_the_columns_and_ignores_bad_json()
    {
        var q = new ListQuery { Search = "أرز", Period = Periods.Custom, From = new DateTime(2026, 1, 1), To = new DateTime(2026, 1, 31),
                                Tab = "unpaid", SortBy = "total", Descending = true, PageSize = 50, Filters = new() { ["rep"] = "2" } };
        var json = SavedViewContent.Of(q, ["number", "total"]).ToJson();
        var back = SavedViewContent.Parse(json)!;
        Assert.Equal(["number", "total"], back.Columns);
        var q2 = back.ToQuery();
        Assert.Equal((q.Search, q.Period, q.From, q.To, q.Tab, q.SortBy, q.Descending, q.PageSize),
                     (q2.Search, q2.Period, q2.From, q2.To, q2.Tab, q2.SortBy, q2.Descending, q2.PageSize));
        Assert.Equal("2", q2.Filters["rep"]);
        Assert.Null(SavedViewContent.Parse("{not json"));
        Assert.Null(SavedViewContent.Parse(null));
    }

    [Fact]
    public void Export_escapes_formulas_and_writes_a_csv_and_a_real_xlsx()
    {
        Assert.Equal("'=SUM(A1)", TableExport.SafeText("=SUM(A1)"));
        Assert.Equal("'+1", TableExport.SafeText("+1"));
        Assert.Equal("'@x", TableExport.SafeText("@x"));
        Assert.Equal("أرز", TableExport.SafeText("أرز"));
        Assert.Equal("A", TableExport.ColumnName(0));
        Assert.Equal("AA", TableExport.ColumnName(26));
        var csv = TableExport.Csv(["الصنف", "الكمية"], [["أرز, أبيض", 2.5m], ["=cmd", null]]);
        Assert.Equal(new byte[] { 0xEF, 0xBB, 0xBF }, csv[..3]);
        string text = Encoding.UTF8.GetString(csv[3..]);
        Assert.Contains("\"أرز, أبيض\",2.5", text);
        Assert.Contains("'=cmd", text);
        var xlsx = TableExport.Xlsx(["الصنف", "التاريخ"], [["أرز", new DateTime(2026, 12, 1)]], rightToLeft: true);
        using var zip = new ZipArchive(new MemoryStream(xlsx));
        Assert.NotNull(zip.GetEntry("[Content_Types].xml"));
        var sheet = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open()).ReadToEnd();
        Assert.Contains("rightToLeft=\"1\"", sheet);
        Assert.Contains("أرز", sheet);
    }

    [Fact]
    public void Shortcuts_inside_a_field_need_ctrl_or_alt_and_undo_is_for_masters_and_drafts_only()
    {
        Assert.Equal(Shortcuts.Save, Shortcuts.CommandOf("s", ctrl: true, alt: false, shift: false, inField: true));
        Assert.Equal(Shortcuts.SaveNew, Shortcuts.CommandOf("Enter", ctrl: true, alt: false, shift: false, inField: true));
        Assert.Equal(Shortcuts.Search, Shortcuts.CommandOf("/", false, false, false, inField: false));
        Assert.Null(Shortcuts.CommandOf("/", false, false, false, inField: true));
        Assert.Null(Shortcuts.CommandOf("?", false, false, true, inField: true));
        Assert.Equal(Shortcuts.Next, Shortcuts.CommandOf("ArrowLeft", false, alt: true, false, inField: false));
        Assert.Equal(Shortcuts.Close, Shortcuts.CommandOf("Escape", false, false, false, inField: true));
        Assert.Equal(Shortcuts.All.Count, Shortcuts.All.Select(s => s.Keys).Distinct().Count());
        Assert.True(ListRules.CanUndo(UndoKind.MasterDeactivate));
        Assert.True(ListRules.CanUndo(UndoKind.DraftDelete));
        Assert.False(ListRules.CanUndo(UndoKind.PostedDocument));
        var done = new DateTime(2026, 12, 1, 10, 0, 0);
        Assert.True(ListRules.WithinUndo(done, done.AddSeconds(ListRules.UndoSeconds)));
        Assert.False(ListRules.WithinUndo(done, done.AddSeconds(ListRules.UndoSeconds + 1)));
        Assert.Equal(ListRules.MsgViewName, ListRules.ViewNameProblem("  "));
        Assert.Equal(ListRules.MsgViewNameLong, ListRules.ViewNameProblem(new string('x', 51)));
        Assert.Equal("", ListRules.ViewNameProblem("فواتير آجلة"));
    }

    private static async Task<int> AddUserAsync(TestDb t, int role = 2)
    {
        await using var db = t.CreateDbContext();
        var e = new Employees { EmployeeName = "كاشير", Username = "cashier" + role, RoleID = role, IsActive = true, PasswordHash = "x" };
        db.Employees.Add(e);
        await db.SaveChangesAsync();
        return e.EmployeeID;
    }

    [Fact]
    public async Task Saved_views_are_each_users_own_and_only_an_administrator_shares_one()
    {
        using var t = new TestDb();
        var views = new SavedViewService(t, t.Permissions);
        int cashier = await AddUserAsync(t);
        var me = new ActingUser(cashier, "TEST");
        var content = SavedViewContent.Of(new ListQuery { Tab = "credit" }, ["number"]);
        Assert.Equal(ListRules.MsgViewName, (await views.SaveAsync(me, "sales", " ", content, false)).Message);
        Assert.Equal(ListRules.MsgViewShared, (await views.SaveAsync(me, "sales", "آجل", content, true)).Message);
        var (msg, id) = await views.SaveAsync(me, "sales", "آجل", content, false);
        Assert.Equal(ListRules.MsgViewSaved, msg);
        var (_, again) = await views.SaveAsync(me, "sales", "آجل", SavedViewContent.Of(new ListQuery { Tab = "cash" }, []), false);
        Assert.Equal(id, again);                                              // the same name replaces it
        var (_, shared) = await views.SaveAsync(TestDb.Admin, "sales", "للجميع", content, true);
        var mine = await views.ListAsync(cashier, "sales");
        Assert.Equal(2, mine.Count);
        Assert.Equal("cash", mine.Single(v => v.ViewID == id).Content.Tab);
        Assert.False(mine.Single(v => v.ViewID == shared).Mine);
        Assert.Empty(await views.ListAsync(cashier, "products"));
        Assert.Equal(ListRules.MsgViewNotYours, await views.DeleteAsync(me, shared));
        Assert.Equal(ListRules.MsgViewDeleted, await views.DeleteAsync(me, id));
        for (int i = 0; i < ListRules.MaxViewsPerScreen; i++)
        {
            await views.SaveAsync(me, "stock", "v" + i, content, false);
        }
        Assert.Equal(ListRules.MsgViewTooMany, (await views.SaveAsync(me, "stock", "one more", content, false)).Message);
    }

    [Fact]
    public async Task A_draft_is_kept_per_user_kind_and_key_and_refused_when_too_large()
    {
        using var t = new TestDb();
        var drafts = new DraftService(t);
        Assert.Equal(ListRules.MsgDraftKind, await drafts.SaveAsync(1, "NOPE", null, "{}"));
        Assert.Equal(ListRules.MsgDraftTooLarge, await drafts.SaveAsync(1, "SALE", null, new string('x', ListRules.DraftMaxChars + 1)));
        Assert.Equal("", await drafts.SaveAsync(1, "SALE", null, "{\"a\":1}"));
        Assert.Equal("", await drafts.SaveAsync(1, "SALE", null, "{\"a\":2}"));
        Assert.Equal("", await drafts.SaveAsync(1, "RECORD", "Products:5", "{}"));
        Assert.Equal("{\"a\":2}", (await drafts.LoadAsync(1, "SALE", ListRules.NewDocKey))!.Content);
        Assert.Equal(2, (await drafts.ListAsync(1)).Count);
        Assert.Null(await drafts.LoadAsync(2, "SALE", null));
        var gone = await drafts.DeleteAsync(1, "SALE", null);
        Assert.NotNull(gone);
        Assert.Null(await drafts.LoadAsync(1, "SALE", null));
    }

    [Fact]
    public async Task The_history_of_a_record_reads_the_audit_trail_with_its_changes()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.Products;
        var p = new Products { ProductCode = "H1", ProductName = "شاي", SellingPrice = 10 };
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, p, true, TestDb.Admin)).Status);
        int id;
        await using (var db = t.CreateDbContext())
        {
            id = (await db.Products.SingleAsync(x => x.ProductCode == "H1")).ProductID;
        }
        var e = (await t.Screens.LoadAsync(spec, id))!;
        e.SellingPrice = 12;
        Assert.Equal(SaveStatus.Saved, (await t.Screens.SaveAsync(spec, e, false, TestDb.Admin)).Status);
        var events = await new ActivityService(t).TimelineAsync("Products", id);
        Assert.True(events.Count >= 2);
        Assert.True(events[0].When >= events[^1].When);                      // newest first
        Assert.Contains(events.SelectMany(x => x.Changes), c => c.NewValue == "12");
    }

    [Fact]
    public async Task The_sales_list_pages_tabs_totals_cards_filters_and_neighbours()
    {
        using var t = new TestDb();
        await using (var db = t.CreateDbContext())
        {
            var ali = new Customers { CustomerName = "علي" };
            db.Customers.Add(ali);
            await db.SaveChangesAsync();
            for (int i = 1; i <= 6; i++)
            {
                db.SalesInvoices.Add(new SalesInvoices
                {
                    InvoiceNumber = "INV-" + i, InvoiceDate = Today.AddDays(-i), CustomerID = i % 2 == 0 ? ali.CustomerID : 1,
                    PaymentType = i % 2 == 0 ? "CREDIT" : "CASH", TotalAmount = 100 * i, PaidAmount = i % 2 == 0 ? 0 : 100 * i,
                    RemainingAmount = i % 2 == 0 ? 100 * i : 0, EmployeeID = 1, WarehouseID = i == 6 ? 2 : 1,
                    ZatcaStatus = i == 1 ? "REJECTED" : "REPORTED",
                });
            }
            if (!await db.Warehouses.AnyAsync(w => w.WarehouseID == 2))
            {
                db.Warehouses.Add(new Warehouses { WarehouseID = 2, WarehouseName = "فرع" });
            }
            await db.SaveChangesAsync();
        }
        var list = new SalesListService(t);
        var fiscal = new DateTime(2026, 1, 1);
        var q = new ListQuery { Period = Periods.Month, PageSize = 2, SortBy = "total", Descending = true };
        var r = await list.PageAsync(q, false, null, fiscal, Today);
        Assert.Equal(6, r.Total);
        Assert.Equal(["INV-6", "INV-5"], r.Rows.Select(x => x.InvoiceNumber));
        Assert.Equal(2100m, r.Totals["total"]);
        Assert.Equal(1200m, r.Totals["remaining"]);
        Assert.Equal([6, 3, 3, 3, 1], r.Tabs.Select(x => x.Count));
        Assert.Equal(1200m, r.Kpis.Single(k => k.Key == "remaining").Value);
        q.Tab = SalesListService.TabUnpaid;
        Assert.Equal(3, (await list.PageAsync(q, false, null, fiscal, Today)).Total);
        q.Tab = "";
        q.Filters["amountFrom"] = "250";
        Assert.Equal(4, (await list.PageAsync(q, false, null, fiscal, Today)).Total);
        q.Filters.Clear();
        Assert.Equal(5, (await list.PageAsync(q, false, onlyWarehouse: 1, fiscal, Today)).Total);   // docs/92: one warehouse
        Assert.DoesNotContain(await list.FiltersAsync(false, 1), f => f.Key == "warehouse");
        q.Period = Periods.Today;
        Assert.Equal(0, (await list.PageAsync(q, false, null, fiscal, Today)).Total);
        q.Period = Periods.Month;
        int id5;
        await using (var db = t.CreateDbContext())
        {
            id5 = (await db.SalesInvoices.SingleAsync(x => x.InvoiceNumber == "INV-5")).SalesInvoiceID;
        }
        var nav = await list.NeighboursAsync(q, id5, null, fiscal, Today);
        Assert.Equal((2, 6), (nav.Position, nav.Count));
        Assert.NotNull(nav.Previous);
        Assert.NotNull(nav.Next);
        Assert.True(await list.VisibleAsync(id5, 1));
        Assert.True(await list.VisibleAsync(id5, null));
        Assert.False(await list.VisibleAsync(id5, 2));
        Assert.Null(await list.JournalEntryIdAsync(id5));
        Assert.Empty(await list.RelatedAsync(id5));
        Assert.Equal("نقدي", SalesListService.Cell(r.Rows[1], "payment"));
    }

    [Fact]
    public async Task A_data_screen_list_sorts_filters_edits_a_cell_and_takes_a_deactivation_back()
    {
        using var t = new TestDb();
        var spec = ScreenSpecs.Products;
        await using (var db = t.CreateDbContext())
        {
            db.Products.AddRange(
                new Products { ProductCode = "A1", ProductName = "أرز", SellingPrice = 23, CurrentQuantity = 1, MinimumQuantity = 5 },
                new Products { ProductCode = "B1", ProductName = "بن", SellingPrice = 40, CurrentQuantity = 50, MinimumQuantity = 5 },
                new Products { ProductCode = "C1", ProductName = "سكر", SellingPrice = 11, CurrentQuantity = 9, IsActive = false });
            await db.SaveChangesAsync();
        }
        var lists = new DataScreenListService(t, t.Screens, t.Permissions);
        var q = new ListQuery { SortBy = "SellingPrice", Descending = true };
        var r = await lists.PageAsync(spec, q, 1, false);
        Assert.Equal(["B1", "A1"], r.Rows.Where(x => x.Texts.GetValueOrDefault("ProductCode") is "A1" or "B1").Select(x => x.Texts["ProductCode"]));
        Assert.DoesNotContain(r.Rows, x => !x.Active);
        Assert.Contains(r.Tabs, x => x.Key == DataScreenListService.TabLow);
        q.Tab = DataScreenListService.TabLow;
        Assert.Contains((await lists.PageAsync(spec, q, 1, false)).Rows, x => x.Texts["ProductCode"] == "A1");
        q.Tab = DataScreenListService.TabInactive;
        var inactive = (await lists.PageAsync(spec, q, 1, false)).Rows;
        Assert.Equal(["C1"], inactive.Select(x => x.Texts["ProductCode"]));
        int a1 = (await lists.PageAsync(spec, new ListQuery { Search = "A1" }, 1, false)).Rows.Single().Key;
        Assert.Equal(SaveStatus.Saved, (await lists.SaveCellAsync(spec, a1, "SellingPrice", "25", TestDb.Admin)).Status);
        Assert.Equal(25m, (await t.Screens.LoadAsync(spec, a1))!.SellingPrice);
        Assert.Equal(SaveStatus.Refused, (await lists.SaveCellAsync(spec, a1, "ProductName", "x", TestDb.Admin)).Status);
        Assert.Equal(SaveStatus.Saved, (await t.Screens.DeleteAsync(spec, a1, TestDb.Admin, deactivate: true)).Status);
        Assert.False((await t.Screens.LoadAsync(spec, a1))!.IsActive);
        Assert.Equal(SaveStatus.Saved, (await lists.ReactivateAsync(spec, a1, TestDb.Admin)).Status);
        Assert.True((await t.Screens.LoadAsync(spec, a1))!.IsActive);
        var nav = await lists.NeighboursAsync(spec, new ListQuery(), a1);
        Assert.True(nav.Count >= 2);
    }

    [Fact]
    public async Task The_product_page_shows_its_stock_in_each_warehouse_and_hides_the_purchase_price_without_view_cost()
    {
        using var t = new TestDb();
        int id;
        await using (var db = t.CreateDbContext())
        {
            var p = new Products { ProductCode = "P1", ProductName = "زيت", SellingPrice = 30, PurchasePrice = 20, CurrentQuantity = 12 };
            db.Products.Add(p);
            await db.SaveChangesAsync();
            id = p.ProductID;
            db.InventoryTransactions.Add(new InventoryTransactions { ProductID = id, WarehouseID = 1, TransactionTypeID = 8, Quantity = 12,
                                                                     UnitCost = 20, TransactionDate = Today, EmployeeID = 1 });
            await db.SaveChangesAsync();
        }
        var svc = new ProductRecordService(t);
        var head = (await svc.HeaderAsync(id, false))!;
        Assert.Equal(("P1", 30m, true), (head.ProductCode, head.SellingPrice, head.IsActive));
        var stock = await svc.StockAsync(id, false, null);
        Assert.Equal(12m, stock.Single(s => s.WarehouseID == 1).Quantity);
        Assert.Equal(12m, stock.Single(s => s.WarehouseID == 1).Available);
        Assert.All(await svc.StockAsync(id, false, 1), s => Assert.Equal(1, s.WarehouseID));
        var (units, prices) = await svc.PricesAsync(id, false, showCost: false);
        Assert.All(units, u => Assert.Null(u.PurchasePrice));
        Assert.Empty(prices);
        var months = await svc.MonthsAsync(id, 12, null, Today);
        Assert.Equal(12, months.Count);
        Assert.All(months, m => Assert.Equal(0m, m.SoldQty));
    }
}

/// <summary>The API of docs/93: the user's own saved views and drafts under /me/, and the sales list page.</summary>
public class ErpComponentsApiTests
{
    [Fact]
    public async Task Views_drafts_and_the_sales_list_through_the_api()
    {
        using var host = new ApiHost();
        var c = await host.AdminAsync();
        var r = await c.PostAsJsonAsync("/api/v1/me/views/sales", new { name = "آجل", shared = false, content = new { tab = "credit", columns = new[] { "number" } } });
        Assert.Equal(System.Net.HttpStatusCode.OK, r.StatusCode);
        int id = (await r.Content.ReadFromJsonAsync<System.Text.Json.JsonElement>()).GetProperty("id").GetInt32();
        var list = await c.GetFromJsonAsync<System.Text.Json.JsonElement>("/api/v1/me/views/sales");
        Assert.Equal("credit", list[0].GetProperty("content").GetProperty("tab").GetString());
        Assert.Equal(System.Net.HttpStatusCode.UnprocessableEntity,
                     (await c.PostAsJsonAsync("/api/v1/me/views/sales", new { name = "", shared = false, content = new { } })).StatusCode);
        Assert.Equal(System.Net.HttpStatusCode.NoContent, (await c.DeleteAsync($"/api/v1/me/views/{id}")).StatusCode);
        Assert.Equal(System.Net.HttpStatusCode.NoContent, (await c.PutAsJsonAsync("/api/v1/me/drafts/SALE/new", new { content = "{}" })).StatusCode);
        Assert.Equal(1, (await c.GetFromJsonAsync<System.Text.Json.JsonElement>("/api/v1/me/drafts")).GetArrayLength());
        Assert.Equal(System.Net.HttpStatusCode.NoContent, (await c.DeleteAsync("/api/v1/me/drafts/SALE/new")).StatusCode);
        var page = await c.GetFromJsonAsync<System.Text.Json.JsonElement>("/api/v1/sales-invoices/list?period=all&size=10");
        Assert.Equal(0, page.GetProperty("total").GetInt32());
        Assert.Equal(5, page.GetProperty("tabs").GetArrayLength());
    }
}
