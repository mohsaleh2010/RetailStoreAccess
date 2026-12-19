using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Lists;

namespace RetailStore.Tests;

/// <summary>Phase 8E (docs/95): the document lists of every kind (tabs, totals, cards, warehouse scope, previous / next), the record
/// page of a document (facts, lines, totals, related documents), the record page of a supplier and the cards of the stock page.</summary>
public class RedesignTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public PurchaseService Purchases => new(Db, Db.Permissions);
        public StockService Stock => new(Db, Db.Permissions);
        public DocumentListService Lists => new(Db);
        public DocumentRecordService Records => new(Db);
        public PartyRecordService Parties => new(Db);
        public int Supplier, Rice, Sugar, Branch;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var supplier = new Suppliers { SupplierName = "مورد الأرز", PaymentTermsDays = 15 };
            var rice = new Products { ProductCode = "R1", ProductName = "أرز", SellingPrice = 23, PurchasePrice = 10, AverageCost = 10,
                                      MinimumQuantity = 50 };
            var sugar = new Products { ProductCode = "S1", ProductName = "سكر", SellingPrice = 11.5m, PurchasePrice = 6 };
            var branch = new Warehouses { WarehouseName = "فرع الشمال", WarehouseType = "BRANCH" };
            db.AddRange(supplier, rice, sugar, branch);
            db.SaveChanges();
            (Supplier, Rice, Sugar, Branch) = (supplier.SupplierID, rice.ProductID, sugar.ProductID, branch.WarehouseID);
        }

        public void Dispose() => Db.Dispose();
    }

    private static PurchaseRequest Buy(int supplier, string type, decimal? paid, params PurchaseLine[] lines) =>
        new(supplier, null, null, type, 1, true, 0, paid, "", lines);

    private static ListQuery All(string tab = "") => new() { Period = Periods.All, Tab = tab };

    [Fact]
    public void Every_kind_names_a_form_its_routes_and_its_tabs()
    {
        Assert.Equal(15, DocumentKinds.All.Count);      // 8F-2 added the counts, the stock vouchers and the notes (docs/97)
        foreach (var k in DocumentKinds.All)
        {
            Assert.StartsWith("frm", k.Form);
            // a transfer between boxes is a cash voucher: its list is its own, its record page is the voucher's
            Assert.Equal((k.Key == DocumentKinds.CashTransfers ? "cash-vouchers" : k.ListRoute) + "/", k.RecordRoute);
            Assert.Equal("", k.Tabs[0].Key);
            if (k.Key != DocumentKinds.CashTransfers)   // the first tab of the transfers between boxes is the ones in transit
            {
                Assert.Null(k.Tabs[0].Where);
            }
            Assert.All(k.DefaultColumns, c => Assert.Contains(k.Columns, x => x.Key == c));
            Assert.Same(k, DocumentKinds.Of(k.Key));
        }
        Assert.Equal("purchases/7", DocumentRecordService.RouteOfSource("PURCHASE", 7));
        Assert.Equal("cash-vouchers/3", DocumentRecordService.RouteOfSource("CASH_RECEIVE", 3));
        Assert.Equal("stock-notes/4", DocumentRecordService.RouteOfSource("RECEIPT_NOTE", 4));
        Assert.Null(DocumentRecordService.RouteOfSource("ASSET_DEP", 1));
    }

    [Fact]
    public async Task Every_kind_lists_an_empty_database_without_error()
    {
        using var s = new Store();
        foreach (var k in DocumentKinds.All)
        {
            var r = await s.Lists.PageAsync(k.Key, All(), false, null, new DateTime(2026, 1, 1));
            Assert.Empty(r.Rows);
            Assert.Equal(k.Tabs.Count, r.Tabs.Count);
            Assert.Equal(k.Kpis.Count, r.Kpis.Count);
        }
    }

    [Fact]
    public async Task The_purchase_list_counts_its_tabs_totals_its_money_and_keeps_the_warehouse_scope()
    {
        using var s = new Store();
        var cash = await s.Purchases.PostPurchaseAsync(TestDb.Admin, Buy(s.Supplier, "CASH", null, new PurchaseLine(s.Rice, 10, 10)));
        var credit = await s.Purchases.PostPurchaseAsync(TestDb.Admin, Buy(s.Supplier, "CREDIT", 20, new PurchaseLine(s.Sugar, 10, 6)));
        var branch = await s.Purchases.PostPurchaseAsync(TestDb.Admin, Buy(s.Supplier, "CASH", null, new PurchaseLine(s.Rice, 1, 10)) with
                                                         { WarehouseID = s.Branch });
        Assert.All(new[] { cash, credit, branch }, r => Assert.Equal(SaveStatus.Saved, r.Status));

        var fiscal = new DateTime(2000, 1, 1);
        var page = await s.Lists.PageAsync(DocumentKinds.Purchases, All(), false, null, fiscal);
        Assert.Equal(3, page.Total);
        Assert.Equal([3, 2, 1, 1], page.Tabs.Select(t => t.Count));
        Assert.Equal(page.Rows.Sum(r => r.Amount), page.Totals["amount"]);
        Assert.Equal(1, (await s.Lists.PageAsync(DocumentKinds.Purchases, All("unpaid"), false, null, fiscal)).Total);

        // one warehouse: the list, the neighbours and the record page see only its documents
        var main = await s.Lists.PageAsync(DocumentKinds.Purchases, All(), false, 1, fiscal);
        Assert.Equal(2, main.Total);
        Assert.False(await s.Lists.VisibleAsync(DocumentKinds.Purchases, branch.InvoiceID, 1));
        Assert.True(await s.Lists.VisibleAsync(DocumentKinds.Purchases, branch.InvoiceID, null));
        var (prev, next, at, count) = await s.Lists.NeighboursAsync(DocumentKinds.Purchases, All(), cash.InvoiceID, 1, fiscal);
        Assert.Equal(2, count);
        Assert.Equal(2, at);
        Assert.Equal(credit.InvoiceID, prev);
        Assert.Null(next);
    }

    [Fact]
    public async Task A_purchase_record_shows_its_lines_totals_and_the_supplier_payment_beside_it()
    {
        using var s = new Store();
        var credit = await s.Purchases.PostPurchaseAsync(TestDb.Admin, Buy(s.Supplier, "CREDIT", 0, new PurchaseLine(s.Rice, 4, 10)));
        var pay = await s.Purchases.PostSupplierPaymentAsync(TestDb.Admin, new SupplierPaymentRequest(s.Supplier, 15, 1, ""));
        Assert.Equal(SaveStatus.Saved, pay.Status);

        var doc = await s.Records.LoadAsync(DocumentKinds.Purchases, credit.InvoiceID, false);
        Assert.NotNull(doc);
        Assert.Equal(credit.InvoiceNumber, doc.Number);
        Assert.Equal(s.Supplier, doc.PartyID);
        Assert.Equal("suppliers/" + s.Supplier, doc.PartyHref);
        Assert.Single(doc.Lines!.Rows);
        Assert.Equal(credit.Total, doc.Totals.Single(t => t.Grand).Value);
        Assert.Null(await s.Records.LoadAsync(DocumentKinds.Purchases, 999, false));

        var payment = await s.Records.LoadAsync(DocumentKinds.SupplierPayments, pay.InvoiceID, false);
        Assert.NotNull(payment);
        Assert.Equal(15, payment.Amount);

        var party = await s.Parties.LoadAsync(PartyRecordService.Supplier, s.Supplier, false, new DateTime(2000, 1, 1));
        Assert.NotNull(party);
        Assert.Equal("مورد الأرز", party.Name);
        Assert.Equal(credit.Total - 15, party.Balance);
        Assert.Contains(party.Documents, d => d.Route == "purchases/" + credit.InvoiceID);
        Assert.Contains(party.Documents, d => d.Route == "supplier-payments/" + pay.InvoiceID);
        Assert.Null(await s.Parties.LoadAsync(PartyRecordService.Supplier, 999, false, new DateTime(2000, 1, 1)));
    }

    [Fact]
    public async Task The_stock_cards_count_the_products_below_their_level_and_out_of_stock_and_hide_the_value_without_cost()
    {
        using var s = new Store();
        await s.Purchases.PostPurchaseAsync(TestDb.Admin, Buy(s.Supplier, "CASH", null, new PurchaseLine(s.Rice, 10, 10)));
        var all = await s.Stock.StockSummaryAsync(1, null);
        Assert.Equal(2, all.Products);
        Assert.Equal(2, all.Low);     // rice: 10 under its level of 50, sugar: none at its level of 0 (quantity <= level)
        Assert.Equal(1, all.Out);     // sugar: none
        using (var db = s.Db.CreateDbContext())
        {
            var rice = db.Products.Single(p => p.ProductID == s.Rice);
            Assert.Equal(rice.CurrentQuantity * rice.AverageCost, all.Value);
        }
        Assert.Null((await s.Stock.StockSummaryAsync(1, null, showCost: false)).Value);
        Assert.Equal(1, (await s.Stock.StockSummaryAsync(1, "سكر")).Products);
    }
}
