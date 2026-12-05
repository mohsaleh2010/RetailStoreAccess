using System.Net;
using System.Net.Http.Json;
using System.Text.Json;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modStockDocs (stock issue and receipt vouchers) and the stock count of modPurchases in C# (plan 8, batch 8C-1,
/// docs/92): the cases of TestStockDocs and the count of TestPurchases.</summary>
public class StockDocTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public StockDocService Docs => new(Db, Db.Permissions);
        public int Product, Party, Other, Category;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var category = new Categories { CategoryName = "TEST أدوات" };
            db.Add(category);
            db.SaveChanges();
            var p = new Products { ProductCode = "TEST-SD-P", Barcode = "6281111", ProductName = "TEST صنف السندات", SellingPrice = 20, CategoryID = category.CategoryID };
            var other = new Products { ProductCode = "TEST-SD-Q", ProductName = "TEST صنف آخر", SellingPrice = 5, CategoryID = category.CategoryID,
                                       PurchasePrice = 3 };
            var party = new StockParties { PartyCode = "TEST-SP", PartyName = "TEST صالة الإنتاج", PartyType = "PRODUCTION" };
            db.AddRange(p, other, party);
            db.SaveChanges();
            (Product, Other, Party, Category) = (p.ProductID, other.ProductID, party.StockPartyID, category.CategoryID);
        }

        /// <summary>PostManualStock: 10 in at 6.</summary>
        public async Task StockInAsync(int productId, decimal qty, decimal cost)
        {
            await using var db = Db.CreateDbContext();
            await SalesService.ApplyStockMovementAsync(db, TestDb.Admin, productId, qty, 2, cost, "MANUAL", 0, "TEST", 1, recalcAverage: true);
        }

        public async Task<(decimal Qty, decimal Avg)> ProductAsync(int productId)
        {
            await using var db = Db.CreateDbContext();
            var p = await db.Products.AsNoTracking().FirstAsync(x => x.ProductID == productId);
            return (p.CurrentQuantity, p.AverageCost);
        }

        public void Dispose() => Db.Dispose();
    }

    private static StockDocRequest Doc(string type, int party, params StockDocLineInput[] lines) => new(type, 1, party, "TEST", lines);

    [Fact]
    public async Task An_issue_leaves_at_the_average_cost_and_unposting_gives_the_goods_back()
    {
        using var s = new Store();
        await s.StockInAsync(s.Product, 10, 6);
        var r = await s.Docs.CreateDocumentAsync(TestDb.Admin, Doc("ISSUE", s.Party, new StockDocLineInput(s.Product, 4, 0)));
        Assert.Equal((SaveStatus.Saved, "SIS-000001"), (r.Status, r.Number));
        Assert.Equal(SaveStatus.Saved, (await s.Docs.PostDocumentAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal((6m, 6m), await s.ProductAsync(s.Product));
        var view = (await s.Docs.DocumentAsync(r.Id, false))!;
        Assert.Equal(("POSTED", 24m, "TEST صالة الإنتاج"), (view.Status, view.DocValue, view.PartyName));
        await using (var db = s.Db.CreateDbContext())
        {
            var move = await db.InventoryTransactions.SingleAsync(t => t.ReferenceType == "STOCK_DOC");
            Assert.Equal((-4m, 6m, 11, "TEST صالة الإنتاج", "SIS-000001"), (move.Quantity, move.UnitCost, move.TransactionTypeID, move.Notes, move.ReferenceNumber));
            Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "STOCK_DOC_POST"));
        }
        Assert.Equal("تُحذف المسودة فقط. ألغِ ترحيل السند أولًا.", (await s.Docs.DeleteDocumentAsync(TestDb.Admin, r.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.UnpostDocumentAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal((10m, 6m), await s.ProductAsync(s.Product));
        Assert.Equal("DRAFT", (await s.Docs.DocumentAsync(r.Id, false))!.Status);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.DeleteDocumentAsync(TestDb.Admin, r.Id)).Status);
        Assert.Null(await s.Docs.DocumentAsync(r.Id, false));
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "STOCK_DOC_DELETE"));
            Assert.Empty(await db.InventoryTransactions.Where(t => t.ReferenceType == "STOCK_DOC").ToListAsync());
        }
    }

    [Fact]
    public async Task A_receipt_at_its_cost_updates_the_average_and_unposting_takes_it_back()
    {
        using var s = new Store();
        await s.StockInAsync(s.Product, 10, 6);
        var r = await s.Docs.CreateDocumentAsync(TestDb.Admin, Doc("RECEIPT", s.Party, new StockDocLineInput(s.Product, 10, 10),
                                                                  new StockDocLineInput(s.Other, 2, 0)));
        Assert.Equal("SRC-000001", r.Number);
        // a receipt line typed at 0 starts from ReceiptDefaultCost: the average cost, else the purchase price
        Assert.Equal([10m, 3m], (await s.Docs.DocumentAsync(r.Id, false))!.Lines.Select(l => l.UnitCost));
        Assert.Equal(SaveStatus.Saved, (await s.Docs.PostDocumentAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal((20m, 8m), await s.ProductAsync(s.Product));
        Assert.Equal(SaveStatus.Saved, (await s.Docs.UnpostDocumentAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal((10m, 6m), await s.ProductAsync(s.Product));
    }

    [Fact]
    public async Task The_checks_and_messages_are_those_of_access()
    {
        using var s = new Store();
        await s.StockInAsync(s.Product, 10, 6);
        Assert.Equal("اختر نوع السند: صرف أو استلام.", (await s.Docs.CreateDocumentAsync(TestDb.Admin, Doc("X", s.Party))).Message);
        Assert.Equal("اختر الجهة.", (await s.Docs.CreateDocumentAsync(TestDb.Admin, Doc("ISSUE", 0))).Message);
        Assert.Equal("اختر المخزن.", (await s.Docs.CreateDocumentAsync(TestDb.Admin, Doc("ISSUE", s.Party) with { WarehouseID = 99 })).Message);
        Assert.Equal("الكمية أكبر من صفر.",
                     (await s.Docs.CreateDocumentAsync(TestDb.Admin, Doc("ISSUE", s.Party, new StockDocLineInput(s.Product, 0, 0)))).Message);
        Assert.Equal("تكلفة الوحدة لا تكون سالبة.",
                     (await s.Docs.CreateDocumentAsync(TestDb.Admin, Doc("RECEIPT", s.Party, new StockDocLineInput(s.Product, 1, -1)))).Message);
        var empty = await s.Docs.CreateDocumentAsync(TestDb.Admin, Doc("ISSUE", s.Party));
        Assert.Equal("أضف الأصناف وكمياتها أولًا.", (await s.Docs.PostDocumentAsync(TestDb.Admin, empty.Id)).Message);
        // not more than the stock of the warehouse
        var big = await s.Docs.CreateDocumentAsync(TestDb.Admin, Doc("ISSUE", s.Party, new StockDocLineInput(s.Product, 999, 0)));
        var refused = await s.Docs.PostDocumentAsync(TestDb.Admin, big.Id);
        Assert.NotEqual(SaveStatus.Saved, refused.Status);
        Assert.Equal("DRAFT", (await s.Docs.DocumentAsync(big.Id, false))!.Status);
        Assert.Equal("السند ليس مُرحَّلًا.", (await s.Docs.UnpostDocumentAsync(TestDb.Admin, big.Id)).Message);
        // a closed period
        await using (var db = s.Db.CreateDbContext())
        {
            (await db.Settings.FirstAsync()).ClosedThrough = DateTime.Today;
            await db.SaveChangesAsync();
        }
        var late = await s.Docs.CreateDocumentAsync(TestDb.Admin, Doc("ISSUE", s.Party, new StockDocLineInput(s.Product, 1, 0)));
        Assert.Contains("مقفلة", (await s.Docs.PostDocumentAsync(TestDb.Admin, late.Id)).Message);
    }

    [Fact]
    public async Task A_count_turns_its_differences_into_adjustments_and_keeps_one_open_count_per_warehouse()
    {
        using var s = new Store();
        await s.StockInAsync(s.Product, 10, 6);
        await s.StockInAsync(s.Other, 5, 3);
        var c = await s.Docs.CreateCountAsync(TestDb.Admin, s.Category, "TEST", 1);
        Assert.Equal((SaveStatus.Saved, "CNT-00001"), (c.Status, c.Number));
        Assert.Equal("يوجد جرد مفتوح لهذا المخزن (CNT-00001). رحّله أو ألغه قبل بدء جرد جديد له.",
                     (await s.Docs.CreateCountAsync(TestDb.Admin, null, null, 1)).Message);
        var view = (await s.Docs.CountAsync(c.Id, false))!;
        Assert.Equal((2, 0, "OPEN"), (view.Summary.Lines, view.Summary.Counted, view.Status));
        Assert.Equal([10m, 5m], view.Lines.OrderBy(l => l.ProductCode).Select(l => l.SystemQuantity));
        // two scans and a typed quantity
        Assert.Equal(SaveStatus.Saved, (await s.Docs.ScanCountAsync(TestDb.Admin, c.Id, "6281111")).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.ScanCountAsync(TestDb.Admin, c.Id, "6*TEST-SD-P")).Status);
        Assert.Equal("لم يتم العثور على منتج بالباركود أو الكود: 000", (await s.Docs.ScanCountAsync(TestDb.Admin, c.Id, "000")).Message);
        var line = view.Lines.Single(l => l.ProductID == s.Product);
        Assert.Equal("الكمية الفعلية لا يمكن أن تكون سالبة.",
                     (await s.Docs.SetCountedAsync(TestDb.Admin, c.Id, [new StockCountEdit(line.StockCountDetailID, -1)])).Message);
        view = (await s.Docs.CountAsync(c.Id, false, differencesOnly: true))!;
        Assert.Equal((1, -3m, -18m), (view.Summary.Counted, view.Lines.Single().Difference, view.Summary.Net));
        var posted = await s.Docs.PostCountAsync(TestDb.Admin, c.Id);
        Assert.Equal((SaveStatus.Saved, "1|-18"), (posted.Status, posted.Message));
        Assert.Equal((7m, 6m), await s.ProductAsync(s.Product));
        Assert.Equal(5m, (await s.ProductAsync(s.Other)).Qty);       // not counted: unchanged
        Assert.Equal("الجرد غير موجود أو تم ترحيله أو إلغاؤه.", (await s.Docs.PostCountAsync(TestDb.Admin, c.Id)).Message);
        Assert.Equal("لا يمكن إلغاء جرد مُرحّل أو ملغى.", (await s.Docs.CancelCountAsync(TestDb.Admin, c.Id)).Message);
        await using var db = s.Db.CreateDbContext();
        var move = await db.InventoryTransactions.SingleAsync(t => t.ReferenceType == "STOCK_COUNT");
        Assert.Equal((-3m, 7, "CNT-00001"), (move.Quantity, move.TransactionTypeID, move.ReferenceNumber));
        Assert.Equal("POSTED", (await db.StockCounts.SingleAsync()).Status);
    }

    [Fact]
    public async Task A_count_reads_the_stock_of_its_warehouse_and_a_cancelled_count_changes_nothing()
    {
        using var s = new Store();
        await s.StockInAsync(s.Product, 10, 6);
        int branch;
        await using (var db = s.Db.CreateDbContext())
        {
            var w = new Warehouses { WarehouseName = "TEST فرع", WarehouseType = "BRANCH" };
            db.Add(w);
            await db.SaveChangesAsync();
            branch = w.WarehouseID;
        }
        await using (var db = s.Db.CreateDbContext())
        {
            await SalesService.ApplyStockMovementAsync(db, TestDb.Admin, s.Product, 4, 2, 6, "MANUAL", 0, "TEST", branch);
        }
        var c = await s.Docs.CreateCountAsync(TestDb.Admin, s.Category, null, branch);
        var line = (await s.Docs.CountAsync(c.Id, false))!.Lines.Single(l => l.ProductID == s.Product);
        Assert.Equal(4m, line.SystemQuantity);
        // a sale in the branch while counting: the refresh reads the branch, not the total of every warehouse
        await using (var db = s.Db.CreateDbContext())
        {
            await SalesService.ApplyStockMovementAsync(db, TestDb.Admin, s.Product, -1, 1, 6, "MANUAL", 0, "TEST", branch);
        }
        await s.Docs.SetCountedAsync(TestDb.Admin, c.Id, [new StockCountEdit(line.StockCountDetailID, 3)]);
        Assert.Equal(SaveStatus.Saved, (await s.Docs.RefreshCountAsync(TestDb.Admin, c.Id)).Status);
        line = (await s.Docs.CountAsync(c.Id, false))!.Lines.Single(l => l.ProductID == s.Product);
        Assert.Equal((3m, 0m), (line.SystemQuantity, line.Difference));
        Assert.Equal(SaveStatus.Saved, (await s.Docs.CancelCountAsync(TestDb.Admin, c.Id)).Status);
        Assert.Equal("اختر جردًا مفتوحًا أولًا.", (await s.Docs.ScanCountAsync(TestDb.Admin, c.Id, "6281111")).Message);
        Assert.Equal(13m, (await s.ProductAsync(s.Product)).Qty);
        Assert.Equal("لا توجد منتجات نشطة للجرد في هذا الاختيار.", (await s.Docs.CreateCountAsync(TestDb.Admin, 9999, null, 1)).Message);
    }

    [Fact]
    public async Task Vouchers_and_counts_through_the_api()
    {
        using var host = new ApiHost();
        var admin = await host.AdminAsync();
        int product, party;
        await using (var db = host.Db.CreateDbContext())
        {
            var p = new Products { ProductCode = "R1", Barcode = "628100", ProductName = "أرز", SellingPrice = 23, PurchasePrice = 10 };
            var sp = new StockParties { PartyCode = "P1", PartyName = "قسم", PartyType = "DEPARTMENT" };
            db.AddRange(p, sp);
            await db.SaveChangesAsync();
            (product, party) = (p.ProductID, sp.StockPartyID);
        }
        var made = await admin.PostAsJsonAsync("/api/v1/stock-documents", new
        {
            docType = "RECEIPT", warehouseID = 1, stockPartyID = party, lines = new[] { new { productID = product, quantity = 5, unitCost = 4 } },
        });
        Assert.Equal(HttpStatusCode.Created, made.StatusCode);
        int id = (await made.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("id").GetInt32();
        Assert.Equal(HttpStatusCode.NoContent, (await admin.PostAsync($"/api/v1/stock-documents/{id}/post", null)).StatusCode);
        var again = await admin.PostAsync($"/api/v1/stock-documents/{id}/post?lang=en", null);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, again.StatusCode);
        var view = await (await admin.GetAsync($"/api/v1/stock-documents/{id}")).Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal((20m, "POSTED"), (view.GetProperty("docValue").GetDecimal(), view.GetProperty("status").GetString()));
        var count = await admin.PostAsJsonAsync("/api/v1/stock-counts", new { warehouseID = 1 });
        Assert.Equal(HttpStatusCode.Created, count.StatusCode);
        int cid = (await count.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("id").GetInt32();
        Assert.Equal(HttpStatusCode.NoContent, (await admin.PostAsJsonAsync($"/api/v1/stock-counts/{cid}/scan", new { code = "4*628100" })).StatusCode);
        var posted = await (await admin.PostAsync($"/api/v1/stock-counts/{cid}/post", null)).Content.ReadFromJsonAsync<JsonElement>();
        Assert.Equal((1, -4m), (posted.GetProperty("adjustedLines").GetInt32(), posted.GetProperty("netValue").GetDecimal()));
        Assert.Single((await (await admin.GetAsync("/api/v1/stock-counts?status=POSTED")).Content.ReadFromJsonAsync<JsonElement>()).EnumerateArray());
    }
}
