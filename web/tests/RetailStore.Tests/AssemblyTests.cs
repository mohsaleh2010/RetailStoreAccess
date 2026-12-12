using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modAssembly (module 13 of docs/69, docs/123): the case of TestAssembly - a kit of 2 x A (average 4) and 1 x B
/// (average 1.5), 10 pieces of each: the estimated cost 9.5, 5 pieces can be made; an order of 3 issues 6 A and 3 B and receives
/// 3 kits at 9.5 (components cost 28.5), the value of the warehouse does not change; unposted, every figure goes back - with the
/// messages of Access in their order.</summary>
public class AssemblyTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public AssemblyService Assembly => new(Db, Db.Permissions);
        public int Kit, PartA, PartB;

        public Store()
        {
            Kit = Product("TEST-ASM-K", "TEST طقم", 0, 0);
            PartA = Product("TEST-ASM-A", "TEST مكوّن أ", 10, 4);
            PartB = Product("TEST-ASM-B", "TEST مكوّن ب", 10, 1.5m);
        }

        private int Product(string code, string name, decimal qty, decimal avg)
        {
            using var db = Db.CreateDbContext();
            var p = new Products { ProductCode = code, ProductName = name, SellingPrice = 20, PurchasePrice = avg, AverageCost = avg,
                                   CurrentQuantity = qty, TrackStock = true, IsActive = true };
            db.Add(p);
            db.SaveChanges();
            if (qty > 0)
            {
                db.InventoryTransactions.Add(new InventoryTransactions { ProductID = p.ProductID, TransactionTypeID = 8, Quantity = qty,
                                                                         UnitCost = avg, WarehouseID = 1 });
                db.SaveChanges();
            }
            return p.ProductID;
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_rules_are_those_of_the_python_mirror()
    {
        Assert.Equal(6m, AssemblyService.LineQty(2, 3));
        Assert.Equal(0.75m, AssemblyService.LineQty(0.25m, 3));
        Assert.Equal(33.3333m, AssemblyService.UnitCostOf(100, 3));
        Assert.Equal(0m, AssemblyService.UnitCostOf(10, 0));
        Assert.Equal(5m, AssemblyService.Buildable([(2m, 10m), (1m, 10m)]));
        Assert.Equal(0m, AssemblyService.Buildable([(2m, 10m), (1m, -3m)]));
        Assert.Equal(0m, AssemblyService.Buildable([]));
        var bom = new Dictionary<int, List<int>> { [1] = [2], [2] = [3] };
        Assert.True(AssemblyService.Contains(bom, 1, 3));
        Assert.False(AssemblyService.Contains(bom, 3, 1));
    }

    [Fact]
    public async Task An_assembly_order_issues_the_components_and_receives_the_product_at_their_cost_as_in_access()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        Assert.Equal("اختر الصنف المجمَّع (صنف يتابع المخزون).",
                     (await s.Assembly.SetComponentAsync(a, 0, new ComponentRequest(s.PartA, 1))).Message);
        Assert.Equal("اختر المكوّن (صنف يتابع المخزون).", (await s.Assembly.SetComponentAsync(a, s.Kit, new ComponentRequest(0, 1))).Message);
        Assert.Equal("لا يكون الصنف مكوّنًا لنفسه.", (await s.Assembly.SetComponentAsync(a, s.Kit, new ComponentRequest(s.Kit, 1))).Message);
        Assert.Equal("كمية المكوّن أكبر من صفر.", (await s.Assembly.SetComponentAsync(a, s.Kit, new ComponentRequest(s.PartA, 0))).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Assembly.SetComponentAsync(a, s.Kit, new ComponentRequest(s.PartA, 1))).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Assembly.SetComponentAsync(a, s.Kit, new ComponentRequest(s.PartA, 2))).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Assembly.SetComponentAsync(a, s.Kit, new ComponentRequest(s.PartB, 1))).Status);
        Assert.Equal("المكوّن يدخل في تجميعه الصنف المجمَّع نفسه، فلا يكون مكوّنًا له.",
                     (await s.Assembly.SetComponentAsync(a, s.PartA, new ComponentRequest(s.Kit, 1))).Message);

        var bom = (await s.Assembly.BomAsync(s.Kit, 1, false))!;
        Assert.Equal(2, bom.Lines.Count);
        Assert.Equal(2m, bom.Lines.Single(l => l.ComponentID == s.PartA).Quantity);
        Assert.Equal((9.5m, 5m), (bom.EstCost, bom.Buildable));
        Assert.Contains(await s.Assembly.BomsAsync(false), b => b.ProductID == s.Kit && b.Components == 2);

        Assert.Equal("الكمية المطلوب تجميعها أكبر من صفر.",
                     (await s.Assembly.SaveAsync(a, 0, new AssemblyRequest(s.Kit, 0, 1))).Message);
        Assert.Equal("عرّف مكونات الصنف أولًا.", (await s.Assembly.SaveAsync(a, 0, new AssemblyRequest(s.PartA, 1, 1))).Message);
        var saved = await s.Assembly.SaveAsync(a, 0, new AssemblyRequest(s.Kit, 3, 1, "TEST"));
        Assert.Equal(SaveStatus.Saved, saved.Status);
        Assert.StartsWith("ASM-", saved.Number);
        int id = saved.Id;
        Assert.Equal("أمر التجميع ليس مُرحَّلًا.", (await s.Assembly.UnpostAsync(a, id)).Message);
        var draft = (await s.Assembly.GetAsync(id, false))!;
        Assert.Equal([6m, 3m], draft.Lines.OrderBy(l => l.LineNumber).Select(l => l.Quantity).ToArray());

        Assert.Equal(SaveStatus.Saved, (await s.Assembly.PostAsync(a, id)).Status);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal(4m, (await db.Products.SingleAsync(p => p.ProductID == s.PartA)).CurrentQuantity);
            Assert.Equal(7m, (await db.Products.SingleAsync(p => p.ProductID == s.PartB)).CurrentQuantity);
            var kit = await db.Products.SingleAsync(p => p.ProductID == s.Kit);
            Assert.Equal((3m, 9.5m), (kit.CurrentQuantity, kit.AverageCost));
            var o = await db.AssemblyOrders.SingleAsync(x => x.AssemblyID == id);
            Assert.Equal(("POSTED", 28.5m, 9.5m), (o.Status, o.ComponentsCost, o.UnitCost));
            var moves = await db.InventoryTransactions.Where(t => t.ReferenceType == "ASSEMBLY" && t.ReferenceID == id).ToListAsync();
            Assert.Equal(3, moves.Count);
            Assert.Equal(0m, moves.Sum(t => t.Quantity * t.UnitCost));
            Assert.Equal(2, moves.Count(t => t.TransactionTypeID == AssemblyService.TtAssemblyIssue));
        }
        Assert.Equal("يُحذف أمر التجميع غير المرحَّل فقط. ألغِ ترحيله أولًا.", (await s.Assembly.DeleteAsync(a, id)).Message);
        Assert.Equal("أمر التجميع غير موجود أو تم ترحيله.", (await s.Assembly.SaveAsync(a, id, new AssemblyRequest(s.Kit, 2, 1))).Message);

        Assert.Equal(SaveStatus.Saved, (await s.Assembly.UnpostAsync(a, id)).Status);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal((10m, 4m), await db.Products.Where(p => p.ProductID == s.PartA).Select(p => ValueTuple.Create(p.CurrentQuantity, p.AverageCost)).SingleAsync());
            Assert.Equal(0m, (await db.Products.SingleAsync(p => p.ProductID == s.Kit)).CurrentQuantity);
            Assert.False(await db.InventoryTransactions.AnyAsync(t => t.ReferenceType == "ASSEMBLY"));
            Assert.Equal("DRAFT", (await db.AssemblyOrders.SingleAsync(x => x.AssemblyID == id)).Status);
        }
        Assert.Equal(SaveStatus.Saved, (await s.Assembly.DeleteAsync(a, id)).Status);
        Assert.Empty(await s.Assembly.ListAsync(s.Kit, false));

        var line = (await s.Assembly.BomAsync(s.Kit, 1, false))!.Lines.First();
        Assert.Equal(SaveStatus.Saved, (await s.Assembly.RemoveComponentAsync(a, line.ComponentLineID)).Status);
        Assert.Single((await s.Assembly.BomAsync(s.Kit, 1, false))!.Lines);
    }

    [Fact]
    public async Task Posting_more_than_the_free_stock_asks_or_refuses_as_in_access()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        await s.Assembly.SetComponentAsync(a, s.Kit, new ComponentRequest(s.PartA, 2));
        var saved = await s.Assembly.SaveAsync(a, 0, new AssemblyRequest(s.Kit, 6, 1));
        var r = await s.Assembly.PostAsync(a, saved.Id);
        Assert.NotEqual(SaveStatus.Saved, r.Status);
        Assert.Equal("DRAFT", (await s.Assembly.GetAsync(saved.Id, false))!.Header.Status);
    }
}
