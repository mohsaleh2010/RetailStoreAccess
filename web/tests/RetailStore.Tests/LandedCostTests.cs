using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modLandedCost (module 6 of docs/69, docs/122): the allocation and the stock part against tools/landed_cost_reference.py,
/// and the case of TestLandedCost - 10 pieces on hand at 5, a purchase of 20 pieces worth 100, freight 40 and VAT 6: half of the
/// share stays on the stock (the average 5 -> 7), half goes to the cost of sales, the service supplier owes 46; unposted, every
/// figure goes back - with the messages in their order.</summary>
public class LandedCostTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public LandedCostService Costs => new(Db, Db.Permissions);
        public int Product, Supplier, Purchase;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var p = new Products { ProductCode = "TEST-LC", ProductName = "TEST مستورد", SellingPrice = 12, PurchasePrice = 5, AverageCost = 5,
                                   CurrentQuantity = 10, TrackStock = true };
            var s = new Suppliers { SupplierName = "TEST شاحن", IsActive = true };
            db.AddRange(p, s);
            db.SaveChanges();
            Product = p.ProductID;
            Supplier = s.SupplierID;
            db.InventoryTransactions.Add(new InventoryTransactions { ProductID = Product, TransactionTypeID = 8, Quantity = 10, UnitCost = 5,
                                                                     WarehouseID = 1 });
            var h = new PurchaseInvoices { InvoiceNumber = "TEST-LC-PUR", SupplierID = Supplier, EmployeeID = 1, PaymentType = "CREDIT" };
            db.Add(h);
            db.SaveChanges();
            Purchase = h.PurchaseInvoiceID;
            db.Add(new PurchaseInvoiceDetails { PurchaseInvoiceID = Purchase, LineNumber = 1, ProductID = Product, Quantity = 20, UnitCost = 5,
                                                NetAmount = 100, LineTotal = 100, VATRate = 0 });
            db.SaveChanges();
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_allocation_and_the_stock_part_are_those_of_the_python_mirror()
    {
        Assert.Equal([33.33m, 66.67m], LandedCostService.Allocate([100m, 200m], 100m));
        Assert.Equal([50m, 50m], LandedCostService.Allocate([1m, 1m], 100m));
        Assert.Equal(20m, LandedCostService.StockPart(40m, 20m, 10m));
        Assert.Equal(40m, LandedCostService.StockPart(40m, 20m, 25m));
        Assert.Equal(0m, LandedCostService.StockPart(40m, 20m, 0m));
        Assert.Equal(7m, LandedCostService.NewAverage(5m, 20m, 10m));
    }

    [Fact]
    public async Task Landed_costs_raise_the_average_on_hand_and_go_back_when_unposted_as_in_access()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        Assert.Equal("اختر فاتورة الشراء.", (await s.Costs.SaveAsync(a, 0, new LandedCostRequest(0, s.Supplier, null, "VALUE"))).Message);
        Assert.Equal("اختر مورد الخدمة (الشاحن أو المخلّص أو الجمارك).",
                     (await s.Costs.SaveAsync(a, 0, new LandedCostRequest(s.Purchase, 0, null, "VALUE"))).Message);
        Assert.Equal("اختر طريقة التوزيع: بالقيمة أو بالكمية.",
                     (await s.Costs.SaveAsync(a, 0, new LandedCostRequest(s.Purchase, s.Supplier, null, "X"))).Message);
        var saved = await s.Costs.SaveAsync(a, 0, new LandedCostRequest(s.Purchase, s.Supplier, "F-1", "VALUE", ForeignTax: 6));
        Assert.Equal(SaveStatus.Saved, saved.Status);
        Assert.StartsWith("LC-", saved.Number);
        int id = saved.Id;

        Assert.Equal("أضف تكاليف الشحن أو الجمارك أو التخليص أولًا.", (await s.Costs.PostAsync(a, id)).Message);
        Assert.Equal("اختر نوع التكلفة.", (await s.Costs.AddChargeAsync(a, id, new LandedChargeRequest("X", 40))).Message);
        Assert.Equal("المبلغ أكبر من صفر.", (await s.Costs.AddChargeAsync(a, id, new LandedChargeRequest("FREIGHT", 0))).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Costs.AddChargeAsync(a, id, new LandedChargeRequest("FREIGHT", 40, "TEST"))).Status);
        Assert.Equal("المستند ليس مُرحَّلًا.", (await s.Costs.UnpostAsync(a, id)).Message);

        var draft = (await s.Costs.GetAsync(id, false))!;
        Assert.Equal((40m, 6m, 46m), (draft.Header.ChargesAmount, draft.Header.Tax, draft.Header.TotalAmount));
        Assert.Equal(40m, Assert.Single(draft.Lines).Allocated);

        var posted = await s.Costs.PostAsync(a, id);
        Assert.Equal(SaveStatus.Saved, posted.Status);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal(7m, (await db.Products.SingleAsync(p => p.ProductID == s.Product)).AverageCost);
            Assert.Equal(46m, (await db.Suppliers.SingleAsync(x => x.SupplierID == s.Supplier)).CurrentBalance);
            var moves = await db.InventoryTransactions.Where(t => t.ReferenceType == "LANDED_COST" && t.ReferenceID == id).ToListAsync();
            Assert.Equal(2, moves.Count);
            Assert.Equal(20m, moves.Sum(t => t.Quantity * t.UnitCost));
            var line = await db.LandedCostLines.SingleAsync(x => x.LandedCostID == id);
            Assert.Equal((10m, 20m, 20m, 5m, 7m), (line.OnHandQty, line.StockPart, line.CostPart, line.AvgBefore, line.AvgAfter));
        }
        Assert.Equal("يُحذف المستند غير المرحَّل فقط. ألغِ ترحيله أولًا.", (await s.Costs.DeleteAsync(a, id)).Message);

        Assert.Equal(SaveStatus.Saved, (await s.Costs.UnpostAsync(a, id)).Status);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal(5m, (await db.Products.SingleAsync(p => p.ProductID == s.Product)).AverageCost);
            Assert.Equal(0m, (await db.Suppliers.SingleAsync(x => x.SupplierID == s.Supplier)).CurrentBalance);
            Assert.False(await db.InventoryTransactions.AnyAsync(t => t.ReferenceType == "LANDED_COST"));
            Assert.Equal("DRAFT", (await db.LandedCosts.SingleAsync(x => x.LandedCostID == id)).Status);
        }
        Assert.Equal(SaveStatus.Saved, (await s.Costs.DeleteAsync(a, id)).Status);
        Assert.Empty(await s.Costs.ListAsync(s.Purchase, false));
    }
}
