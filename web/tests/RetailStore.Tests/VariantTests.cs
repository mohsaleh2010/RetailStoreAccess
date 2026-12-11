using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modVariants (module 11 of docs/69, docs/120): the sizes and colours typed against the Python mirror (Vectors.Variants), and
/// the cases of TestVariants - a model without stock gets two sizes x two colours (four products with their own codes, names and the
/// price of the model), the model becomes inactive, a pair already there is skipped, a variant or a product with stock refused, one
/// price for every variant - with the messages in their order. A product without sizes and colours is untouched.</summary>
public class VariantTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public VariantService Variants => new(Db, Db.Permissions);
        public int Model, Plain;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var m = new Products { ProductCode = "TEST-VAR", ProductName = "TEST قميص", ProductNameEn = "TEST shirt", SellingPrice = 100,
                                   PurchasePrice = 60 };
            var p = new Products { ProductCode = "TEST-PLAIN", ProductName = "TEST صنف بلا مقاسات", SellingPrice = 10, PurchasePrice = 6,
                                   CurrentQuantity = 5, AverageCost = 6 };
            db.AddRange(m, p);
            db.SaveChanges();
            (Model, Plain) = (m.ProductID, p.ProductID);
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_sizes_and_colours_typed_are_those_of_the_python_mirror()
    {
        foreach (var (sizes, colors, pairs) in Vectors.Variants)
        {
            var made = VariantService.Values(sizes).Count + VariantService.Values(colors).Count == 0
                ? []
                : VariantService.Pairs(VariantService.Values(sizes), VariantService.Values(colors)).Select(x => x.Size + "|" + x.Color).ToArray();
            Assert.Equal(pairs, made);
        }
        Assert.Equal("TS-03", VariantService.Code("TS", 3));
        Assert.Equal(30, VariantService.Code(new string('A', 40), 12).Length);
        Assert.Equal("قميص - M", VariantService.Name("قميص", "M", ""));
    }

    [Fact]
    public async Task Variants_are_made_from_a_model_as_in_access()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        Assert.Equal("اختر الصنف.", (await s.Variants.GenerateAsync(a, 0, "S", "")).Message);
        Assert.Equal("اكتب المقاسات أو الألوان: مفصولة بفاصلة أو سطر لكل منها.", (await s.Variants.GenerateAsync(a, s.Model, " ", ",")).Message);
        Assert.Equal("المقاس أطول من 20 حرفًا: " + new string('X', 21), (await s.Variants.GenerateAsync(a, s.Model, new string('X', 21), "")).Message);
        Assert.Equal("للصنف رصيد في المخزون: تُعمل المقاسات والألوان لصنف بلا رصيد، فالموديل لا يُباع.",
                     (await s.Variants.GenerateAsync(a, s.Plain, "S", "")).Message);

        var r = await s.Variants.GenerateAsync(a, s.Model, "S, M", "أحمر\nأزرق");
        Assert.Equal((SaveStatus.Saved, 4), (r.Status, r.Id));
        var rows = await s.Variants.VariantsAsync(s.Model, false);
        Assert.Equal(4, rows.Count);
        Assert.Contains(rows, v => v.ProductCode == "TEST-VAR-01" && v.ProductName == "TEST قميص - S - أحمر" && v.SellingPrice == 100);
        Assert.All(rows, v => Assert.True(v.IsActive));
        Assert.Equal("TEST shirt - S - أحمر", (await s.Variants.VariantsAsync(s.Model, true)).First(v => v.ProductCode == "TEST-VAR-01").ProductName);

        using (var db = s.Db.CreateDbContext())
        {
            var model = await db.Products.FirstAsync(p => p.ProductID == s.Model);
            Assert.True(model.HasVariants);
            Assert.False(model.IsActive);
            Assert.False((await db.Products.FirstAsync(p => p.ProductID == s.Plain)).HasVariants);
        }

        r = await s.Variants.GenerateAsync(a, s.Model, "S, L", "أحمر");
        Assert.Equal((SaveStatus.Saved, 1), (r.Status, r.Id));
        Assert.Contains(await s.Variants.VariantsAsync(s.Model, false), v => v.ProductCode == "TEST-VAR-05" && v.VariantSize == "L");
        Assert.Equal("كل هذه المقاسات والألوان موجودة للموديل.", (await s.Variants.GenerateAsync(a, s.Model, "s", "أحمر")).Message);
        int variantId = (await s.Variants.VariantsAsync(s.Model, false)).First().ProductID;
        Assert.Equal("هذا الصنف مقاس أو لون لموديل آخر: اختر الموديل نفسه.", (await s.Variants.GenerateAsync(a, variantId, "XL", "")).Message);
        Assert.Equal(s.Model, await s.Variants.ModelOfAsync(variantId));

        Assert.Equal("الصنف ليس له مقاسات وألوان.", (await s.Variants.ApplyPriceAsync(a, s.Plain, 50)).Message);
        Assert.Equal("اكتب سعر البيع.", (await s.Variants.ApplyPriceAsync(a, s.Model, 0)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Variants.ApplyPriceAsync(a, s.Model, 120)).Status);
        Assert.All(await s.Variants.VariantsAsync(s.Model, false), v => Assert.Equal(120m, v.SellingPrice));
        var models = await s.Variants.ModelsAsync(false);
        Assert.Equal(s.Model, models[0].ProductID);
        Assert.Equal(5, models[0].Variants);
        Assert.DoesNotContain(models, m => m.ProductID == variantId);
    }
}
