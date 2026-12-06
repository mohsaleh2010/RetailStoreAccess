using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Data.Services;
using RetailStore.Domain.Common;

namespace RetailStore.Tests;

/// <summary>modOpening (plan 8, batch 8G-3, docs/102): the cases of TestOpeningBalances - the start-up date before the first document,
/// the general accounts against 3900, a customer's balance, the opening stock posted on the start-up date and taken back, the Excel
/// import and its template.</summary>
public class OpeningTests
{
    private static readonly DateTime Start = new(2026, 1, 1);

    private static OpeningService Service(TestDb db) => new(db, db.Permissions, new JournalService(db, new ServerViewJournalReader()));

    private static int Product(TestDb t, string code, decimal cost = 4)
    {
        using var db = t.CreateDbContext();
        var p = new Products { ProductCode = code, ProductName = "صنف " + code, Barcode = "B" + code, SellingPrice = 10, PurchasePrice = cost };
        db.Add(p);
        db.SaveChanges();
        return p.ProductID;
    }

    [Fact]
    public async Task The_rules_of_the_start_up_date_and_the_accounts()
    {
        using var t = new TestDb();
        var o = Service(t);
        var a = TestDb.Admin;
        await using (var db = t.CreateDbContext())
        {
            Assert.Equal("رصيد العملاء يُدخل في قسم «العملاء»: رصيد لكل عميل.", await OpeningService.AccountProblemAsync(db, 1300));
            Assert.Equal("رصيد المخزون يُدخل في قسم «المخزون»: كمية وتكلفة لكل صنف.", await OpeningService.AccountProblemAsync(db, 140002));
            Assert.Equal("حساب إجمالي الأرصدة الافتتاحية هو مقابل كل الأرصدة، ولا يُدخل له رصيد.", await OpeningService.AccountProblemAsync(db, 3900));
            Assert.Equal("رصيد الصندوق يُدخل في قسم «الصناديق».", await OpeningService.AccountProblemAsync(db, 110001));
            Assert.Equal("رصيد البنك يُدخل في قسم «البنوك».", await OpeningService.AccountProblemAsync(db, 120001));
            Assert.Equal("اختر الحساب.", await OpeningService.AccountProblemAsync(db, null));
        }
        Assert.Equal("حساب إجمالي الأرصدة الافتتاحية (3900): الرصيد صفر، الأرصدة الافتتاحية متوازنة.", OpeningService.TotalText(0));
        Assert.StartsWith("حساب إجمالي الأرصدة الافتتاحية (3900): رصيده 1,000.00 دائن.\n", OpeningService.TotalText(-1000));

        // nothing before the date; then not after the first document
        Assert.Equal("احفظ تاريخ بدء التشغيل أولًا.", await o.SaveAccountLineAsync(a, 0, 3100, 1000, 0, null));
        Assert.Equal("أدخل تاريخ بدء التشغيل.", await o.SaveDateAsync(a, null));
        await using (var db = t.CreateDbContext())
        {
            db.Add(new Expenses { ExpenseNumber = "EXP-1", ExpenseDate = new DateTime(2026, 2, 10), ExpenseTypeID = 1, Amount = 10, TotalAmount = 10,
                                  EmployeeID = 1 });
            db.SaveChanges();
        }
        Assert.Equal("تاريخ بدء التشغيل لا يكون بعد أول مستند (2026/02/10).", await o.SaveDateAsync(a, new DateTime(2026, 3, 1)));
        Assert.Equal("", await o.SaveDateAsync(a, Start));

        var choice = (await o.AccountChoicesAsync(false)).First(c => c.AccountCode != 1300);
        Assert.DoesNotContain(await o.AccountChoicesAsync(false), c => c.AccountCode is 1300 or 2100 or 3900 or 1400);
        Assert.Equal("اكتب المبلغ في المدين أو في الدائن فقط.", await o.SaveAccountLineAsync(a, 0, choice.AccountCode, 100, 50, null));
        Assert.Equal("اكتب المبلغ في المدين أو في الدائن فقط.", await o.SaveAccountLineAsync(a, 0, choice.AccountCode, 0, 0, null));
        Assert.Equal("", await o.SaveAccountLineAsync(a, 0, choice.AccountCode, 1000, 0, "رأس المال"));
        var line = Assert.Single(await o.AccountLinesAsync(false));
        Assert.Equal((choice.AccountCode, 1000m, "رأس المال"), (line.AccountCode, line.Debit, line.LineText));

        var totals = await o.TotalsAsync(a, false);
        Assert.Equal(Start, totals.OpeningDate);
        Assert.Equal(-1000m, totals.Total);                                     // 3900 credited against the debit line
        Assert.Contains(totals.Sources, s => s.SourceType == "ACCOUNT_OPENING" && s.Credit == 1000);

        Assert.Equal("", await o.DeleteAccountLineAsync(a, line.OpeningLineID));
        Assert.Empty(await o.AccountLinesAsync(false));
        Assert.Equal(0m, (await o.TotalsAsync(a, false)).Total);
        await using (var db = t.CreateDbContext())
        {
            var actions = await db.AuditLog.Select(x => x.ActionType).ToListAsync();
            Assert.Contains("OPENING_DATE", actions);
            Assert.Contains("OPENING_DELETE", actions);
        }
    }

    [Fact]
    public async Task A_customer_balance_moves_its_current_balance()
    {
        using var t = new TestDb();
        var o = Service(t);
        var a = TestDb.Admin;
        Assert.Equal("", await o.SaveDateAsync(a, Start));
        int id;
        await using (var db = t.CreateDbContext())
        {
            var c = new Customers { CustomerName = "عميل افتتاحي", CurrentBalance = 30 };
            db.Add(c);
            db.SaveChanges();
            id = c.CustomerID;
        }
        Assert.Equal("", await o.SavePartyBalanceAsync(a, "CUSTOMERS", id, 500));
        var row = (await o.PartiesAsync("CUSTOMERS", false)).Single(r => r.Id == id);
        Assert.Equal((500m, "عليه (مدين)", (decimal?)530), (row.OpeningBalance, row.Side, row.CurrentBalance));
        Assert.Equal("", await o.SavePartyBalanceAsync(a, "CUSTOMERS", id, -200));
        row = (await o.PartiesAsync("CUSTOMERS", false)).Single(r => r.Id == id);
        Assert.Equal((-200m, "له (دائن)", (decimal?)-170), (row.OpeningBalance, row.Side, row.CurrentBalance));
        Assert.Equal("مدين (لنا)", OpeningService.SideOf("BANKS", 1));
    }

    [Fact]
    public async Task The_opening_stock_is_posted_on_the_start_up_date_and_taken_back()
    {
        using var t = new TestDb();
        var o = Service(t);
        var a = TestDb.Admin;
        int p1 = Product(t, "OS1"), p2 = Product(t, "OS2", 6);
        Assert.Equal("احفظ تاريخ بدء التشغيل أولًا.", await o.SaveStockLineAsync(a, 0, p1, 1, 10, 4));
        Assert.Equal("", await o.SaveDateAsync(a, Start));
        Assert.Equal("الكمية والتكلفة لا تكونان سالبتين.", await o.SaveStockLineAsync(a, 0, p1, 1, -1, 4));
        Assert.Equal("", await o.SaveStockLineAsync(a, 0, p1, 1, 10, 4));
        Assert.Equal("الصنف موجود في سطر آخر لنفس المخزن.", await o.SaveStockLineAsync(a, 0, p1, 1, 5, 4));

        var (msg, added) = await o.FillStockAsync(a);
        Assert.Equal("", msg);
        Assert.True(added >= 1);
        var line2 = (await o.StockLinesAsync(false)).Single(l => l.ProductID == p2);
        Assert.Equal((0m, 6m), (line2.Quantity, line2.UnitCost));
        Assert.Equal("", await o.SaveStockLineAsync(a, line2.OpeningStockID, p2, 1, 3, 6));

        var (postMsg, posted, skipped) = await o.PostStockAsync(a);
        Assert.Equal("", postMsg);
        Assert.Equal((2, 0), (posted, skipped));
        Assert.Equal(("لا توجد أسطر بكمية لم تُرحَّل.", 0, 0), await o.PostStockAsync(a));
        await using (var db = t.CreateDbContext())
        {
            var move = await db.InventoryTransactions.SingleAsync(m => m.ProductID == p1);
            Assert.Equal((OpeningService.TtOpening, Start, 10m), (move.TransactionTypeID, move.TransactionDate.Date, move.Quantity));
            var prod = await db.Products.SingleAsync(x => x.ProductID == p1);
            Assert.Equal((10m, 4m), (prod.CurrentQuantity, prod.AverageCost));
        }
        var l1 = (await o.StockLinesAsync(false)).Single(l => l.ProductID == p1);
        Assert.True(l1.Posted);
        Assert.Equal(40m, l1.Value);
        Assert.Equal("هذا الرصيد مرحّل. لتعديله ألغِ ترحيله بزر الحذف في سطره، ثم عدّله ورحّله من جديد.",
                     await o.SaveStockLineAsync(a, l1.OpeningStockID, p1, 1, 12, 4));
        Assert.Equal(40m + 18m, (await o.TotalsAsync(a, false)).Sources.Where(s => s.SourceType == "STOCK_MOVE").Sum(s => s.Credit));

        // taken back (the move goes, the line stays to edit), then deleted
        Assert.Equal("", await o.DeleteStockLineAsync(a, l1.OpeningStockID));
        await using (var db = t.CreateDbContext())
        {
            Assert.False(await db.InventoryTransactions.AnyAsync(m => m.ProductID == p1));
            var prod = await db.Products.SingleAsync(x => x.ProductID == p1);
            Assert.Equal((0m, 0m), (prod.CurrentQuantity, prod.AverageCost));
        }
        Assert.False((await o.StockLinesAsync(false)).Single(l => l.ProductID == p1).Posted);
        Assert.Equal("", await o.DeleteStockLineAsync(a, l1.OpeningStockID));
        Assert.DoesNotContain(await o.StockLinesAsync(false), l => l.ProductID == p1);
        await using (var db = t.CreateDbContext())
        {
            var actions = await db.AuditLog.Select(x => x.ActionType).ToListAsync();
            Assert.Contains("OPENING_STOCK_POST", actions);
            Assert.Contains("OPENING_STOCK_UNPOST", actions);
            Assert.Contains("OPENING_STOCK_DELETE", actions);
            Assert.Contains("OPENING_STOCK_FILL", actions);
        }
    }

    [Fact]
    public async Task The_excel_import_and_its_template()
    {
        using var t = new TestDb();
        var o = Service(t);
        var a = TestDb.Admin;
        int p1 = Product(t, "IM1"), p2 = Product(t, "IM2", 7);
        Assert.Equal("", await o.SaveDateAsync(a, Start));

        // the template: the titles, then the products waiting, in the columns the import reads
        var rows = await o.TemplateRowsAsync(false);
        Assert.Contains(rows, r => (string?)r[0] == "IM2" && (decimal?)r[3] == 7m);
        byte[] file = XlsxSheet.Write(OpeningService.TemplateTitles, rows, true);
        var read = XlsxSheet.Read(new MemoryStream(file));
        Assert.Equal(OpeningService.TemplateTitles, read[0]);
        Assert.Equal(rows.Count + 1, read.Count);
        var im2 = read.Single(r => r[0] == "IM2");
        Assert.Equal(("7", "0"), (im2[3], im2[2]));

        // the owner fills it: code, name, quantity, cost, warehouse
        var sheet = new List<IReadOnlyList<string>>
        {
            OpeningService.TemplateTitles,
            new[] { "IM1", "x", "12", "3.5", "" },
            new[] { "BIM2", "x", "4", "", "" },            // by barcode, the cost of the product
            new[] { "NOPE", "x", "1", "1", "" },
            new[] { "IM1", "x", "-1", "1", "" },
            new[] { "", "", "", "", "" },
        };
        string summary = await o.ImportStockAsync(a, sheet, "test.xlsx");
        Assert.Equal("أُضيف 2 صنفًا، وعُدّل 0.\nلم يُؤخذ 1 سطرًا: كمية غير صحيحة، أو صنف له حركات، أو رصيده مرحّل.\n1 كودًا غير موجود:  NOPE",
                     summary);
        var lines = await o.StockLinesAsync(false);
        Assert.Equal((12m, 3.5m), lines.Where(l => l.ProductID == p1).Select(l => (l.Quantity, l.UnitCost)).Single());
        Assert.Equal((4m, 7m), lines.Where(l => l.ProductID == p2).Select(l => (l.Quantity, l.UnitCost)).Single());

        // a sheet of code, quantity, cost: updated
        summary = await o.ImportStockAsync(a, [new[] { "code", "qty", "cost" }, new[] { "IM1", "20", "3" }], "b.xlsx");
        Assert.Equal("أُضيف 0 صنفًا، وعُدّل 1.", summary);
        Assert.Equal("الملف يحتاج عمودين على الأقل: الكود والكمية، ثم التكلفة.", await o.ImportStockAsync(a, [new[] { "code" }], "c.xlsx"));
        Assert.Equal(1, XlsxSheet.ColumnIndex("B7", 0));
        Assert.Equal("AA", XlsxSheet.ColumnName(26));
    }
}
