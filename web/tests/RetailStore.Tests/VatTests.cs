using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Journal;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modVat (plan 8, batch 8G-2, docs/101): the cases of TestVatReturn - the boxes from the documents, the draft and its
/// overlap, the filing in order with its settlement entry, the carried credit, the payment and their undoing.</summary>
public class VatTests
{
    private static readonly DateTime Today = new(2026, 6, 15);

    private static VatService Service(TestDb db) => new(db, db.Permissions, new JournalService(db, new ServerViewJournalReader()));

    /// <summary>A cash sale of a standard line (net, VAT) and an expense with input VAT, on the day.</summary>
    private static void Documents(TestDb t, DateTime on, decimal saleNet, decimal expenseNet)
    {
        using var db = t.CreateDbContext();
        var p = db.Products.FirstOrDefault(x => x.ProductCode == "VAT1");
        if (p is null)
        {
            p = new Products { ProductCode = "VAT1", ProductName = "صنف", SellingPrice = 10, PurchasePrice = 5 };
            db.Add(p);
            db.SaveChanges();
        }
        var h = new SalesInvoices { InvoiceNumber = "TEST-" + on.Ticks, InvoiceDate = on, EmployeeID = 1, SubTotal = saleNet, Tax = saleNet * 0.15m,
                                    TotalAmount = saleNet * 1.15m, PaidAmount = saleNet * 1.15m };
        db.Add(h);
        db.SaveChanges();
        db.Add(new SalesInvoiceDetails { SalesInvoiceID = h.SalesInvoiceID, LineNumber = 1, ProductID = p.ProductID, Quantity = 1, UnitPrice = saleNet,
                                         NetAmount = saleNet, Tax = saleNet * 0.15m, LineTotal = saleNet * 1.15m });
        db.Add(new Expenses { ExpenseNumber = "EXP-" + on.Ticks, ExpenseDate = on, ExpenseTypeID = 1, Amount = expenseNet, Tax = expenseNet * 0.15m,
                              TotalAmount = expenseNet * 1.15m, EmployeeID = 1 });
        db.SaveChanges();
    }

    [Fact]
    public async Task The_boxes_come_from_the_documents_of_the_period()
    {
        using var t = new TestDb();
        Documents(t, new DateTime(2026, 4, 10), 1000, 200);
        Documents(t, new DateTime(2026, 5, 10), 500, 0);
        await using var db = t.CreateDbContext();
        var d = await VatService.PeriodTotalsAsync(db, new DateTime(2026, 4, 1), new DateTime(2026, 4, 30));
        Assert.Equal((1000m, 150m, 200m, 30m), (d.SalesStdAmount, d.SalesStdVAT, d.PurchStdAmount, d.PurchStdVAT));
        var sa = VatService.BoxRows("SA", d with { Corrections = 5, CarriedCredit = 20 });
        Assert.Equal(16, sa.Count);
        Assert.Equal((1, "المبيعات الخاضعة للنسبة الأساسية (15%)", (decimal?)1000, (decimal?)150), (sa[0].Box, sa[0].Caption, sa[0].Amount, sa[0].Vat));
        Assert.Equal((decimal?)120, sa[12].Vat);                                       // box 13: due
        Assert.Equal(((decimal?)null, (decimal?)105), (sa[15].Amount, sa[15].Vat));     // box 16: 150 - 30 + 5 - 20
        var eg = VatService.BoxRows("EG", d);
        Assert.Equal(14, eg.Count);
        Assert.Equal(("PT", (decimal?)200), (eg[9].Kind, eg[9].Amount));
        Assert.Equal(("NET", (decimal?)120), (eg[13].Kind, eg[13].Vat));
        Assert.Equal((new DateTime(2026, 1, 1), new DateTime(2026, 3, 31)), VatService.QuickPeriod("LASTQUARTER", Today));
        Assert.Equal((new DateTime(2025, 10, 1), new DateTime(2025, 12, 31)), VatService.QuickPeriod("LASTQUARTER", new DateTime(2026, 2, 3)));
        Assert.Equal((new DateTime(2026, 5, 1), new DateTime(2026, 5, 31)), VatService.QuickPeriod("LASTMONTH", Today));
    }

    [Fact]
    public async Task A_return_is_drafted_filed_paid_and_undone_in_order()
    {
        using var t = new TestDb();
        var v = Service(t);
        var a = TestDb.Admin;
        Documents(t, new DateTime(2026, 4, 10), 1000, 200);   // net due 120
        Documents(t, new DateTime(2026, 5, 10), 100, 400);    // net 15 - 60 = -45: a credit

        Assert.Equal("نهاية الفترة قبل بدايتها.", (await v.SaveDraftAsync(a, new DateTime(2026, 4, 30), new DateTime(2026, 4, 1), 0, null)).Message);
        var (msg, april) = await v.SaveDraftAsync(a, new DateTime(2026, 4, 1), new DateTime(2026, 4, 30), 0, null);
        Assert.Equal("", msg);
        Assert.Equal("الفترة تتداخل مع الإقرار VAT-20260430.\nلكل فترة ضريبية إقرار واحد.",
                     (await v.SaveDraftAsync(a, new DateTime(2026, 4, 15), new DateTime(2026, 5, 15), 0, null)).Message);
        Assert.Equal("الرصيد الدائن المرحَّل لا يكون سالبًا.",
                     (await v.SaveDraftAsync(a, new DateTime(2026, 5, 1), new DateTime(2026, 5, 31), 0, -1)).Message);
        var (_, may) = await v.SaveDraftAsync(a, new DateTime(2026, 5, 1), new DateTime(2026, 5, 31), 0, null);

        // filed in order: May cannot be filed before... April, then not again; a day after its period, not after today
        Assert.Equal("يُعتمد الإقرار بعد انتهاء فترته: اختر تاريخًا بعد 2026/04/30.", await v.FileAsync(a, april, new DateTime(2026, 4, 30), "", Today));
        Assert.Equal("تاريخ الاعتماد بعد اليوم.", await v.FileAsync(a, april, Today.AddDays(1), "", Today));
        Assert.Equal("", await v.FileAsync(a, may, new DateTime(2026, 6, 10), "R-5", Today));
        Assert.Equal("يوجد إقرار معتمد بعد هذه الفترة (VAT-20260531): الإقرارات تُعتمد بالترتيب.",
                     await v.FileAsync(a, april, new DateTime(2026, 5, 10), "", Today));
        Assert.Equal("اكتب سبب إلغاء الاعتماد في الملاحظات.", await v.UnfileAsync(a, may, " "));
        Assert.Equal("", await v.UnfileAsync(a, may, "out of order"));
        Assert.Equal("", await v.FileAsync(a, april, new DateTime(2026, 5, 10), "R-4", Today));
        Assert.Equal("الإقرار غير موجود أو معتمد بالفعل.", await v.FileAsync(a, april, new DateTime(2026, 5, 10), "", Today));
        Assert.Equal("الإقرار معتمد: لا تتغير قيمه. ألغِ الاعتماد أولًا إن كان التغيير مقصودًا.",
                     (await v.SaveDraftAsync(a, new DateTime(2026, 4, 1), new DateTime(2026, 4, 30), 0, 0, april)).Message);
        Assert.Equal("تُحذف المسودة فقط. لإقرار معتمد استخدم «إلغاء الاعتماد» أولًا.", await v.DeleteDraftAsync(a, april));

        await using (var db = t.CreateDbContext())
        {
            var entry = await db.JournalEntries.SingleAsync(e => e.SourceType == "VAT_RETURN" && e.SourceID == april);
            var lines = await db.JournalLines.Where(l => l.EntryID == entry.EntryID).ToListAsync();
            Assert.Equal(150m, lines.Single(l => l.AccountCode == 2200).Debit);
            Assert.Equal(30m, lines.Single(l => l.AccountCode == 1500).Credit);
            Assert.Equal(120m, lines.Single(l => l.AccountCode == VatService.Settlement).Credit);
        }

        // the payment
        Assert.Equal("المبلغ المسدد بين 0.01 و 120.00.", await v.PayAsync(a, april, new DateTime(2026, 5, 20), 121, 1200, Today));
        Assert.Equal("تاريخ السداد قبل تاريخ اعتماد الإقرار (2026/05/10).", await v.PayAsync(a, april, new DateTime(2026, 5, 9), 120, 1200, Today));
        Assert.Equal("اختر حساب البنك الذي سُدِّدت منه الضريبة.", await v.PayAsync(a, april, new DateTime(2026, 5, 20), 120, 1300, Today));
        Assert.Equal("", await v.PayAsync(a, april, new DateTime(2026, 5, 20), 120, 1200, Today));
        Assert.Equal("الإقرار مسدد: ألغِ السداد أولًا.", await v.UnfileAsync(a, april, "x"));

        // May again: its credit carries to June; a credit is not paid
        Assert.Equal("", await v.FileAsync(a, may, new DateTime(2026, 6, 10), "R-5", Today));
        Assert.Equal("لا توجد ضريبة مستحقة للسداد في هذا الإقرار (الرصيد الدائن يُرحَّل للإقرار التالي).",
                     await v.PayAsync(a, may, Today, 1, 1200, Today));
        var (_, june) = await v.CalculateAsync(a, new DateTime(2026, 6, 1), new DateTime(2026, 6, 30), Today);
        Assert.NotNull(june);
        Assert.Equal((45m, -45m), (june!.Figures.CarriedCredit, june.Figures.Net));
        Assert.Null(june.VatReturnID);

        Assert.Equal("ألغِ اعتماد الإقرار اللاحق (VAT-20260531) أولًا: رصيده المرحَّل قد يعتمد على هذا الإقرار.",
                     await v.CancelPaymentAsync(a, april) + await v.UnfileAsync(a, april, "x"));
        Assert.Equal("لا يوجد سداد مسجل لهذا الإقرار.", await v.CancelPaymentAsync(a, april));
        var (_, shown) = await v.ShowAsync(april, Today);
        Assert.Equal(("FILED", "success", 0m, (decimal?)120), (shown!.Status, shown.InfoKind, shown.PaidSoFar, shown.PaidAmount));
        Assert.StartsWith("الإقرار VAT-20260430 معتمد في 2026/05/10، غير مسدد", shown.Info);
        await using (var db = t.CreateDbContext())
        {
            Assert.False(await db.JournalEntries.AnyAsync(e => e.SourceType == "VAT_PAYMENT"));
            Assert.Equal(["VAT_DRAFT", "VAT_EDIT", "VAT_FILE", "VAT_PAY", "VAT_UNFILE", "VAT_UNPAY"],
                         (await db.AuditLog.Where(l => l.ActionType.StartsWith("VAT_")).Select(l => l.ActionType).Distinct().ToListAsync()).Order());
        }
    }

    [Fact]
    public async Task The_permission_and_the_drift_follow_mod_vat()
    {
        using var t = new TestDb();
        var v = Service(t);
        Documents(t, new DateTime(2026, 4, 10), 1000, 200);
        int clerk;
        await using (var db = t.CreateDbContext())
        {
            var e = new Employees { EmployeeName = "TEST كاشير", Username = "vatclerk", RoleID = 3, IsActive = true };
            db.Add(e);
            await db.SaveChangesAsync();
            clerk = e.EmployeeID;
        }
        Assert.Equal("لا تملك صلاحية الإقرار الضريبي.",
                     (await v.SaveDraftAsync(new ActingUser(clerk, "TEST"), new DateTime(2026, 4, 1), new DateTime(2026, 4, 30), 0, null)).Message);
        var a = TestDb.Admin;
        var (_, id) = await v.SaveDraftAsync(a, new DateTime(2026, 4, 1), new DateTime(2026, 4, 30), 0, null);
        Assert.Equal("", await v.FileAsync(a, id, new DateTime(2026, 5, 2), "", Today));
        Documents(t, new DateTime(2026, 4, 20), 100, 0);                                     // a document after the filing
        var (_, shown) = await v.ShowAsync(id, Today);
        Assert.Contains("تغيرت ضريبة مستندات الفترة بعد الاعتماد بمقدار 15.00: أضفه في تصحيحات الإقرار التالي.", shown!.Info);
        Assert.Equal(120m, shown.Figures.NetDue);
        var (_, again) = await v.CalculateAsync(a, new DateTime(2026, 4, 1), new DateTime(2026, 4, 30), Today);
        Assert.Equal(id, again!.VatReturnID);
        Assert.Contains(VatService.CaptionsSA[0], VatService.BoxRows("SA", again.Figures).Select(b => b.Caption));
    }
}
