using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modAttachments (module 17 of docs/69, docs/126): the case of TestAttachments - the name and extension of a file, the
/// checks in their order with the messages of Access, a file kept in Base64 and read back the same, the number of the document of
/// the day, the largest size of the settings, a delete by its owner or SETTINGS only, and the audit without the content.</summary>
public class AttachmentTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public AttachmentService Attachments => new(Db, Db.Permissions);
        public ActingUser Manager = TestDb.Admin, Cashier = TestDb.Admin;
        public int Supplier, Purchase;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var mgr = new Employees { EmployeeName = "TEST مدير المرفقات", Username = "test_att_mgr", RoleID = 2, IsActive = true };
            var cashier = new Employees { EmployeeName = "TEST كاشير المرفقات", Username = "test_att_cash", RoleID = 3, IsActive = true };
            var s = new Suppliers { SupplierName = "TEST مورد المرفقات" };
            db.AddRange(mgr, cashier, s);
            db.SaveChanges();
            var p = new PurchaseInvoices { InvoiceNumber = "PUR-TEST-1", SupplierID = s.SupplierID, InvoiceDate = DateTime.Today, EmployeeID = 1,
                                           PaymentType = "CASH" };
            db.Add(p);
            db.SaveChanges();
            Manager = new ActingUser(mgr.EmployeeID, "TEST");
            Cashier = new ActingUser(cashier.EmployeeID, "TEST");
            (Supplier, Purchase) = (s.SupplierID, p.PurchaseInvoiceID);
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_rules_are_those_of_the_python_mirror()
    {
        Assert.Equal("فاتورة 15.pdf", AttachmentService.FileNameOf(@"C:\docs\x\فاتورة 15.pdf"));
        Assert.Equal("c.png", AttachmentService.FileNameOf("a/b/c.png"));
        Assert.Equal("pdf", AttachmentService.Extension("Scan.Invoice.PDF"));
        Assert.Equal("", AttachmentService.Extension("README"));
        Assert.Equal("", AttachmentService.Extension(".env"));
        Assert.True(AttachmentService.ExtensionOk("a.JPG"));
        Assert.False(AttachmentService.ExtensionOk("setup.exe"));
        Assert.False(AttachmentService.ExtensionOk("page.html"));
        Assert.Equal("application/pdf", AttachmentService.ContentTypeOf("x.pdf"));
        Assert.Equal("application/octet-stream", AttachmentService.ContentTypeOf("x"));
        string longName = new string('a', 300) + ".pdf";
        Assert.Equal(255, AttachmentService.FileNameOf(longName).Length);
        Assert.EndsWith(".pdf", AttachmentService.FileNameOf(longName));
        Assert.Equal("حجم الملف أكبر من الحد المسموح: 10 كيلوبايت.", AttachmentService.SizeMessage(10));
        Assert.Equal(12, AttachmentService.Kinds.Length);
    }

    [Fact]
    public async Task A_file_is_checked_kept_read_and_deleted_like_access()
    {
        using var s = new Store();
        var svc = s.Attachments;
        Assert.Equal("ليست لديك صلاحية المرفقات.", await svc.AttachProblemAsync(s.Cashier.EmployeeID, "SUPPLIER", s.Supplier, "a.pdf", 10));
        Assert.Equal("اختر نوع المستند.", await svc.AttachProblemAsync(1, "INVOICE", 1, "a.pdf", 10));
        Assert.Equal("اختر المستند أو السجل.", await svc.AttachProblemAsync(1, "SUPPLIER", 0, "a.pdf", 10));
        Assert.Equal("المستند أو السجل غير موجود.", await svc.AttachProblemAsync(1, "SUPPLIER", 999999, "a.pdf", 10));
        Assert.Equal("اختر الملف.", await svc.AttachProblemAsync(1, "SUPPLIER", s.Supplier, " ", 10));
        Assert.Equal("نوع الملف غير مسموح: صور وPDF ومستندات Word وExcel والنصوص فقط.",
                     await svc.AttachProblemAsync(1, "SUPPLIER", s.Supplier, "run.exe", 10));
        Assert.Equal("الملف فارغ.", await svc.AttachProblemAsync(1, "SUPPLIER", s.Supplier, "a.pdf", 0));
        Assert.Equal("", await svc.AttachProblemAsync(1, "SUPPLIER", s.Supplier, "a.pdf", 2048 * 1024));
        Assert.Equal(AttachmentService.SizeMessage(2048), await svc.AttachProblemAsync(1, "SUPPLIER", s.Supplier, "a.pdf", 2048 * 1024 + 1));

        // the limit: SETTINGS, 10 to 10240 whole KB
        Assert.Equal("ليست لديك صلاحية الإعدادات.", (await svc.SaveLimitAsync(s.Manager, 100)).Message);
        Assert.Equal("الحد الأقصى للمرفق من 10 إلى 10240 كيلوبايت.", (await svc.SaveLimitAsync(TestDb.Admin, 5)).Message);
        Assert.Equal("الحد الأقصى للمرفق من 10 إلى 10240 كيلوبايت.", (await svc.SaveLimitAsync(TestDb.Admin, 10.5m)).Message);
        Assert.Equal(SaveStatus.Saved, (await svc.SaveLimitAsync(TestDb.Admin, 10)).Status);
        Assert.Equal(AttachmentService.SizeMessage(10), (await svc.AddAsync(s.Manager, "PURCHASE", s.Purchase, "big.pdf", new byte[10241], null)).Message);

        // kept in Base64 with the number of the document, read back the same
        byte[] content = "RetailStore"u8.ToArray();
        var r = await svc.AddAsync(s.Manager, "purchase".ToUpperInvariant(), s.Purchase, @"C:\scans\فاتورة المورد.PDF", content, " صورة الفاتورة ");
        Assert.Equal(SaveStatus.Saved, r.Status);
        await using (var db = s.Db.CreateDbContext())
        {
            var a = await db.Attachments.AsNoTracking().FirstAsync(x => x.AttachmentID == r.Id);
            Assert.Equal("UmV0YWlsU3RvcmU=", a.FileData);
            Assert.Equal(("PUR-TEST-1", "فاتورة المورد.PDF", "pdf", 11, "صورة الفاتورة"), (a.DocNumber, a.FileName, a.FileExt, a.FileSize, a.Description));
            Assert.True(await db.AuditLog.AnyAsync(l => l.ActionType == "ATTACHMENT_ADD" && l.RecordID == r.Id.ToString()));
        }
        var file = await svc.FileAsync(s.Manager.EmployeeID, r.Id);
        Assert.NotNull(file);
        Assert.Equal(content, file!.Content);
        Assert.Equal("application/pdf", file.ContentType);
        Assert.Null(await svc.FileAsync(s.Cashier.EmployeeID, r.Id));
        var list = await svc.ListAsync("PURCHASE", s.Purchase, false);
        Assert.Equal("PUR-TEST-1", Assert.Single(list).DocLabel);
        var party = await svc.AddAsync(s.Manager, "SUPPLIER", s.Supplier, "عقد.docx", [1, 2, 3], null);
        Assert.Equal("TEST مورد المرفقات", (await svc.ListAsync("SUPPLIER", s.Supplier, false))[0].DocLabel);
        Assert.Equal(new AttachmentSummary(1, 3, 10), await svc.SummaryAsync("SUPPLIER", s.Supplier));

        // a delete: its owner, or SETTINGS; the audit keeps the record without its content
        var mine = await svc.AddAsync(TestDb.Admin, "SUPPLIER", s.Supplier, "b.png", [9], null);
        Assert.Equal("يحذف المرفق من أضافه أو من يملك صلاحية الإعدادات.", (await svc.DeleteAsync(s.Manager, mine.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await svc.DeleteAsync(s.Manager, party.Id)).Status);
        Assert.Equal(SaveStatus.Saved, (await svc.DeleteAsync(TestDb.Admin, r.Id)).Status);
        Assert.Equal("المرفق غير موجود.", (await svc.DeleteAsync(TestDb.Admin, r.Id)).Message);
        await using (var db = s.Db.CreateDbContext())
        {
            var log = await db.AuditLog.AsNoTracking().Where(l => l.ActionType == "ATTACHMENT_DELETE" && l.RecordID == r.Id.ToString()).SingleAsync();
            var fields = await db.AuditChanges.AsNoTracking().Where(c => c.LogID == log.LogID).Select(c => c.FieldName).ToListAsync();
            Assert.Contains("FileName", fields);
            Assert.DoesNotContain("FileData", fields);
        }
    }
}
