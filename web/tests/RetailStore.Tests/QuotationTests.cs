using System.Net;
using System.Net.Http.Json;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Sales;

namespace RetailStore.Tests;

/// <summary>modQuotations (customer quotations) in C# (plan 8, batch 8D-2, docs/95): the cases of TestQuotations.</summary>
public class QuotationTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public QuotationService Quotes => new(Db, Db.Permissions);
        public SalesOrderService Orders => new(Db, Db.Permissions);
        public int Product, Customer;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var c = new Customers { CustomerName = "TEST عميل العروض" };
            var p = new Products { ProductCode = "TEST-QT-P", ProductName = "TEST صنف العروض", SellingPrice = 23, PurchasePrice = 8 };
            db.AddRange(c, p);
            db.SaveChanges();
            (Product, Customer) = (p.ProductID, c.CustomerID);
        }

        public async Task StockInAsync(decimal qty, decimal cost)
        {
            await using var db = Db.CreateDbContext();
            await SalesService.ApplyStockMovementAsync(db, TestDb.Admin, Product, qty, 2, cost, "MANUAL", 0, "TEST", 1, recalcAverage: true);
        }

        public async Task<Quotations> RowAsync(int id)
        {
            await using var db = Db.CreateDbContext();
            return await db.Quotations.AsNoTracking().FirstAsync(q => q.QuotationID == id);
        }

        /// <summary>A draft of the customer with one line, issued.</summary>
        public async Task<int> IssuedAsync(decimal qty, decimal price)
        {
            var q = await Quotes.CreateAsync(TestDb.Admin, Request(Customer, new QuotationLineInput(null, Product, qty, price)));
            Assert.Equal(SaveStatus.Saved, q.Status);
            Assert.Equal(SaveStatus.Saved, (await Quotes.IssueAsync(TestDb.Admin, q.Id)).Status);
            return q.Id;
        }

        public void Dispose() => Db.Dispose();
    }

    private static QuotationRequest Request(int customer, params QuotationLineInput[] lines) =>
        new(customer, DateTime.Today.AddDays(QuotationService.ValidDays), "TEST شروط", "TEST", lines);

    [Fact]
    public async Task A_quotation_is_issued_by_the_invoice_engine_and_invoiced_at_its_prices()
    {
        using var s = new Store();
        await s.StockInAsync(10, 6);
        var q = await s.Quotes.CreateAsync(TestDb.Admin, Request(s.Customer, new QuotationLineInput(null, s.Product, 3, 0)));
        Assert.Equal(SaveStatus.Saved, q.Status);
        Assert.StartsWith("QT-", q.Number);
        var view = (await s.Quotes.QuotationAsync(q.Id, false))!;
        Assert.Equal((23m, "DRAFT"), (view.Lines[0].UnitPrice, view.State));      // a price of 0 takes QuotationDefaultPrice
        Assert.Equal("أصدر العرض أولًا.", (await s.Quotes.ToOrderAsync(TestDb.Admin, q.Id)).Message);

        Assert.Equal(SaveStatus.Saved, (await s.Quotes.IssueAsync(TestDb.Admin, q.Id)).Status);
        Assert.Equal("يُصدر العرض وهو مسودة.", (await s.Quotes.IssueAsync(TestDb.Admin, q.Id)).Message);
        view = (await s.Quotes.QuotationAsync(q.Id, false))!;
        await using (var db = s.Db.CreateDbContext())
        {
            var settings = await SettingsReader.ReadAsync(db);
            var calc = InvoiceCalculator.Calc([new CalcLineIn(3, 23, 0, settings.VATRate)], 0, settings.PricesIncludeVAT);
            Assert.Equal((calc.Taxable, calc.Tax, calc.Total), (view.SubTotal, view.Tax, view.TotalAmount));
            Assert.Equal((calc.Lines[0].Net, calc.Lines[0].Tax, calc.Lines[0].Total), (view.Lines[0].NetAmount, view.Lines[0].Tax, view.Lines[0].LineTotal));
        }
        Assert.Equal("تُعدَّل أسطر المسودة فقط. أعد العرض لمسودة أولًا.",
                     (await s.Quotes.SaveLinesAsync(TestDb.Admin, q.Id, [new QuotationLineInput(null, s.Product, 1, 23)])).Message);
        Assert.Equal("اختر دفع الفاتورة: نقدي أو آجل.", (await s.Quotes.InvoiceAsync(TestDb.Admin, q.Id, "")).Message);

        var sale = await s.Quotes.InvoiceAsync(TestDb.Admin, q.Id, "CREDIT");
        Assert.Equal(SaveStatus.Saved, sale.Status);
        var row = await s.RowAsync(q.Id);
        Assert.Equal(("INVOICED", sale.InvoiceID), (row.Status, row.SalesInvoiceID));
        Assert.Equal(view.TotalAmount, sale.Total);
        Assert.Equal("تحوّل هذا العرض من قبل.", (await s.Quotes.InvoiceAsync(TestDb.Admin, q.Id, "CASH")).Message);
        Assert.Equal("تحوّل العرض أو رُفض من قبل.", (await s.Quotes.RejectAsync(TestDb.Admin, q.Id)).Message);

        await using var check = s.Db.CreateDbContext();
        var inv = await check.SalesInvoices.AsNoTracking().FirstAsync(i => i.SalesInvoiceID == sale.InvoiceID);
        Assert.Equal("عرض السعر " + q.Number, inv.Notes);
        foreach (var action in new[] { "QUOTATION_NEW", "QUOTATION_ISSUE", "QUOTATION_INVOICE", "SALE" })
        {
            Assert.True(await check.AuditLog.AnyAsync(a => a.ActionType == action), action);
        }
    }

    [Fact]
    public async Task An_order_made_from_a_quotation_gives_it_back_when_deleted()
    {
        using var s = new Store();
        int id = await s.IssuedAsync(2, 20);
        var o = await s.Quotes.ToOrderAsync(TestDb.Admin, id);
        Assert.Equal(SaveStatus.Saved, o.Status);
        Assert.StartsWith("SO-", o.Number);
        var row = await s.RowAsync(id);
        Assert.Equal(("ORDERED", (int?)o.Id), (row.Status, row.SalesOrderID));
        var order = (await s.Orders.OrderAsync(o.Id, false))!;
        Assert.Equal(("DRAFT", 20m, 2m), (order.Status, order.Lines[0].UnitPrice, order.Lines[0].Quantity));
        Assert.Equal("تحوّل هذا العرض من قبل.", (await s.Quotes.ToOrderAsync(TestDb.Admin, id)).Message);

        Assert.Equal(SaveStatus.Saved, (await s.Orders.DeleteAsync(TestDb.Admin, o.Id)).Status);
        row = await s.RowAsync(id);
        Assert.Equal(("ISSUED", (int?)null), (row.Status, row.SalesOrderID));
    }

    [Fact]
    public async Task An_expired_quotation_is_not_converted_but_copied()
    {
        using var s = new Store();
        int id = await s.IssuedAsync(1, 23);
        await using (var db = s.Db.CreateDbContext())
        {
            var q = await db.Quotations.FirstAsync(x => x.QuotationID == id);
            q.ValidUntil = DateTime.Today.AddDays(-1);
            await db.SaveChangesAsync();
        }
        Assert.Equal("EXPIRED", (await s.Quotes.QuotationAsync(id, false))!.State);
        Assert.Equal("ISSUED", (await s.RowAsync(id)).Status);                     // computed, never stored
        Assert.Contains(await s.Quotes.QuotationsAsync("EXPIRED", false), r => r.QuotationID == id);
        Assert.DoesNotContain(await s.Quotes.QuotationsAsync("ISSUED", false), r => r.QuotationID == id);
        const string expired = "انتهت صلاحية العرض. أنشئ منه عرضًا جديدًا («عرض جديد منه») وأصدره.";
        Assert.Equal(expired, (await s.Quotes.ToOrderAsync(TestDb.Admin, id)).Message);
        Assert.Equal(expired, (await s.Quotes.InvoiceAsync(TestDb.Admin, id, "CASH")).Message);

        Assert.Equal("تاريخ الصلاحية مضى.", (await s.Quotes.CopyAsync(TestDb.Admin, id, DateTime.Today.AddDays(-1))).Message);
        var copy = await s.Quotes.CopyAsync(TestDb.Admin, id, DateTime.Today.AddDays(QuotationService.ValidDays));
        Assert.Equal(SaveStatus.Saved, copy.Status);
        var view = (await s.Quotes.QuotationAsync(copy.Id, false))!;
        Assert.Equal(("DRAFT", 23m, 1m, "TEST شروط"), (view.Status, view.Lines[0].UnitPrice, view.Lines[0].Quantity, view.Terms));
        Assert.Equal("اختر العرض.", (await s.Quotes.CopyAsync(TestDb.Admin, 999999, DateTime.Today)).Message);
    }

    [Fact]
    public async Task Reject_unissue_and_delete_follow_the_state()
    {
        using var s = new Store();
        Assert.Equal("اختر العميل.", (await s.Quotes.CreateAsync(TestDb.Admin, Request(0))).Message);
        Assert.Equal("اكتب تاريخ صلاحية العرض («ساري حتى»).",
                     (await s.Quotes.CreateAsync(TestDb.Admin, new QuotationRequest(s.Customer, null, null, null, []))).Message);
        var empty = await s.Quotes.CreateAsync(TestDb.Admin, Request(s.Customer));
        Assert.Equal("أضف الأصناف وكمياتها أولًا.", (await s.Quotes.IssueAsync(TestDb.Admin, empty.Id)).Message);
        Assert.Equal("الكمية أكبر من صفر.",
                     (await s.Quotes.SaveLinesAsync(TestDb.Admin, empty.Id, [new QuotationLineInput(null, s.Product, 0, 5)])).Message);
        Assert.Equal("يعود للمسودة العرض الصادر الذي لم يتحوّل.", (await s.Quotes.UnissueAsync(TestDb.Admin, empty.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Quotes.DeleteAsync(TestDb.Admin, empty.Id)).Status);

        int id = await s.IssuedAsync(1, 23);
        Assert.Equal("تُحذف المسودة فقط. العرض الصادر يُرفض بدل حذفه.", (await s.Quotes.DeleteAsync(TestDb.Admin, id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Quotes.UnissueAsync(TestDb.Admin, id)).Status);
        Assert.Equal("DRAFT", (await s.RowAsync(id)).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Quotes.IssueAsync(TestDb.Admin, id)).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Quotes.RejectAsync(TestDb.Admin, id)).Status);
        Assert.Equal("REJECTED", (await s.RowAsync(id)).Status);
        Assert.Equal("العرض غير موجود أو رفضه العميل.", (await s.Quotes.ToOrderAsync(TestDb.Admin, id)).Message);

        await using var db = s.Db.CreateDbContext();
        foreach (var action in new[] { "QUOTATION_DELETE", "QUOTATION_UNISSUE", "QUOTATION_REJECT" })
        {
            Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == action), action);
        }
    }

    [Fact]
    public async Task Another_price_needs_price_override_and_an_invoice_needs_the_pos()
    {
        using var s = new Store();
        int clerk;
        await using (var db = s.Db.CreateDbContext())
        {
            var role = new Roles { RoleCode = "QTE", RoleName = "عروض" };
            db.Roles.Add(role);
            await db.SaveChangesAsync();
            db.RolePermissions.Add(new RolePermissions { RoleID = role.RoleID, PermissionKey = "QUOTATIONS" });
            var e = new Employees { EmployeeName = "عروض", Username = "q1", RoleID = role.RoleID };
            db.Employees.Add(e);
            await db.SaveChangesAsync();
            clerk = e.EmployeeID;
        }
        var user = new ActingUser(clerk, "TEST");
        var q = await s.Quotes.CreateAsync(user, Request(s.Customer, new QuotationLineInput(null, s.Product, 1, 19)));
        Assert.Equal(SaveStatus.Saved, q.Status);
        Assert.Equal("في العرض سعر يختلف عن سعر العميل، ولا تملك صلاحية تعديل سعر البيع.", (await s.Quotes.IssueAsync(user, q.Id)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Quotes.SaveLinesAsync(user, q.Id, [new QuotationLineInput(null, s.Product, 1, 23)])).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Quotes.IssueAsync(user, q.Id)).Status);
        Assert.Equal("تحتاج صلاحيتي عروض الأسعار ونقطة البيع.", (await s.Quotes.InvoiceAsync(user, q.Id, "CASH")).Message);
    }

    [Fact]
    public async Task The_quotations_api_names_its_operations()
    {
        using var host = new ApiHost();
        var client = await host.AdminAsync();
        int customer, product;
        await using (var db = host.Db.CreateDbContext())
        {
            var c = new Customers { CustomerName = "TEST عميل API العروض" };
            var p = new Products { ProductCode = "TEST-QT-API", ProductName = "TEST صنف API العروض", SellingPrice = 10 };
            db.AddRange(c, p);
            db.SaveChanges();
            (customer, product) = (c.CustomerID, p.ProductID);
        }
        var created = await client.PostAsJsonAsync("/api/v1/quotations",
            new { CustomerID = customer, ValidUntil = DateTime.Today.AddDays(7), Lines = new[] { new { ProductID = product, Quantity = 2, UnitPrice = 0 } } });
        Assert.Equal(HttpStatusCode.Created, created.StatusCode);
        var id = (await created.Content.ReadFromJsonAsync<RetailStore.Web.Api.PostedDocument>())!.Id;
        Assert.Equal(HttpStatusCode.NoContent, (await client.PostAsync($"/api/v1/quotations/{id}/issue", null)).StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await client.GetAsync("/api/v1/quotations?state=ISSUED")).StatusCode);
        Assert.Equal(HttpStatusCode.OK, (await client.GetAsync($"/api/v1/quotations/{id}")).StatusCode);
        var order = await client.PostAsync($"/api/v1/quotations/{id}/order", null);
        Assert.Equal(HttpStatusCode.Created, order.StatusCode);
        var refused = await client.PostAsync($"/api/v1/quotations/{id}/reject", null);
        Assert.Equal(HttpStatusCode.UnprocessableEntity, refused.StatusCode);
    }
}
