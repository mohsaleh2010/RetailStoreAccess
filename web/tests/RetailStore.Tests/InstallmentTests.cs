using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;
using RetailStore.Domain.Sales;

namespace RetailStore.Tests;

/// <summary>modInstallments (module 12 of docs/69, docs/115): the schedule against the Python mirror (Vectors.Installments), and the
/// cases of TestInstallments - a plan of 3 on a credit invoice of 900, collecting 400 pays the first instalment and part of the
/// second, no more than what is left, the delete gives the invoice its due date back - with the messages in their order.</summary>
public class InstallmentTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public InstallmentService Installments => new(Db, Db.Permissions);
        public int Customer, Invoice, Paid;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var c = new Customers { CustomerName = "TEST عميل تقسيط", AllowCredit = true, CurrentBalance = 950 };
            db.Add(c);
            db.SaveChanges();
            var inv = new SalesInvoices { InvoiceNumber = "TEST-INS-1", InvoiceDate = DateTime.Today.AddDays(-70), CustomerID = c.CustomerID,
                                          EmployeeID = 1, PaymentType = "CREDIT", TotalAmount = 1000, PaidAmount = 100, RemainingAmount = 900,
                                          DueDate = DateTime.Today.AddDays(-40) };
            var paid = new SalesInvoices { InvoiceNumber = "TEST-INS-2", InvoiceDate = DateTime.Today, CustomerID = c.CustomerID, EmployeeID = 1,
                                           PaymentType = "CREDIT", TotalAmount = 0.5m, RemainingAmount = 0.5m };
            db.AddRange(inv, paid);
            db.SaveChanges();
            (Customer, Invoice, Paid) = (c.CustomerID, inv.SalesInvoiceID, paid.SalesInvoiceID);
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_schedule_is_that_of_the_python_mirror()
    {
        foreach (var (financed, count, firstDue, interval, paid, lines) in Vectors.Installments)
        {
            var made = InstallmentSchedule.Lines(financed, count, firstDue, interval);
            Assert.Equal(lines.Select(l => (l.No, l.Due, l.Amount)), made.Select(l => (l.No, l.Due, l.Amount)));
            var parts = InstallmentSchedule.Parts(made, paid);
            Assert.Equal(lines.Select(l => (l.PaidPart, l.LeftPart)), parts.Select(p => (p.PaidPart, p.LeftPart)));
            Assert.Equal(financed, made.Sum(l => l.Amount));
        }
        Assert.Equal(500m, InstallmentSchedule.PlanPaid(500, 300, 300));
        var late = new InstallmentPart(1, DateTime.Today.AddDays(-3), 10, 4, 6);
        Assert.Equal((true, 3, "متأخر"), (late.IsLate(DateTime.Today), late.DaysLate(DateTime.Today), late.StateName(DateTime.Today)));
        Assert.Equal("مسدَّد", (late with { LeftPart = 0 }).StateName(DateTime.Today));
        Assert.Equal("مستحق اليوم", (late with { DueDate = DateTime.Today }).StateName(DateTime.Today));
    }

    [Fact]
    public async Task A_plan_is_made_collected_and_deleted_as_in_access()
    {
        using var s = new Store();
        var first = DateTime.Today.AddDays(-10);   // the first instalment late, the second coming
        InstallmentPlanRequest Req(int invoice, int count = 3, DateTime? due = null, int interval = 1) => new(invoice, count, due, interval, "TEST");

        // the messages of InstallmentPlanProblem, in their order
        Assert.Equal("اختر فاتورة البيع.", (await s.Installments.CreateAsync(TestDb.Admin, Req(0, due: first))).Message);
        Assert.Equal("عدد الأقساط من 1 إلى 120.", (await s.Installments.CreateAsync(TestDb.Admin, Req(s.Invoice, 121, first))).Message);
        Assert.Equal("الفترة بين الأقساط من 1 إلى 12 شهرًا.", (await s.Installments.CreateAsync(TestDb.Admin, Req(s.Invoice, 3, first, 13))).Message);
        Assert.Equal("أدخل تاريخ أول قسط.", (await s.Installments.CreateAsync(TestDb.Admin, Req(s.Invoice))).Message);
        Assert.Equal("مبلغ القسط أقل من 0.01: قلّل عدد الأقساط.",
                     (await s.Installments.CreateAsync(TestDb.Admin, Req(s.Paid, 120, DateTime.Today))).Message);
        Assert.Equal("تاريخ أول قسط لا يسبق تاريخ الفاتورة.",
                     (await s.Installments.CreateAsync(TestDb.Admin, Req(s.Invoice, 3, DateTime.Today.AddDays(-71)))).Message);
        Assert.Contains(await s.Installments.OpenInvoicesAsync(false), i => i.SalesInvoiceID == s.Invoice);

        var made = await s.Installments.CreateAsync(TestDb.Admin, Req(s.Invoice, 3, first));
        Assert.Equal((SaveStatus.Saved, "TEST-INS-1"), (made.Status, made.Number));
        Assert.Equal("للفاتورة «TEST-INS-1» جدول أقساط من قبل.", (await s.Installments.CreateAsync(TestDb.Admin, Req(s.Invoice, 3, first))).Message);
        Assert.DoesNotContain(await s.Installments.OpenInvoicesAsync(false), i => i.SalesInvoiceID == s.Invoice);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal(first.AddMonths(2), (await db.SalesInvoices.FindAsync(s.Invoice))!.DueDate);
        }

        var plan = (await s.Installments.PlanAsync(made.Id, false))!;
        Assert.Equal([300m, 300m, 300m], plan.Lines.Select(l => l.Amount));
        Assert.Equal((1, 300m, "متأخر"), (plan.Plan.LateCount, plan.Plan.LateAmount, plan.Plan.StatusName));
        Assert.Equal(300m, InstallmentService.DueNow(plan.Lines, DateTime.Today));
        Assert.Equal((1, 300m), await s.Installments.LateAsync());
        Assert.Single(await s.Installments.PlansAsync("LATE", s.Customer, false));
        Assert.Empty(await s.Installments.PlansAsync("DONE", null, false));

        // the messages of InstallmentCollectProblem, then 400 = the first instalment and 100 of the second
        Assert.Equal("اختر جدول الأقساط.", (await s.Installments.CollectAsync(TestDb.Admin, 0, 10, 1)).Message);
        Assert.Equal("المبلغ يجب أن يكون أكبر من صفر.", (await s.Installments.CollectAsync(TestDb.Admin, made.Id, 0, 1)).Message);
        Assert.Equal("الباقي من أقساط الجدول 900.00 فقط.", (await s.Installments.CollectAsync(TestDb.Admin, made.Id, 901, 1)).Message);
        Assert.Equal("اختر طريقة الدفع.", (await s.Installments.CollectAsync(TestDb.Admin, made.Id, 400, 0)).Message);
        var pay = await s.Installments.CollectAsync(TestDb.Admin, made.Id, 400, 1);
        Assert.Equal(SaveStatus.Saved, pay.Status);
        plan = (await s.Installments.PlanAsync(made.Id, false))!;
        Assert.Equal([0m, 200m, 300m], plan.Lines.Select(l => l.LeftPart));
        Assert.Equal((400m, 500m, 0, "جارٍ"), (plan.Plan.PaidAmount, plan.Plan.LeftAmount, plan.Plan.LateCount, plan.Plan.StatusName));
        Assert.Equal("الباقي من أقساط الجدول 500.00 فقط.", (await s.Installments.CollectAsync(TestDb.Admin, made.Id, 600, 1)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Installments.CollectAsync(TestDb.Admin, made.Id, 500, 1)).Status);
        plan = (await s.Installments.PlanAsync(made.Id, false))!;
        Assert.Equal("مكتمل", plan.Plan.StatusName);
        Assert.Equal("أقساط هذا الجدول سُدِّدت كلها.", (await s.Installments.CollectAsync(TestDb.Admin, made.Id, 1, 1)).Message);
        Assert.Single(await s.Installments.PlansAsync("DONE", null, false));

        // deleted: the invoice gets its due date back, the vouchers stay linked
        Assert.Equal(SaveStatus.Saved, (await s.Installments.DeleteAsync(TestDb.Admin, made.Id)).Status);
        Assert.Equal("اختر جدول الأقساط.", (await s.Installments.DeleteAsync(TestDb.Admin, made.Id)).Message);
        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Equal(DateTime.Today.AddDays(-40), (await db.SalesInvoices.FindAsync(s.Invoice))!.DueDate);
            Assert.Equal(900m, await db.CustomerAllocations.Where(a => a.SalesInvoiceID == s.Invoice).SumAsync(a => a.Amount));
            Assert.Empty(await db.InstallmentLines.ToListAsync());
            Assert.Equal(["INSTALLMENT_PLAN", "INSTALLMENT_PAY", "INSTALLMENT_PAY"],
                         await db.AuditLog.AsNoTracking().Where(a => a.ActionType == "INSTALLMENT_PLAN" || a.ActionType == "INSTALLMENT_PAY")
                                 .Where(a => a.ObjectName == "InstallmentPlans").OrderBy(a => a.LogID).Select(a => a.ActionType).ToListAsync());
            Assert.True(await db.AuditLog.AnyAsync(a => a.ActionType == "INSTALLMENT_DELETE"));
        }
    }

    [Fact]
    public void Two_dates_are_compared_by_the_audit_as_in_vba()
    {
        // modAudit.SameValue = (a = b): a changed date (the due date of an invoice with a plan) is a change, never an exception
        Assert.False(Audit.SameValue(new DateTime(2026, 1, 1), new DateTime(2026, 3, 1)));
        Assert.True(Audit.SameValue(new DateTime(2026, 1, 1), new DateTime(2026, 1, 1)));
        Assert.False(Audit.SameValue(new DateTime(2026, 1, 1), null));
    }

    [Fact]
    public async Task A_cashier_without_the_screen_is_refused()
    {
        using var s = new Store();
        int id;
        await using (var db = s.Db.CreateDbContext())
        {
            var e = new Employees { EmployeeName = "TEST كاشير تقسيط", Username = "testinst", RoleID = 3, IsActive = true };
            db.Add(e);
            await db.SaveChangesAsync();
            id = e.EmployeeID;
        }
        var cashier = new ActingUser(id, "TEST");
        Assert.NotEqual("", await s.Installments.OpenProblemAsync(id));
        var r = await s.Installments.CreateAsync(cashier, new InstallmentPlanRequest(s.Invoice, 3, DateTime.Today, 1, null));
        Assert.Equal(SaveStatus.Refused, r.Status);
        Assert.Equal(await s.Installments.OpenProblemAsync(id), r.Message);
    }
}
