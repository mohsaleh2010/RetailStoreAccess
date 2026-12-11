using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Sales;

namespace RetailStore.Data.Services;

/// <summary>A new instalment plan for a credit sales invoice (modInstallments.CreateInstallmentPlan).</summary>
public sealed record InstallmentPlanRequest(int SalesInvoiceID, int Count, DateTime? FirstDue, int IntervalMonths, string? Notes);

/// <summary>A plan of InstallmentPlanQuery (lstPlans of frmInstallments).</summary>
public sealed record InstallmentPlanRow(int PlanID, int SalesInvoiceID, string InvoiceNumber, DateTime InvoiceDate, int CustomerID,
                                        string CustomerName, DateTime PlanDate, decimal FinancedAmount, int InstallmentCount,
                                        decimal PaidAmount, decimal LeftAmount, decimal LateAmount, int LateCount, DateTime? NextDue,
                                        string StatusName);

/// <summary>A plan with its instalments (lstLines).</summary>
public sealed record InstallmentPlanView(InstallmentPlanRow Plan, int FirstDueDay, int IntervalMonths, string? Notes,
                                         List<InstallmentPart> Lines);

/// <summary>A credit invoice a plan can be made for (what is left on it).</summary>
public sealed record InstallmentInvoice(int SalesInvoiceID, string InvoiceNumber, DateTime InvoiceDate, string CustomerName,
                                        decimal RemainingAmount, decimal Free);

/// <summary>Instalment sales (modInstallments, docs/115) on the web: the same checks, their order and their Arabic messages, the same
/// rows and audit lines. A plan splits what is left on a credit sales invoice into monthly instalments (InstallmentSchedule); the
/// paid part = what was linked to the invoice and its returns (qryCustomerInvoiceFree), paying the instalments in their order;
/// collecting = SalesService.PostPaymentAsync then AgingService.AllocateAsync to the invoice. The plan moves the due date of the
/// invoice to its last instalment; deleting it puts the old one back. No journal: the entries stay those of the invoice and the
/// voucher (SyncJournal).</summary>
public sealed class InstallmentService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string InstallmentsForm = "frmInstallments";

    private SalesService Sales => new(factory, permissions);
    private AgingService Aging => new(factory, permissions);

    private static string Money(decimal v) => v.ToString("#,##0.00", CultureInfo.InvariantCulture);

    /// <summary>The screen first (CanOpenScreen), then CanScreenAction of the button with the message of the module.</summary>
    private async Task<string> ScreenProblemAsync(int employeeId, ScreenAction action)
    {
        string msg = await permissions.OpenProblemAsync(employeeId, InstallmentsForm);
        if (msg.Length > 0)
        {
            return msg;
        }
        if ((await permissions.ActionProblemAsync(employeeId, InstallmentsForm, action)).Length > 0)
        {
            return action == ScreenAction.Delete ? "لا تملك صلاحية الحذف في شاشة البيع بالتقسيط."
                                                 : "لا تملك صلاحية الإضافة في شاشة البيع بالتقسيط.";
        }
        return "";
    }

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, InstallmentsForm);

    // ------------------------------------------------------------------ what the screen reads

    private sealed record PlanFacts(InstallmentPlans Plan, SalesInvoices Invoice, List<InstallmentPart> Parts, decimal Paid);

    private static async Task<List<PlanFacts>> FactsAsync(RetailDbContext db, IQueryable<InstallmentPlans> plans)
    {
        var list = await plans.AsNoTracking().ToListAsync();
        var ids = list.Select(p => p.PlanID).ToList();
        var invIds = list.Select(p => p.SalesInvoiceID).ToList();
        var invoices = await db.SalesInvoices.AsNoTracking().Where(h => invIds.Contains(h.SalesInvoiceID)).ToDictionaryAsync(h => h.SalesInvoiceID);
        var lines = (await db.InstallmentLines.AsNoTracking().Where(l => ids.Contains(l.PlanID)).ToListAsync())
            .GroupBy(l => l.PlanID).ToDictionary(g => g.Key, g => g.Select(l => ((int)l.InstallmentNo, l.DueDate, l.Amount)).ToList());
        var alloc = await db.CustomerAllocations.AsNoTracking().Where(a => invIds.Contains(a.SalesInvoiceID))
            .GroupBy(a => a.SalesInvoiceID).Select(g => new { g.Key, Sum = g.Sum(a => a.Amount) }).ToDictionaryAsync(g => g.Key, g => g.Sum);
        var ret = (await db.SalesReturns.AsNoTracking().Where(r => invIds.Contains(r.SalesInvoiceID))
            .Select(r => new { r.SalesInvoiceID, r.TotalAmount, r.RefundedAmount }).ToListAsync())
            .GroupBy(r => r.SalesInvoiceID).ToDictionary(g => g.Key, g => g.Sum(r => r.TotalAmount - r.RefundedAmount));
        return list.Where(p => invoices.ContainsKey(p.SalesInvoiceID)).Select(p =>
        {
            decimal paid = InstallmentSchedule.PlanPaid(p.FinancedAmount, alloc.GetValueOrDefault(p.SalesInvoiceID),
                                                        ret.GetValueOrDefault(p.SalesInvoiceID));
            return new PlanFacts(p, invoices[p.SalesInvoiceID],
                                 InstallmentSchedule.Parts(lines.GetValueOrDefault(p.PlanID) ?? [], paid), paid);
        }).ToList();
    }

    /// <summary>InstallmentPlanQuery: «مكتمل» when all is paid, «متأخر» with a late instalment, else «جارٍ».</summary>
    public static string StatusName(decimal paid, decimal financed, int lateCount) =>
        paid >= financed ? "مكتمل" : lateCount > 0 ? "متأخر" : "جارٍ";

    private static InstallmentPlanRow Row(PlanFacts f, string customerName, DateTime today)
    {
        var late = f.Parts.Where(l => l.IsLate(today)).ToList();
        DateTime? next = f.Parts.Where(l => l.LeftPart > 0).Select(l => (DateTime?)l.DueDate).Min();
        return new InstallmentPlanRow(f.Plan.PlanID, f.Plan.SalesInvoiceID, f.Invoice.InvoiceNumber, f.Invoice.InvoiceDate, f.Plan.CustomerID,
                                      customerName, f.Plan.PlanDate, f.Plan.FinancedAmount, f.Plan.InstallmentCount, f.Paid,
                                      f.Plan.FinancedAmount - f.Paid, late.Sum(l => l.LeftPart), late.Count, next,
                                      StatusName(f.Paid, f.Plan.FinancedAmount, late.Count));
    }

    /// <summary>InstallmentsRefresh: OPEN (something left), LATE, DONE or ALL, of one customer or all; the most late first.</summary>
    public async Task<List<InstallmentPlanRow>> PlansAsync(string show, int? customerId, bool english, DateTime? today = null)
    {
        DateTime day = (today ?? DateTime.Today).Date;
        await using var db = await factory.CreateDbContextAsync();
        var q = db.InstallmentPlans.AsQueryable();
        if (customerId is > 0)
        {
            q = q.Where(p => p.CustomerID == customerId);
        }
        var facts = await FactsAsync(db, q);
        var custIds = facts.Select(f => f.Plan.CustomerID).Distinct().ToList();
        var names = await db.Customers.AsNoTracking().Where(c => custIds.Contains(c.CustomerID))
            .ToDictionaryAsync(c => c.CustomerID, c => SalesService.Name(c.CustomerName, c.CustomerNameEn, english));
        var rows = facts.Select(f => Row(f, names.GetValueOrDefault(f.Plan.CustomerID) ?? "", day));
        rows = show switch
        {
            "LATE" => rows.Where(r => r.LateCount > 0),
            "DONE" => rows.Where(r => r.LeftAmount <= 0),
            "ALL" => rows,
            _ => rows.Where(r => r.LeftAmount > 0),
        };
        return rows.OrderByDescending(r => r.LateAmount).ThenBy(r => r.NextDue ?? DateTime.MaxValue).ThenByDescending(r => r.PlanID).ToList();
    }

    public async Task<InstallmentPlanView?> PlanAsync(int planId, bool english, DateTime? today = null)
    {
        DateTime day = (today ?? DateTime.Today).Date;
        await using var db = await factory.CreateDbContextAsync();
        var f = (await FactsAsync(db, db.InstallmentPlans.Where(p => p.PlanID == planId))).FirstOrDefault();
        if (f is null)
        {
            return null;
        }
        var c = await db.Customers.AsNoTracking().FirstOrDefaultAsync(x => x.CustomerID == f.Plan.CustomerID);
        string name = c is null ? "" : SalesService.Name(c.CustomerName, c.CustomerNameEn, english);
        return new InstallmentPlanView(Row(f, name, day), f.Plan.FirstDueDate.Day, f.Plan.IntervalMonths, f.Plan.Notes, f.Parts);
    }

    /// <summary>LateInstallmentCount and the amount left of the late instalments (the alert of the home page).</summary>
    public async Task<(int Count, decimal Amount)> LateAsync(DateTime? today = null)
    {
        DateTime day = (today ?? DateTime.Today).Date;
        await using var db = await factory.CreateDbContextAsync();
        var late = (await FactsAsync(db, db.InstallmentPlans)).SelectMany(f => f.Parts).Where(l => l.IsLate(day)).ToList();
        return (late.Count, late.Sum(l => l.LeftPart));
    }

    /// <summary>The customers that have a plan (cboCustomer).</summary>
    public async Task<List<(int Id, string Name)>> CustomersAsync(bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var ids = await db.InstallmentPlans.Select(p => p.CustomerID).Distinct().ToListAsync();
        return (await db.Customers.AsNoTracking().Where(c => ids.Contains(c.CustomerID)).ToListAsync())
            .Select(c => (c.CustomerID, SalesService.Name(c.CustomerName, c.CustomerNameEn, english))).OrderBy(c => c.Item2).ToList();
    }

    /// <summary>The credit invoices left without a plan (to pick one), newest first.</summary>
    public async Task<List<InstallmentInvoice>> OpenInvoicesAsync(bool english, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var planned = await db.InstallmentPlans.Select(p => p.SalesInvoiceID).ToListAsync();
        var invs = await db.SalesInvoices.AsNoTracking().Where(h => h.RemainingAmount > 0 && !planned.Contains(h.SalesInvoiceID))
            .OrderByDescending(h => h.InvoiceDate).Take(take).ToListAsync();
        var custIds = invs.Select(h => h.CustomerID).Distinct().ToList();
        var names = await db.Customers.AsNoTracking().Where(c => custIds.Contains(c.CustomerID))
            .ToDictionaryAsync(c => c.CustomerID, c => SalesService.Name(c.CustomerName, c.CustomerNameEn, english));
        var list = new List<InstallmentInvoice>();
        foreach (var h in invs)
        {
            decimal free = (await AgingService.InvoicesFreeAsync(db, "C", 0, h.SalesInvoiceID)).Select(r => r.Free).FirstOrDefault();
            if (free > 0)
            {
                list.Add(new InstallmentInvoice(h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, names.GetValueOrDefault(h.CustomerID) ?? "",
                                                h.RemainingAmount, free));
            }
        }
        return list;
    }

    /// <summary>InstallmentDueNow: what is left of the instalments due today or before, else of the next instalment.</summary>
    public static decimal DueNow(IEnumerable<InstallmentPart> parts, DateTime today)
    {
        var left = parts.Where(l => l.LeftPart > 0).OrderBy(l => l.No).ToList();
        decimal due = left.Where(l => l.DueDate.Date <= today.Date).Sum(l => l.LeftPart);
        return due > 0 ? due : left.Select(l => l.LeftPart).FirstOrDefault();
    }

    // ------------------------------------------------------------------ a new plan

    /// <summary>modInstallments.InstallmentPlanProblem, in its order.</summary>
    public async Task<string> PlanProblemAsync(ActingUser user, InstallmentPlanRequest req)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return msg;
        }
        await using var db = await factory.CreateDbContextAsync();
        return await PlanProblemAsync(db, req);
    }

    private static async Task<string> PlanProblemAsync(RetailDbContext db, InstallmentPlanRequest req)
    {
        var inv = await db.SalesInvoices.AsNoTracking().FirstOrDefaultAsync(h => h.SalesInvoiceID == req.SalesInvoiceID);
        if (inv is null)
        {
            return "اختر فاتورة البيع.";
        }
        decimal free = (await AgingService.InvoicesFreeAsync(db, "C", 0, inv.SalesInvoiceID)).Select(r => r.Free).FirstOrDefault();
        if (await db.InstallmentPlans.AnyAsync(p => p.SalesInvoiceID == inv.SalesInvoiceID))
        {
            return "للفاتورة «" + inv.InvoiceNumber + "» جدول أقساط من قبل.";
        }
        if (inv.RemainingAmount <= 0)
        {
            return "الفاتورة «" + inv.InvoiceNumber + "» ليس عليها متبقٍ آجل يُقسَّط.";
        }
        if (free <= 0)
        {
            return "الفاتورة «" + inv.InvoiceNumber + "» سُدِّدت كلها، فلا يبقى ما يُقسَّط.";
        }
        if (req.Count < 1 || req.Count > InstallmentSchedule.MaxCount)
        {
            return "عدد الأقساط من 1 إلى 120.";
        }
        if (req.IntervalMonths < 1 || req.IntervalMonths > 12)
        {
            return "الفترة بين الأقساط من 1 إلى 12 شهرًا.";
        }
        if (req.FirstDue is null)
        {
            return "أدخل تاريخ أول قسط.";
        }
        if (inv.RemainingAmount * 100 < req.Count)
        {
            return "مبلغ القسط أقل من 0.01: قلّل عدد الأقساط.";
        }
        return req.FirstDue.Value.Date < inv.InvoiceDate.Date ? "تاريخ أول قسط لا يسبق تاريخ الفاتورة." : "";
    }

    /// <summary>modInstallments.CreateInstallmentPlan: the plan, its lines and the new due date of the invoice in one transaction,
    /// then INSTALLMENT_PLAN (the audit of the invoice and the log line).</summary>
    public async Task<StockResult> CreateAsync(ActingUser user, InstallmentPlanRequest req)
    {
        string msg = await PlanProblemAsync(user, req);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var inv = await db.SalesInvoices.FirstAsync(h => h.SalesInvoiceID == req.SalesInvoiceID);
        var lines = InstallmentSchedule.Lines(inv.RemainingAmount, req.Count, req.FirstDue!.Value, req.IntervalMonths);
        var before = Audit.Snapshot("SalesInvoices", inv);
        await using var tx = await db.Database.BeginTransactionAsync();
        var plan = new InstallmentPlans
        {
            SalesInvoiceID = inv.SalesInvoiceID, CustomerID = inv.CustomerID, PlanDate = DateTime.Today, FinancedAmount = inv.RemainingAmount,
            InstallmentCount = (short)req.Count, FirstDueDate = req.FirstDue.Value.Date, IntervalMonths = (byte)req.IntervalMonths,
            OldDueDate = inv.DueDate, Notes = string.IsNullOrWhiteSpace(req.Notes) ? null : req.Notes.Trim()[..Math.Min(255, req.Notes.Trim().Length)],
            EmployeeID = user.EmployeeID,
        };
        db.InstallmentPlans.Add(plan);
        await db.SaveChangesAsync();
        foreach (var (no, due, amount) in lines)
        {
            db.InstallmentLines.Add(new InstallmentLines { PlanID = plan.PlanID, InstallmentNo = (short)no, DueDate = due, Amount = amount });
        }
        inv.DueDate = lines[^1].Due;
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        await LineAudit.EditedAsync(db, user, "INSTALLMENT_PLAN", "SalesInvoices", inv.SalesInvoiceID, before, inv);
        Audit.LogAction(db, user, "INSTALLMENT_PLAN", "InstallmentPlans", plan.PlanID.ToString(CultureInfo.InvariantCulture),
                        req.Count + " x " + inv.RemainingAmount.ToString("0.00", CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", plan.PlanID, inv.InvoiceNumber);
    }

    /// <summary>modInstallments.DeleteInstallmentPlan: the schedule goes, the vouchers stay linked to the invoice, which gets its old
    /// due date back; INSTALLMENT_DELETE.</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int planId)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var plan = await db.InstallmentPlans.FirstOrDefaultAsync(p => p.PlanID == planId);
        if (plan is null)
        {
            return StockResult.Refused("اختر جدول الأقساط.");
        }
        var inv = await db.SalesInvoices.FirstAsync(h => h.SalesInvoiceID == plan.SalesInvoiceID);
        var planBefore = Audit.Snapshot("InstallmentPlans", plan);
        var invBefore = Audit.Snapshot("SalesInvoices", inv);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.InstallmentLines.RemoveRange(await db.InstallmentLines.Where(l => l.PlanID == planId).ToListAsync());
        db.InstallmentPlans.Remove(plan);
        inv.DueDate = plan.OldDueDate;
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        await LineAudit.DeletedAsync(db, user, "INSTALLMENT_DELETE", "InstallmentPlans", planId, planBefore);
        await LineAudit.EditedAsync(db, user, "INSTALLMENT_DELETE", "SalesInvoices", inv.SalesInvoiceID, invBefore, inv);
        return new StockResult(SaveStatus.Saved, "", planId, inv.InvoiceNumber);
    }

    // ------------------------------------------------------------------ collecting

    /// <summary>modInstallments.InstallmentCollectProblem, in its order.</summary>
    public async Task<string> CollectProblemAsync(ActingUser user, int planId, decimal amount)
    {
        string msg = await ScreenProblemAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return msg;
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "CUSTOMER_PAYMENTS"))
        {
            return "لا تملك صلاحية سندات القبض.";
        }
        await using var db = await factory.CreateDbContextAsync();
        var f = (await FactsAsync(db, db.InstallmentPlans.Where(p => p.PlanID == planId))).FirstOrDefault();
        if (f is null)
        {
            return "اختر جدول الأقساط.";
        }
        decimal room = f.Plan.FinancedAmount - f.Paid;
        decimal free = (await AgingService.InvoicesFreeAsync(db, "C", 0, f.Plan.SalesInvoiceID)).Select(r => r.Free).FirstOrDefault();
        if (free < room)
        {
            room = free;
        }
        if (room <= 0)
        {
            return "أقساط هذا الجدول سُدِّدت كلها.";
        }
        if (amount <= 0)
        {
            return "المبلغ يجب أن يكون أكبر من صفر.";
        }
        return amount > room ? "الباقي من أقساط الجدول " + Money(room) + " فقط." : "";
    }

    /// <summary>modInstallments.CollectInstallment: a receipt voucher (PostCustomerPayment, its question over the balance =
    /// NeedsConfirmation) linked at once to the invoice of the plan (AllocatePayment), then INSTALLMENT_PAY.</summary>
    public async Task<SaleResult> CollectAsync(ActingUser user, int planId, decimal amount, int paymentMethodId, bool confirmOverBalance = false)
    {
        string msg = await CollectProblemAsync(user, planId, amount);
        if (msg.Length > 0)
        {
            return SaleResult.Refused(msg);
        }
        if (paymentMethodId <= 0)
        {
            return SaleResult.Refused("اختر طريقة الدفع.");
        }
        int invoiceId, customerId;
        string invNo;
        await using (var db = await factory.CreateDbContextAsync())
        {
            var plan = await db.InstallmentPlans.AsNoTracking().FirstAsync(p => p.PlanID == planId);
            invoiceId = plan.SalesInvoiceID;
            customerId = plan.CustomerID;
            invNo = await db.SalesInvoices.Where(h => h.SalesInvoiceID == invoiceId).Select(h => h.InvoiceNumber).FirstAsync();
        }
        var pay = await Sales.PostPaymentAsync(user, new PaymentRequest(customerId, amount, paymentMethodId, "أقساط الفاتورة " + invNo),
                                               confirmOverBalance);
        if (pay.Status != SaveStatus.Saved)
        {
            return pay;
        }
        msg = await Aging.AllocateAsync(user, "C", pay.InvoiceID, invoiceId, amount);
        if (msg.Length > 0)
        {
            return SaleResult.Refused("سُجِّل سند القبض ولم يُربط بالفاتورة: " + msg);
        }
        await using (var db = await factory.CreateDbContextAsync())
        {
            Audit.LogAction(db, user, "INSTALLMENT_PAY", "InstallmentPlans", planId.ToString(CultureInfo.InvariantCulture),
                            amount.ToString("0.00", CultureInfo.InvariantCulture));
            await db.SaveChangesAsync();
        }
        return pay;
    }

    /// <summary>The invoice of a number (InstallmentsCreate: «لا توجد فاتورة بيع بالرقم».)</summary>
    public async Task<int?> InvoiceIdAsync(string number)
    {
        await using var db = await factory.CreateDbContextAsync();
        string n = number.Trim();
        return await db.SalesInvoices.Where(h => h.InvoiceNumber == n).Select(h => (int?)h.SalesInvoiceID).FirstOrDefaultAsync();
    }
}
