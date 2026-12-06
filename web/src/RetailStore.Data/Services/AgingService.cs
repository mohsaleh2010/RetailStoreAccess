using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Sales;

namespace RetailStore.Data.Services;

/// <summary>An open document of tmpAging (FillAging): its age column by the days late (AgeColumn); a CREDIT row is a credit left to
/// the party (Credit, negative).</summary>
public sealed record AgingRow(int PartyID, string PartyName, string DocType, string DocTypeName, int DocID, string DocNo, DateTime? DocDate,
                              DateTime? DueDate, int DaysLate, decimal OpenAmount, decimal NotDue, decimal Days30, decimal Days60,
                              decimal Days90, decimal Over90, decimal Credit);

/// <summary>A party of lstParties (AgingRefresh): the sums of its open documents and its oldest delay.</summary>
public sealed record AgingPartyRow(int PartyID, string PartyName, decimal Balance, decimal NotDue, decimal Days30, decimal Days60,
                                   decimal Days90, decimal Over90, decimal Credit, int MaxDaysLate);

/// <summary>A payment of lstPayments (qryCustomerPaymentFree / qrySupplierPaymentFree).</summary>
public sealed record PaymentFreeRow(int PaymentID, string PaymentNumber, DateTime PaymentDate, decimal Amount, decimal Allocated, decimal Free);

/// <summary>A credit invoice of lstInvoices (qryCustomerInvoiceFree / qrySupplierInvoiceFree) with something left to link.</summary>
public sealed record InvoiceFreeRow(int InvoiceID, string InvoiceNumber, DateTime InvoiceDate, DateTime? DueDate, decimal RemainingAmount,
                                    decimal Allocated, decimal Returned, decimal Free);

/// <summary>A link of lstAllocations.</summary>
public sealed record AllocationRow(int AllocationID, string PaymentNumber, string InvoiceNumber, decimal Amount, DateTime CreatedAt);

/// <summary>modAging (plan 8, batch 8F-2, docs/99): the aging of what the customers ("C") or the suppliers ("S") still owe, document
/// by document (ComputeAging = CustomerAging.Compute over qryAgingDebits / qryAgingCredits / qryAgingAllocations, FillAging), and the
/// links between payments and credit invoices (AllocatePayment, RemoveAllocation, AutoAllocate). Same checks, order and Arabic
/// messages as the module.</summary>
public sealed class AgingService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string AgingForm = "frmAging";
    public const string AllocationForm = "frmAllocation";

    private static string Money(decimal v) => v.ToString("#,##0.00", System.Globalization.CultureInfo.InvariantCulture);

    private static string Kind(string kind) => kind == "S" ? "S" : "C";

    // ------------------------------------------------------------------ the engine (ComputeAging)

    /// <summary>modAging.ComputeAging: the open documents of every party of a kind (or of one) on a day.</summary>
    public static async Task<List<AgingItem>> ComputeAsync(RetailDbContext db, string kind, DateTime asOf, int partyId = 0)
    {
        var settings = await SettingsReader.ReadAsync(db);
        var debits = new List<AgingDebit>();
        var credits = new List<AgingCredit>();
        var links = new List<AgingLink>();
        if (Kind(kind) == "C")
        {
            var parties = await db.Customers.AsNoTracking().Where(c => partyId == 0 || c.CustomerID == partyId)
                                  .Select(c => new { c.CustomerID, c.PaymentTermsDays, c.OpeningBalance, c.CreatedAt }).ToListAsync();
            var terms = parties.ToDictionary(c => c.CustomerID, c => (int)(c.PaymentTermsDays ?? 0));
            debits.AddRange((await db.SalesInvoices.AsNoTracking().Where(h => h.RemainingAmount > 0 && (partyId == 0 || h.CustomerID == partyId))
                    .Select(h => new { h.CustomerID, h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.DueDate, h.RemainingAmount }).ToListAsync())
                .Select(h => new AgingDebit(h.CustomerID, "INVOICE", h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate,
                                            h.DueDate ?? h.InvoiceDate.Date.AddDays(terms.GetValueOrDefault(h.CustomerID)), h.RemainingAmount)));
            foreach (var c in parties.Where(c => c.OpeningBalance != 0))
            {
                var on = settings.OpeningDate ?? c.CreatedAt;
                if (c.OpeningBalance > 0)
                {
                    debits.Add(new AgingDebit(c.CustomerID, "OPENING", c.CustomerID, "رصيد افتتاحي", on, on, c.OpeningBalance));
                }
                else
                {
                    credits.Add(new AgingCredit(c.CustomerID, "OPENING", c.CustomerID, on, -c.OpeningBalance, 0));
                }
            }
            credits.AddRange((await db.SalesReturns.AsNoTracking()
                    .Where(r => r.TotalAmount - r.RefundedAmount > 0 && (partyId == 0 || r.CustomerID == partyId))
                    .Select(r => new { r.CustomerID, r.SalesReturnID, r.ReturnDate, r.TotalAmount, r.RefundedAmount, r.SalesInvoiceID }).ToListAsync())
                .Select(r => new AgingCredit(r.CustomerID, "RETURN", r.SalesReturnID, r.ReturnDate, r.TotalAmount - r.RefundedAmount, r.SalesInvoiceID)));
            var payments = await db.CustomerPayments.AsNoTracking().Where(p => partyId == 0 || p.CustomerID == partyId)
                .Select(p => new { p.CustomerID, p.PaymentID, p.PaymentDate, p.Amount, p.SalesInvoiceID }).ToListAsync();
            credits.AddRange(payments.Select(p => new AgingCredit(p.CustomerID, "PAYMENT", p.PaymentID, p.PaymentDate, p.Amount, 0)));
            credits.AddRange((await db.Cheques.AsNoTracking()
                    .Where(q => q.Direction == "IN" && q.Status != "BOUNCED" && (partyId == 0 || q.CustomerID == partyId))
                    .Select(q => new { q.CustomerID, q.ChequeID, q.IssueDate, q.Amount }).ToListAsync())
                .Select(q => new AgingCredit(q.CustomerID!.Value, "CHEQUE", q.ChequeID, q.IssueDate, q.Amount, 0)));
            var payIds = payments.Select(p => p.PaymentID).ToHashSet();
            links.AddRange((await db.CustomerAllocations.AsNoTracking().Select(a => new { a.PaymentID, a.SalesInvoiceID, a.Amount }).ToListAsync())
                .Where(a => payIds.Contains(a.PaymentID)).Select(a => new AgingLink(a.PaymentID, a.SalesInvoiceID, a.Amount)));
            var linked = links.Select(l => l.PaymentID).ToHashSet();
            links.AddRange(payments.Where(p => p.SalesInvoiceID is not null && !linked.Contains(p.PaymentID))
                                   .Select(p => new AgingLink(p.PaymentID, p.SalesInvoiceID!.Value, p.Amount)));
        }
        else
        {
            var parties = await db.Suppliers.AsNoTracking().Where(s => partyId == 0 || s.SupplierID == partyId)
                                  .Select(s => new { s.SupplierID, s.PaymentTermsDays, s.OpeningBalance, s.CreatedAt }).ToListAsync();
            var terms = parties.ToDictionary(s => s.SupplierID, s => (int)(s.PaymentTermsDays ?? 0));
            debits.AddRange((await db.PurchaseInvoices.AsNoTracking().Where(h => h.RemainingAmount > 0 && (partyId == 0 || h.SupplierID == partyId))
                    .Select(h => new { h.SupplierID, h.PurchaseInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.DueDate, h.RemainingAmount }).ToListAsync())
                .Select(h => new AgingDebit(h.SupplierID, "INVOICE", h.PurchaseInvoiceID, h.InvoiceNumber, h.InvoiceDate,
                                            h.DueDate ?? h.InvoiceDate.Date.AddDays(terms.GetValueOrDefault(h.SupplierID)), h.RemainingAmount)));
            foreach (var s in parties.Where(s => s.OpeningBalance != 0))
            {
                var on = settings.OpeningDate ?? s.CreatedAt;
                if (s.OpeningBalance > 0)
                {
                    debits.Add(new AgingDebit(s.SupplierID, "OPENING", s.SupplierID, "رصيد افتتاحي", on, on, s.OpeningBalance));
                }
                else
                {
                    credits.Add(new AgingCredit(s.SupplierID, "OPENING", s.SupplierID, on, -s.OpeningBalance, 0));
                }
            }
            credits.AddRange((await db.PurchaseReturns.AsNoTracking()
                    .Where(r => r.TotalAmount - r.RefundedAmount > 0 && (partyId == 0 || r.SupplierID == partyId))
                    .Select(r => new { r.SupplierID, r.PurchaseReturnID, r.ReturnDate, r.TotalAmount, r.RefundedAmount, r.PurchaseInvoiceID }).ToListAsync())
                .Select(r => new AgingCredit(r.SupplierID, "RETURN", r.PurchaseReturnID, r.ReturnDate, r.TotalAmount - r.RefundedAmount, r.PurchaseInvoiceID)));
            var payments = await db.SupplierPayments.AsNoTracking().Where(p => partyId == 0 || p.SupplierID == partyId)
                .Select(p => new { p.SupplierID, p.PaymentID, p.PaymentDate, p.Amount, p.PurchaseInvoiceID }).ToListAsync();
            credits.AddRange(payments.Select(p => new AgingCredit(p.SupplierID, "PAYMENT", p.PaymentID, p.PaymentDate, p.Amount, 0)));
            credits.AddRange((await db.Cheques.AsNoTracking()
                    .Where(q => q.Direction == "OUT" && q.Status != "BOUNCED" && (partyId == 0 || q.SupplierID == partyId))
                    .Select(q => new { q.SupplierID, q.ChequeID, q.IssueDate, q.Amount }).ToListAsync())
                .Select(q => new AgingCredit(q.SupplierID!.Value, "CHEQUE", q.ChequeID, q.IssueDate, q.Amount, 0)));
            var payIds = payments.Select(p => p.PaymentID).ToHashSet();
            links.AddRange((await db.SupplierAllocations.AsNoTracking().Select(a => new { a.PaymentID, a.PurchaseInvoiceID, a.Amount }).ToListAsync())
                .Where(a => payIds.Contains(a.PaymentID)).Select(a => new AgingLink(a.PaymentID, a.PurchaseInvoiceID, a.Amount)));
            var linked = links.Select(l => l.PaymentID).ToHashSet();
            links.AddRange(payments.Where(p => p.PurchaseInvoiceID is not null && !linked.Contains(p.PaymentID))
                                   .Select(p => new AgingLink(p.PaymentID, p.PurchaseInvoiceID!.Value, p.Amount)));
        }
        return CustomerAging.Compute(debits, credits, links, asOf);
    }

    /// <summary>modAging.AgeColumn: 0 not due, 1 = 1-30 days late, 2 = 31-60, 3 = 61-90, 4 = over 90.</summary>
    public static int AgeColumn(int daysLate) => daysLate switch
    {
        <= 0 => 0,
        <= 30 => 1,
        <= 60 => 2,
        <= 90 => 3,
        _ => 4,
    };

    /// <summary>The name FillAging gives a document type.</summary>
    public static string DocTypeName(string docType) => docType == "INVOICE" ? "فاتورة" : docType == "OPENING" ? "رصيد افتتاحي" : "رصيد دائن";

    /// <summary>modAging.FillAging: the open documents of every party of a kind (or of one) with their age column.</summary>
    public async Task<List<AgingRow>> AgingAsync(string kind, DateTime asOf, bool english, int partyId = 0)
    {
        await using var db = await factory.CreateDbContextAsync();
        kind = Kind(kind);
        var names = kind == "C"
            ? await db.Customers.AsNoTracking().ToDictionaryAsync(c => c.CustomerID, c => SalesService.Name(c.CustomerName, c.CustomerNameEn, english))
            : await db.Suppliers.AsNoTracking().ToDictionaryAsync(s => s.SupplierID, s => SalesService.Name(s.SupplierName, s.SupplierNameEn, english));
        var rows = new List<AgingRow>();
        foreach (var i in await ComputeAsync(db, kind, asOf, partyId))
        {
            string name = names.TryGetValue(i.PartyID, out var n) ? n : "";
            if (i.DocType == "CREDIT")
            {
                rows.Add(new AgingRow(i.PartyID, name, i.DocType, DocTypeName(i.DocType), 0, i.DocNo, null, null, 0, i.OpenAmount, 0, 0, 0, 0, 0,
                                      i.OpenAmount));
                continue;
            }
            int late = (int)(asOf.Date - i.DueDate!.Value.Date).TotalDays;
            var cols = new decimal[5];
            cols[AgeColumn(late)] = i.OpenAmount;
            rows.Add(new AgingRow(i.PartyID, name, i.DocType, DocTypeName(i.DocType), i.DocID, i.DocNo, i.DocDate!.Value.Date, i.DueDate.Value.Date,
                                  late > 0 ? late : 0, i.OpenAmount, cols[0], cols[1], cols[2], cols[3], cols[4], 0));
        }
        return rows;
    }

    /// <summary>lstParties of AgingRefresh: the sums of each party, the most late first.</summary>
    public static List<AgingPartyRow> Parties(IEnumerable<AgingRow> rows) =>
        rows.GroupBy(r => (r.PartyID, r.PartyName))
            .Select(g => new AgingPartyRow(g.Key.PartyID, g.Key.PartyName, g.Sum(r => r.OpenAmount), g.Sum(r => r.NotDue), g.Sum(r => r.Days30),
                                           g.Sum(r => r.Days60), g.Sum(r => r.Days90), g.Sum(r => r.Over90), g.Sum(r => r.Credit),
                                           g.Max(r => r.DaysLate)))
            .OrderByDescending(p => p.Over90).ThenByDescending(p => p.Days90).ThenByDescending(p => p.Balance).ToList();

    /// <summary>The audit line of PrintAging (REPORT AGING).</summary>
    public async Task LogReportAsync(ActingUser user, string kind)
    {
        await using var db = await factory.CreateDbContextAsync();
        Audit.LogAction(db, user, "REPORT", "AGING", Kind(kind));
        await db.SaveChangesAsync();
    }

    // ------------------------------------------------------------------ links between payments and invoices

    /// <summary>modAging.KindParts: the message when the user may not link the payments of the kind.</summary>
    private async Task<string> KindProblemAsync(int employeeId, string kind) => Kind(kind) == "C"
        ? (await permissions.HasPermissionAsync(employeeId, "CUSTOMER_PAYMENTS") ? "" : "لا تملك صلاحية سندات القبض.")
        : (await permissions.HasPermissionAsync(employeeId, "SUPPLIER_PAYMENTS") ? "" : "لا تملك صلاحية سندات الصرف.");

    /// <summary>qryCustomerPaymentFree / qrySupplierPaymentFree of a party, the newest first.</summary>
    public static async Task<List<PaymentFreeRow>> PaymentsFreeAsync(RetailDbContext db, string kind, int partyId, int paymentId = 0)
    {
        if (Kind(kind) == "C")
        {
            var pays = await db.CustomerPayments.AsNoTracking().Where(p => paymentId == 0 ? p.CustomerID == partyId : p.PaymentID == paymentId)
                               .Select(p => new { p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount, p.CustomerID }).ToListAsync();
            var ids = pays.Select(p => p.PaymentID).ToList();
            var sums = await db.CustomerAllocations.AsNoTracking().Where(a => ids.Contains(a.PaymentID))
                               .GroupBy(a => a.PaymentID).Select(g => new { g.Key, Sum = g.Sum(a => a.Amount) }).ToDictionaryAsync(g => g.Key, g => g.Sum);
            return pays.Select(p => new PaymentFreeRow(p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount, sums.GetValueOrDefault(p.PaymentID),
                                                       p.Amount - sums.GetValueOrDefault(p.PaymentID)))
                       .OrderByDescending(p => p.PaymentDate).ToList();
        }
        var spays = await db.SupplierPayments.AsNoTracking().Where(p => paymentId == 0 ? p.SupplierID == partyId : p.PaymentID == paymentId)
                            .Select(p => new { p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount }).ToListAsync();
        var sids = spays.Select(p => p.PaymentID).ToList();
        var ssums = await db.SupplierAllocations.AsNoTracking().Where(a => sids.Contains(a.PaymentID))
                            .GroupBy(a => a.PaymentID).Select(g => new { g.Key, Sum = g.Sum(a => a.Amount) }).ToDictionaryAsync(g => g.Key, g => g.Sum);
        return spays.Select(p => new PaymentFreeRow(p.PaymentID, p.PaymentNumber, p.PaymentDate, p.Amount, ssums.GetValueOrDefault(p.PaymentID),
                                                    p.Amount - ssums.GetValueOrDefault(p.PaymentID)))
                    .OrderByDescending(p => p.PaymentDate).ToList();
    }

    /// <summary>qryCustomerInvoiceFree / qrySupplierInvoiceFree of a party (every credit invoice with something left).</summary>
    public static async Task<List<InvoiceFreeRow>> InvoicesFreeAsync(RetailDbContext db, string kind, int partyId, int invoiceId = 0)
    {
        if (Kind(kind) == "C")
        {
            var invs = await db.SalesInvoices.AsNoTracking()
                .Where(h => h.RemainingAmount > 0 && (invoiceId == 0 ? h.CustomerID == partyId : h.SalesInvoiceID == invoiceId))
                .Select(h => new { h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.DueDate, h.RemainingAmount }).ToListAsync();
            var ids = invs.Select(h => h.SalesInvoiceID).ToList();
            var alloc = await db.CustomerAllocations.AsNoTracking().Where(a => ids.Contains(a.SalesInvoiceID))
                .GroupBy(a => a.SalesInvoiceID).Select(g => new { g.Key, Sum = g.Sum(a => a.Amount) }).ToDictionaryAsync(g => g.Key, g => g.Sum);
            var ret = (await db.SalesReturns.AsNoTracking().Where(r => ids.Contains(r.SalesInvoiceID))
                .Select(r => new { r.SalesInvoiceID, r.TotalAmount, r.RefundedAmount }).ToListAsync())
                .GroupBy(r => r.SalesInvoiceID).ToDictionary(g => g.Key, g => g.Sum(r => r.TotalAmount - r.RefundedAmount));
            return invs.Select(h => new InvoiceFreeRow(h.SalesInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.DueDate, h.RemainingAmount,
                                                       alloc.GetValueOrDefault(h.SalesInvoiceID), ret.GetValueOrDefault(h.SalesInvoiceID),
                                                       h.RemainingAmount - alloc.GetValueOrDefault(h.SalesInvoiceID) - ret.GetValueOrDefault(h.SalesInvoiceID)))
                       .ToList();
        }
        var sinvs = await db.PurchaseInvoices.AsNoTracking()
            .Where(h => h.RemainingAmount > 0 && (invoiceId == 0 ? h.SupplierID == partyId : h.PurchaseInvoiceID == invoiceId))
            .Select(h => new { h.PurchaseInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.DueDate, h.RemainingAmount }).ToListAsync();
        var sids = sinvs.Select(h => h.PurchaseInvoiceID).ToList();
        var salloc = await db.SupplierAllocations.AsNoTracking().Where(a => sids.Contains(a.PurchaseInvoiceID))
            .GroupBy(a => a.PurchaseInvoiceID).Select(g => new { g.Key, Sum = g.Sum(a => a.Amount) }).ToDictionaryAsync(g => g.Key, g => g.Sum);
        var sret = (await db.PurchaseReturns.AsNoTracking().Where(r => sids.Contains(r.PurchaseInvoiceID))
            .Select(r => new { r.PurchaseInvoiceID, r.TotalAmount, r.RefundedAmount }).ToListAsync())
            .GroupBy(r => r.PurchaseInvoiceID).ToDictionary(g => g.Key, g => g.Sum(r => r.TotalAmount - r.RefundedAmount));
        return sinvs.Select(h => new InvoiceFreeRow(h.PurchaseInvoiceID, h.InvoiceNumber, h.InvoiceDate, h.DueDate, h.RemainingAmount,
                                                    salloc.GetValueOrDefault(h.PurchaseInvoiceID), sret.GetValueOrDefault(h.PurchaseInvoiceID),
                                                    h.RemainingAmount - salloc.GetValueOrDefault(h.PurchaseInvoiceID) - sret.GetValueOrDefault(h.PurchaseInvoiceID)))
                    .ToList();
    }

    /// <summary>The party of a payment / an invoice (PartyID of the free queries), or null.</summary>
    private static async Task<int?> PaymentPartyAsync(RetailDbContext db, string kind, int paymentId) => Kind(kind) == "C"
        ? await db.CustomerPayments.Where(p => p.PaymentID == paymentId).Select(p => (int?)p.CustomerID).FirstOrDefaultAsync()
        : await db.SupplierPayments.Where(p => p.PaymentID == paymentId).Select(p => (int?)p.SupplierID).FirstOrDefaultAsync();

    private static async Task<int?> InvoicePartyAsync(RetailDbContext db, string kind, int invoiceId) => Kind(kind) == "C"
        ? await db.SalesInvoices.Where(h => h.SalesInvoiceID == invoiceId && h.RemainingAmount > 0).Select(h => (int?)h.CustomerID).FirstOrDefaultAsync()
        : await db.PurchaseInvoices.Where(h => h.PurchaseInvoiceID == invoiceId && h.RemainingAmount > 0).Select(h => (int?)h.SupplierID).FirstOrDefaultAsync();

    /// <summary>modAging.AllocatePayment: links part of a payment to a credit invoice of the same party (added to an existing link),
    /// then ALLOCATE.</summary>
    public async Task<string> AllocateAsync(ActingUser user, string kind, int paymentId, int invoiceId, decimal amount)
    {
        await using var db = await factory.CreateDbContextAsync();
        return await AllocateAsync(db, user, kind, paymentId, invoiceId, amount);
    }

    private async Task<string> AllocateAsync(RetailDbContext db, ActingUser user, string kind, int paymentId, int invoiceId, decimal amount)
    {
        kind = Kind(kind);
        string msg = await KindProblemAsync(user.EmployeeID, kind);
        if (msg.Length > 0)
        {
            return msg;
        }
        if ((await permissions.ActionProblemAsync(user.EmployeeID, AllocationForm, ScreenAction.Add)).Length > 0)
        {
            return "لا تملك صلاحية الإضافة في شاشة ربط السداد بالفواتير.";
        }
        int? payParty = await PaymentPartyAsync(db, kind, paymentId);
        int? invParty = await InvoicePartyAsync(db, kind, invoiceId);
        decimal payFree = payParty is null ? 0 : (await PaymentsFreeAsync(db, kind, 0, paymentId)).Single().Free;
        decimal invFree = invParty is null ? 0 : (await InvoicesFreeAsync(db, kind, 0, invoiceId)).Single().Free;
        if (payParty is null)
        {
            msg = "اختر السند.";
        }
        else if (invParty is null)
        {
            msg = "اختر فاتورة آجلة عليها متبقٍ.";
        }
        else if (payParty != invParty)
        {
            msg = "السند والفاتورة لطرفين مختلفين.";
        }
        else if (amount <= 0)
        {
            msg = "المبلغ يجب أن يكون أكبر من صفر.";
        }
        else if (amount > payFree)
        {
            msg = "الباقي غير المربوط من السند " + Money(payFree) + " فقط.";
        }
        else if (amount > invFree)
        {
            msg = "الباقي من الفاتورة بعد ما رُبط بها ومرتجعاتها " + Money(invFree) + " فقط.";
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        string table;
        if (kind == "C")
        {
            table = "CustomerAllocations";
            var existing = await db.CustomerAllocations.FirstOrDefaultAsync(a => a.PaymentID == paymentId && a.SalesInvoiceID == invoiceId);
            if (existing is null)
            {
                db.CustomerAllocations.Add(new CustomerAllocations
                {
                    PaymentID = paymentId, SalesInvoiceID = invoiceId, Amount = amount, EmployeeID = user.EmployeeID,
                });
            }
            else
            {
                existing.Amount += amount;
            }
        }
        else
        {
            table = "SupplierAllocations";
            var existing = await db.SupplierAllocations.FirstOrDefaultAsync(a => a.PaymentID == paymentId && a.PurchaseInvoiceID == invoiceId);
            if (existing is null)
            {
                db.SupplierAllocations.Add(new SupplierAllocations
                {
                    PaymentID = paymentId, PurchaseInvoiceID = invoiceId, Amount = amount, EmployeeID = user.EmployeeID,
                });
            }
            else
            {
                existing.Amount += amount;
            }
        }
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "ALLOCATE", table, paymentId + ">" + invoiceId,
                        amount.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture));
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>modAging.RemoveAllocation, then UNALLOCATE.</summary>
    public async Task<string> RemoveAsync(ActingUser user, string kind, int allocationId)
    {
        kind = Kind(kind);
        string msg = await KindProblemAsync(user.EmployeeID, kind);
        if (msg.Length > 0)
        {
            return msg;
        }
        if ((await permissions.ActionProblemAsync(user.EmployeeID, AllocationForm, ScreenAction.Delete)).Length > 0)
        {
            return "لا تملك صلاحية الحذف في شاشة ربط السداد بالفواتير.";
        }
        await using var db = await factory.CreateDbContextAsync();
        string table = kind == "C" ? "CustomerAllocations" : "SupplierAllocations";
        if (kind == "C")
        {
            db.CustomerAllocations.RemoveRange(db.CustomerAllocations.Where(a => a.AllocationID == allocationId));
        }
        else
        {
            db.SupplierAllocations.RemoveRange(db.SupplierAllocations.Where(a => a.AllocationID == allocationId));
        }
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "UNALLOCATE", table, allocationId.ToString());
        await db.SaveChangesAsync();
        return "";
    }

    /// <summary>modAging.AutoAllocate: every free payment amount (oldest payment first) to the free invoices (oldest due first);
    /// Count = the links made.</summary>
    public async Task<(string Message, int Count)> AutoAllocateAsync(ActingUser user, string kind, int partyId)
    {
        kind = Kind(kind);
        int count = 0;
        string msg = await KindProblemAsync(user.EmployeeID, kind);
        if (msg.Length > 0)
        {
            return (msg, 0);
        }
        await using var db = await factory.CreateDbContextAsync();
        var invLeft = new Dictionary<int, decimal>();
        var pays = (await PaymentsFreeAsync(db, kind, partyId)).Where(p => p.Free > 0).OrderBy(p => p.PaymentDate).ThenBy(p => p.PaymentID).ToList();
        foreach (var pay in pays)
        {
            decimal free = pay.Free;
            var invs = (await InvoicesFreeAsync(db, kind, partyId)).Where(i => i.Free > 0)
                .OrderBy(i => i.DueDate ?? i.InvoiceDate).ThenBy(i => i.InvoiceDate).ThenBy(i => i.InvoiceID).ToList();
            foreach (var inv in invs)
            {
                if (free <= 0)
                {
                    break;
                }
                if (!invLeft.ContainsKey(inv.InvoiceID))
                {
                    invLeft[inv.InvoiceID] = inv.Free;
                }
                decimal part = Math.Min(invLeft[inv.InvoiceID], free);
                if (part > 0)
                {
                    msg = await AllocateAsync(db, user, kind, pay.PaymentID, inv.InvoiceID, part);
                    if (msg.Length > 0)
                    {
                        return (msg, count);
                    }
                    invLeft[inv.InvoiceID] -= part;
                    free -= part;
                    count++;
                }
            }
        }
        return ("", count);
    }

    /// <summary>lstAllocations: the links of the payments of a party, the newest first.</summary>
    public async Task<List<AllocationRow>> AllocationsAsync(string kind, int partyId)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (Kind(kind) == "C")
        {
            return await (from a in db.CustomerAllocations.AsNoTracking()
                          join p in db.CustomerPayments.AsNoTracking() on a.PaymentID equals p.PaymentID
                          join h in db.SalesInvoices.AsNoTracking() on a.SalesInvoiceID equals h.SalesInvoiceID
                          where p.CustomerID == partyId
                          orderby a.AllocationID descending
                          select new AllocationRow(a.AllocationID, p.PaymentNumber, h.InvoiceNumber, a.Amount, a.CreatedAt)).ToListAsync();
        }
        return await (from a in db.SupplierAllocations.AsNoTracking()
                      join p in db.SupplierPayments.AsNoTracking() on a.PaymentID equals p.PaymentID
                      join h in db.PurchaseInvoices.AsNoTracking() on a.PurchaseInvoiceID equals h.PurchaseInvoiceID
                      where p.SupplierID == partyId
                      orderby a.AllocationID descending
                      select new AllocationRow(a.AllocationID, p.PaymentNumber, h.InvoiceNumber, a.Amount, a.CreatedAt)).ToListAsync();
    }

    /// <summary>The payments and the invoices of a party for the page (AllocationRefresh): the invoices with something free, by due date.</summary>
    public async Task<(List<PaymentFreeRow> Payments, List<InvoiceFreeRow> Invoices)> FreeAsync(string kind, int partyId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var pays = await PaymentsFreeAsync(db, kind, partyId);
        var invs = (await InvoicesFreeAsync(db, kind, partyId)).Where(i => i.Free > 0).OrderBy(i => i.DueDate ?? i.InvoiceDate).ToList();
        return (pays, invs);
    }

    /// <summary>cboParty of frmAllocation: customers who buy on credit or have a balance; every supplier.</summary>
    public async Task<List<(int Id, string Name)>> PartiesAsync(string kind, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (Kind(kind) == "C")
        {
            var c = await db.Customers.AsNoTracking().Where(x => x.AllowCredit || x.CurrentBalance != 0).ToListAsync();
            return c.Select(x => (x.CustomerID, SalesService.Name(x.CustomerName, x.CustomerNameEn, english))).OrderBy(x => x.Item2).ToList();
        }
        var s = await db.Suppliers.AsNoTracking().ToListAsync();
        return s.Select(x => (x.SupplierID, SalesService.Name(x.SupplierName, x.SupplierNameEn, english))).OrderBy(x => x.Item2).ToList();
    }
}
