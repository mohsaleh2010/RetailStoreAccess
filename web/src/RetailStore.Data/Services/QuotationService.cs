using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Domain.Sales;

namespace RetailStore.Data.Services;

/// <summary>A line of a quotation on the page: QuotationLineID = an existing line, null = a new one; UnitPrice 0 = the price it
/// starts with (QuotationDefaultPrice).</summary>
public sealed record QuotationLineInput(int? QuotationLineID, int ProductID, decimal Quantity, decimal UnitPrice);

/// <summary>A new draft quotation (modQuotations.CreateQuotation) with its lines.</summary>
public sealed record QuotationRequest(int CustomerID, DateTime? ValidUntil, string? Terms, string? Notes,
                                      IReadOnlyList<QuotationLineInput> Lines);

/// <summary>A line of a quotation: Value = Quantity x UnitPrice (the value of a draft), NetAmount / Tax / LineTotal = what the
/// invoice engine gave it when the quotation was issued.</summary>
public sealed record QuotationLineView(int QuotationLineID, int ProductID, string ProductCode, string ProductName, string UnitName,
                                       decimal Quantity, decimal UnitPrice, decimal Value, decimal NetAmount, decimal Tax, decimal LineTotal);

/// <summary>A quotation (QuotationShow, qryQuotationPrint): Status = what is stored, State = what is shown (EXPIRED is computed).</summary>
public sealed record QuotationView(int QuotationID, string QuotationNumber, DateTime QuoteDate, int CustomerID, string CustomerName,
                                   string? CustomerVAT, string? CustomerMobile, DateTime ValidUntil, string Status, string State,
                                   DateTime? IssuedAt, decimal SubTotal, decimal Tax, decimal TotalAmount, decimal Value,
                                   int? SalesOrderID, string? OrderNumber, int? SalesInvoiceID, string? InvoiceNumber,
                                   string EmployeeName, string? Terms, string? Notes, List<QuotationLineView> Lines);

public sealed record QuotationRow(int QuotationID, string QuotationNumber, DateTime QuoteDate, string CustomerName, DateTime ValidUntil,
                                  string State, int LineCount, decimal Amount);

/// <summary>The customer quotations (modQuotations, docs/75) on the web (plan 8, batch 8D-2, docs/95): the same checks, their order
/// and their Arabic messages, the same rows and audit lines. A quotation is a draft, issued (its lines and totals priced by the
/// invoice engine, InvoiceCalculator = CalcRun), then turned into a draft customer order or a sales invoice
/// (SalesService.PostSaleAsync with quotationId = PostSaleFromCart with QuotationID), or rejected; EXPIRED is computed, never
/// stored (QuotationStateFor). The screen checks of frmQuotation come first (CanOpenScreen, CanScreenAction).</summary>
public sealed class QuotationService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string QuotationForm = "frmQuotation";

    /// <summary>modQuotations.QUOTE_VALID_DAYS: the default validity of a new quotation.</summary>
    public const int ValidDays = 14;

    private SalesService Sales => new(factory, permissions);

    private static string Name(string arabic, string? english, bool inEnglish) => SalesService.Name(arabic, english, inEnglish);

    private const string NoPermission = "ليست لديك صلاحية عروض الأسعار.";
    private const string DraftLinesOnly = "تُعدَّل أسطر المسودة فقط. أعد العرض لمسودة أولًا.";

    /// <summary>The screen (CanOpenScreen, then CanScreenAction of the button), then HasPermission("QUOTATIONS").</summary>
    private async Task<string> PermissionAsync(int employeeId, ScreenAction action)
    {
        string msg = await permissions.OpenProblemAsync(employeeId, QuotationForm);
        if (msg.Length == 0)
        {
            msg = await permissions.ActionProblemAsync(employeeId, QuotationForm, action);
        }
        if (msg.Length > 0)
        {
            return msg;
        }
        return await permissions.HasPermissionAsync(employeeId, "QUOTATIONS") ? "" : NoPermission;
    }

    /// <summary>modQuotations.QuotationStateFor: an issued quotation past its validity date is EXPIRED.</summary>
    public static string StateFor(string status, DateTime? validUntil, DateTime today) =>
        status == "ISSUED" && validUntil is { } v && v.Date < today.Date ? "EXPIRED" : status;

    /// <summary>modQuotations.QuotationStatusName.</summary>
    public static string StatusName(string state) => state switch
    {
        "DRAFT" => "مسودة",
        "ISSUED" => "صادر",
        "EXPIRED" => "منتهي الصلاحية",
        "ORDERED" => "تحوّل إلى طلبية",
        "INVOICED" => "تحوّل إلى فاتورة",
        "REJECTED" => "رفضه العميل",
        _ => state,
    };

    /// <summary>modQuotations.QuotationLineProblem after «اختر الصنف.» (a product id of 0): a product that is not in the table
    /// reads as not active (Nz(IsActive, 0)).</summary>
    public static string LineProblem(Products? p, decimal qty, decimal price)
    {
        if (p is null || !p.IsActive)
        {
            return "الصنف غير نشط.";
        }
        if (qty <= 0)
        {
            return "الكمية أكبر من صفر.";
        }
        return price < 0 ? "السعر لا يكون سالبًا." : "";
    }

    private static async Task<string> LinesProblemAsync(RetailDbContext db, IReadOnlyList<QuotationLineInput> lines)
    {
        foreach (var l in lines)
        {
            if (l.ProductID == 0)
            {
                return "اختر الصنف.";
            }
            var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == l.ProductID);
            string problem = LineProblem(p, l.Quantity, l.UnitPrice);
            if (problem.Length > 0)
            {
                return problem;
            }
        }
        return "";
    }

    /// <summary>modSalesReps.SalesRepFor: the rep of the open rep day, else the active rep of the customer, else the user's.</summary>
    private static async Task<int?> RepForAsync(RetailDbContext db, ActingUser user, int customerId) =>
        user.RepDay?.SalesRepID ?? await RepService.SalesRepForAsync(db, customerId, user.EmployeeID);

    /// <summary>modQuotations.QuotationDefaultPrice: the customer's price list, else the price list of the customer's rep or the
    /// selling price, less the discount of the customer's list (the same as an order line).</summary>
    private static async Task<decimal> DefaultPriceAsync(RetailDbContext db, ActingUser user, int customerId, int productId) =>
        await RepService.OrderDefaultPriceAsync(db, customerId, await RepForAsync(db, user, customerId), productId);

    /// <summary>The price a new line starts with (QuotationLineBeforeUpdate: a price of 0 takes QuotationDefaultPrice).</summary>
    public async Task<decimal> StartPriceAsync(ActingUser user, int customerId, int productId)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (customerId == 0 || !await db.Products.AnyAsync(p => p.ProductID == productId))
        {
            return 0;
        }
        return await DefaultPriceAsync(db, user, customerId, productId);
    }

    // ------------------------------------------------------------------ the way of a quotation

    /// <summary>modQuotations.CreateQuotation, then its lines (QuotationLineBeforeUpdate checks each line with QuotationLineProblem
    /// and gives a price of 0 its QuotationDefaultPrice).</summary>
    public async Task<StockResult> CreateAsync(ActingUser user, QuotationRequest req)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        msg = await NewProblemAsync(db, req.CustomerID, req.ValidUntil);
        if (msg.Length == 0)
        {
            msg = await LinesProblemAsync(db, req.Lines);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var q = await AddQuotationAsync(db, user, req.CustomerID, req.ValidUntil!.Value, req.Terms, req.Notes);
        await WriteLinesAsync(db, user, q, req.Lines);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", q.QuotationID, q.QuotationNumber);
    }

    /// <summary>The checks of CreateQuotation after its permission.</summary>
    private static async Task<string> NewProblemAsync(RetailDbContext db, int customerId, DateTime? validUntil)
    {
        if (!await StockNoteService.PartyIsActiveAsync(db, "DELIVERY", customerId))
        {
            return "اختر العميل.";
        }
        if (validUntil is null)
        {
            return "اكتب تاريخ صلاحية العرض («ساري حتى»).";
        }
        return validUntil.Value.Date < DateTime.Today ? "تاريخ الصلاحية مضى." : "";
    }

    private static async Task<Quotations> AddQuotationAsync(RetailDbContext db, ActingUser user, int customerId, DateTime validUntil,
                                                            string? terms, string? notes)
    {
        var q = new Quotations
        {
            QuotationNumber = await NumberSequences.NextNumberAsync(db, "QUOTATION"), QuoteDate = DateTime.Now, CustomerID = customerId,
            ValidUntil = validUntil.Date, Status = "DRAFT", SubTotal = 0, Tax = 0, TotalAmount = 0, EmployeeID = user.EmployeeID,
            Terms = SalesService.Clip(terms?.Trim(), 255) is { Length: > 0 } t ? t : null,
            Notes = SalesService.Clip(notes?.Trim(), 255) is { Length: > 0 } n ? n : null,
        };
        db.Quotations.Add(q);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "QUOTATION_NEW", "Quotations", q.QuotationID.ToString());
        await db.SaveChangesAsync();
        return q;
    }

    /// <summary>The lines of a draft (frmQuotationLines: «تُعدَّل أسطر المسودة فقط», each line checked, AuditFormBefore /
    /// AuditFormAfter; QuotationRemoveLine for a line left out: QUOTATION_LINE_DELETE). The validity, terms and notes of the draft
    /// change with them.</summary>
    public async Task<StockResult> SaveLinesAsync(ActingUser user, int quotationId, IReadOnlyList<QuotationLineInput> lines)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var q = await db.Quotations.FirstOrDefaultAsync(x => x.QuotationID == quotationId);
        if (q is null || q.Status != "DRAFT")
        {
            return StockResult.Refused(DraftLinesOnly);
        }
        msg = await LinesProblemAsync(db, lines);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        await WriteLinesAsync(db, user, q, lines);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", quotationId, q.QuotationNumber);
    }

    private static async Task WriteLinesAsync(RetailDbContext db, ActingUser user, Quotations q, IReadOnlyList<QuotationLineInput> lines)
    {
        var current = await db.QuotationLines.Where(x => x.QuotationID == q.QuotationID).ToListAsync();
        var kept = lines.Where(l => l.QuotationLineID is not null).Select(l => l.QuotationLineID!.Value).ToHashSet();
        foreach (var gone in current.Where(c => !kept.Contains(c.QuotationLineID)))
        {
            var snapshot = Audit.Snapshot("QuotationLines", gone);
            db.QuotationLines.Remove(gone);
            await db.SaveChangesAsync();
            await LineAudit.DeletedAsync(db, user, "QUOTATION_LINE_DELETE", "QuotationLines", gone.QuotationLineID, snapshot);
        }
        foreach (var l in lines)
        {
            decimal price = l.UnitPrice == 0 ? await DefaultPriceAsync(db, user, q.CustomerID, l.ProductID) : l.UnitPrice;
            var row = current.FirstOrDefault(c => c.QuotationLineID == l.QuotationLineID);
            if (row is null)
            {
                row = new QuotationLines { QuotationID = q.QuotationID, ProductID = l.ProductID, Quantity = l.Quantity, UnitPrice = price };
                db.QuotationLines.Add(row);
                await db.SaveChangesAsync();
                await LineAudit.AddedAsync(db, user, "QuotationLines", row.QuotationLineID, row);
            }
            else if (row.ProductID != l.ProductID || row.Quantity != l.Quantity || row.UnitPrice != price)
            {
                var before = Audit.Snapshot("QuotationLines", row);
                row.ProductID = l.ProductID;
                row.Quantity = l.Quantity;
                row.UnitPrice = price;
                await db.SaveChangesAsync();
                await LineAudit.EditedAsync(db, user, "EDIT", "QuotationLines", row.QuotationLineID, before, row);
            }
        }
    }

    /// <summary>modQuotations.IssueQuotation: DRAFT -> ISSUED; the lines are priced by the invoice engine (CalcRun) and the totals
    /// kept on the quotation; a price other than the customer's price (QuotationDefaultPrice) needs PRICE_OVERRIDE.</summary>
    public async Task<StockResult> IssueAsync(ActingUser user, int quotationId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var q = await db.Quotations.FirstOrDefaultAsync(x => x.QuotationID == quotationId);
        if (q is null || q.Status != "DRAFT")
        {
            return StockResult.Refused("يُصدر العرض وهو مسودة.");
        }
        if (!await StockNoteService.PartyIsActiveAsync(db, "DELIVERY", q.CustomerID))
        {
            return StockResult.Refused("العميل غير موجود أو غير نشط.");
        }
        if (q.ValidUntil.Date < DateTime.Today)
        {
            return StockResult.Refused("تاريخ صلاحية المسودة مضى. أنشئ منها عرضًا جديدًا بصلاحية جديدة.");
        }
        var settings = await SettingsReader.ReadAsync(db);
        var lines = await (from l in db.QuotationLines
                           join p in db.Products on l.ProductID equals p.ProductID
                           where l.QuotationID == quotationId
                           orderby l.QuotationLineID
                           select new { l, p }).ToListAsync();
        bool priceChanged = false;
        var calcLines = new List<CalcLineIn>();
        foreach (var x in lines)
        {
            if (msg.Length == 0)
            {
                msg = LineProblem(x.p, x.l.Quantity, x.l.UnitPrice);
            }
            if (x.l.UnitPrice != await DefaultPriceAsync(db, user, q.CustomerID, x.p.ProductID))
            {
                priceChanged = true;
            }
            calcLines.Add(new CalcLineIn(x.l.Quantity, x.l.UnitPrice, 0, (x.p.VATCategory ?? "S") == "S" ? settings.VATRate : 0));
        }
        if (msg.Length == 0 && lines.Count == 0)
        {
            msg = "أضف الأصناف وكمياتها أولًا.";
        }
        if (msg.Length == 0 && priceChanged && !await permissions.HasPermissionAsync(user.EmployeeID, "PRICE_OVERRIDE"))
        {
            msg = "في العرض سعر يختلف عن سعر العميل، ولا تملك صلاحية تعديل سعر البيع.";
        }
        CalcResult? calc = null;
        if (msg.Length == 0)
        {
            calc = InvoiceCalculator.Calc(calcLines, 0, settings.PricesIncludeVAT);
            msg = calc.Problem;
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        for (int i = 0; i < lines.Count; i++)
        {
            lines[i].l.NetAmount = calc!.Lines[i].Net;
            lines[i].l.Tax = calc.Lines[i].Tax;
            lines[i].l.LineTotal = calc.Lines[i].Total;
        }
        q.Status = "ISSUED";
        q.IssuedAt = DateTime.Now;
        q.SubTotal = calc!.Taxable;
        q.Tax = calc.Tax;
        q.TotalAmount = calc.Total;
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "QUOTATION_ISSUE", "Quotations", quotationId.ToString(), "Total=" + InvoiceCalculator.Plain(calc.Total));
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", quotationId, q.QuotationNumber);
    }

    /// <summary>modQuotations.UnissueQuotation: back to a draft (its lines can be changed again) while it was not turned into an
    /// order or an invoice.</summary>
    public async Task<StockResult> UnissueAsync(ActingUser user, int quotationId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var q = await db.Quotations.FirstOrDefaultAsync(x => x.QuotationID == quotationId);
        if (q is null || q.Status != "ISSUED")
        {
            return StockResult.Refused("يعود للمسودة العرض الصادر الذي لم يتحوّل.");
        }
        var before = Audit.Snapshot("Quotations", q);
        q.Status = "DRAFT";
        q.IssuedAt = null;
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "QUOTATION_UNISSUE", "Quotations", quotationId, before, q);
        return new StockResult(SaveStatus.Saved, "", quotationId, q.QuotationNumber);
    }

    /// <summary>modQuotations.RejectQuotation: a draft or an issued quotation the customer refused.</summary>
    public async Task<StockResult> RejectAsync(ActingUser user, int quotationId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var q = await db.Quotations.FirstOrDefaultAsync(x => x.QuotationID == quotationId);
        string st = q?.Status ?? "";
        if (st != "DRAFT" && st != "ISSUED")
        {
            return StockResult.Refused("تحوّل العرض أو رُفض من قبل.");
        }
        var before = Audit.Snapshot("Quotations", q!);
        q!.Status = "REJECTED";
        await db.SaveChangesAsync();
        await LineAudit.EditedAsync(db, user, "QUOTATION_REJECT", "Quotations", quotationId, before, q);
        return new StockResult(SaveStatus.Saved, "", quotationId, q.QuotationNumber);
    }

    /// <summary>modQuotations.DeleteQuotation: a draft only; its lines go with it.</summary>
    public async Task<StockResult> DeleteAsync(ActingUser user, int quotationId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Delete);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var q = await db.Quotations.FirstOrDefaultAsync(x => x.QuotationID == quotationId);
        if (q is null || q.Status != "DRAFT")
        {
            return StockResult.Refused("تُحذف المسودة فقط. العرض الصادر يُرفض بدل حذفه.");
        }
        var snapshot = Audit.Snapshot("Quotations", q);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.QuotationLines.RemoveRange(await db.QuotationLines.Where(x => x.QuotationID == quotationId).ToListAsync());
        db.Quotations.Remove(q);
        await db.SaveChangesAsync();
        await LineAudit.DeletedAsync(db, user, "QUOTATION_DELETE", "Quotations", quotationId, snapshot);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", quotationId, q.QuotationNumber);
    }

    /// <summary>modQuotations.CopyQuotation: a new draft for the same customer with the same lines, prices, terms and notes (an
    /// expired or rejected quotation is quoted again this way). Id of the result = the new quotation.</summary>
    public async Task<StockResult> CopyAsync(ActingUser user, int quotationId, DateTime? validUntil)
    {
        await using var db = await factory.CreateDbContextAsync();
        var src = await db.Quotations.AsNoTracking().FirstOrDefaultAsync(x => x.QuotationID == quotationId);
        if (src is null)
        {
            return StockResult.Refused("اختر العرض.");
        }
        // CreateQuotation
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Add);
        if (msg.Length == 0)
        {
            msg = await NewProblemAsync(db, src.CustomerID, validUntil);
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var q = await AddQuotationAsync(db, user, src.CustomerID, validUntil!.Value, src.Terms, src.Notes);
        foreach (var l in await db.QuotationLines.AsNoTracking().Where(x => x.QuotationID == quotationId).OrderBy(x => x.QuotationLineID).ToListAsync())
        {
            db.QuotationLines.Add(new QuotationLines
            {
                QuotationID = q.QuotationID, ProductID = l.ProductID, Quantity = l.Quantity, UnitPrice = l.UnitPrice, NetAmount = 0, Tax = 0, LineTotal = 0,
            });
        }
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "QUOTATION_COPY", "Quotations", quotationId.ToString(), "New=" + q.QuotationID);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", q.QuotationID, q.QuotationNumber);
    }

    // ------------------------------------------------------------------ turning a quotation into an order or an invoice

    /// <summary>modQuotations.QuotationConvertProblem: before an order or an invoice is made from a quotation.</summary>
    private static async Task<string> ConvertProblemAsync(RetailDbContext db, Quotations? q)
    {
        string msg = StateFor(q?.Status ?? "", q?.ValidUntil, DateTime.Today) switch
        {
            "ISSUED" => "",
            "EXPIRED" => "انتهت صلاحية العرض. أنشئ منه عرضًا جديدًا («عرض جديد منه») وأصدره.",
            "DRAFT" => "أصدر العرض أولًا.",
            "ORDERED" or "INVOICED" => "تحوّل هذا العرض من قبل.",
            _ => "العرض غير موجود أو رفضه العميل.",
        };
        if (msg.Length > 0)
        {
            return msg;
        }
        return await StockNoteService.PartyIsActiveAsync(db, "DELIVERY", q!.CustomerID) ? "" : "العميل غير موجود أو غير نشط.";
    }

    /// <summary>modQuotations.QuotationToOrder: a draft customer order (CreateSalesOrder) in the user's warehouse with the lines of
    /// the quotation at its prices; the user approves it on the orders page (approving reserves the stock). Id of the result =
    /// the order.</summary>
    public async Task<StockResult> ToOrderAsync(ActingUser user, int quotationId)
    {
        string msg = await PermissionAsync(user.EmployeeID, ScreenAction.Edit);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var q = await db.Quotations.FirstOrDefaultAsync(x => x.QuotationID == quotationId);
        msg = await ConvertProblemAsync(db, q);
        var lines = await db.QuotationLines.AsNoTracking().Where(x => x.QuotationID == quotationId).OrderBy(x => x.QuotationLineID).ToListAsync();
        if (msg.Length == 0)
        {
            foreach (var l in lines)
            {
                var p = await db.Products.AsNoTracking().FirstOrDefaultAsync(x => x.ProductID == l.ProductID);
                msg = RepService.LineProblem(p, l.Quantity, l.UnitPrice);                 // SalesOrderLineProblem
                if (msg.Length > 0)
                {
                    break;
                }
            }
            if (msg.Length > 0)
            {
                msg = msg + "\n" + "حوّل العرض إلى فاتورة بدل الطلبية.";
            }
        }
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        // CreateSalesOrder (modSalesOrders): its permission, the customer, the warehouse of the user
        int warehouse = user.RepDay?.WarehouseID ?? await RepService.UserWarehouseAsync(db, user.EmployeeID);
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "SALES_ORDERS"))
        {
            return StockResult.Refused("ليست لديك صلاحية طلبيات العملاء.");
        }
        if (!await db.Warehouses.AnyAsync(w => w.IsActive && w.WarehouseID == warehouse))
        {
            return StockResult.Refused("اختر المخزن.");
        }
        await using var tx = await db.Database.BeginTransactionAsync();
        var o = new SalesOrders
        {
            OrderNumber = await NumberSequences.NextNumberAsync(db, "SALES_ORDER"), OrderDate = DateTime.Now, CustomerID = q!.CustomerID,
            WarehouseID = warehouse, SalesRepID = await RepForAsync(db, user, q.CustomerID), Status = "DRAFT", EmployeeID = user.EmployeeID,
            Notes = "عرض السعر " + q.QuotationNumber,
        };
        db.SalesOrders.Add(o);
        await db.SaveChangesAsync();
        Audit.LogAction(db, user, "SALES_ORDER_NEW", "SalesOrders", o.SalesOrderID.ToString());
        foreach (var l in lines)
        {
            db.SalesOrderLines.Add(new SalesOrderLines { SalesOrderID = o.SalesOrderID, ProductID = l.ProductID, Quantity = l.Quantity, UnitPrice = l.UnitPrice });
        }
        q.Status = "ORDERED";
        q.SalesOrderID = o.SalesOrderID;
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        Audit.LogAction(db, user, "QUOTATION_ORDER", "Quotations", quotationId.ToString(), "Order=" + o.SalesOrderID);
        await db.SaveChangesAsync();
        return new StockResult(SaveStatus.Saved, "", o.SalesOrderID, o.OrderNumber);
    }

    /// <summary>modQuotations.InvoiceQuotation: the sales invoice of the quotation at its prices, from the user's warehouse, paid in
    /// cash or on credit (SalesService.PostSaleAsync with quotationId = PostSaleFromCart with QuotationID). confirmStock = the
    /// user answered yes to the question on the stock.</summary>
    public async Task<SaleResult> InvoiceAsync(ActingUser user, int quotationId, string paymentType, bool confirmStock = false)
    {
        string msg = await permissions.OpenProblemAsync(user.EmployeeID, QuotationForm);
        if (msg.Length == 0)
        {
            msg = await permissions.ActionProblemAsync(user.EmployeeID, QuotationForm, ScreenAction.Edit);
        }
        if (msg.Length > 0)
        {
            return SaleResult.Refused(msg);
        }
        if (!await permissions.HasPermissionAsync(user.EmployeeID, "QUOTATIONS") || !await permissions.HasPermissionAsync(user.EmployeeID, "SALES_POS"))
        {
            return SaleResult.Refused("تحتاج صلاحيتي عروض الأسعار ونقطة البيع.");
        }
        Quotations? q;
        List<QuotationLines> lines;
        await using (var db = await factory.CreateDbContextAsync())
        {
            q = await db.Quotations.AsNoTracking().FirstOrDefaultAsync(x => x.QuotationID == quotationId);
            msg = await ConvertProblemAsync(db, q);
            if (msg.Length == 0 && paymentType != "CASH" && paymentType != "CREDIT")
            {
                msg = "اختر دفع الفاتورة: نقدي أو آجل.";
            }
            if (msg.Length > 0)
            {
                return SaleResult.Refused(msg);
            }
            lines = await db.QuotationLines.AsNoTracking().Where(x => x.QuotationID == quotationId).OrderBy(x => x.QuotationLineID).ToListAsync();
        }
        int? method = paymentType == "CASH" ? SalesService.CashMethodId : null;
        var sale = new SaleRequest(q!.CustomerID, paymentType, method, 0, null, "عرض السعر " + q.QuotationNumber,
                                   lines.Select(l => new CartLine(l.ProductID, l.Quantity, l.UnitPrice)).ToList());
        var result = await Sales.PostSaleAsync(user, sale, confirmStock, quotationId: quotationId);
        if (result.Status == SaveStatus.Saved)
        {
            await using var db = await factory.CreateDbContextAsync();
            Audit.LogAction(db, user, "QUOTATION_INVOICE", "Quotations", quotationId.ToString(), "Invoice=" + result.InvoiceID);
            await db.SaveChangesAsync();
        }
        return result;
    }

    /// <summary>modQuotations.MarkQuotationInvoiced: inside the transaction of the sale.</summary>
    internal static async Task MarkInvoicedAsync(RetailDbContext db, int quotationId, int salesInvoiceId)
    {
        var q = await db.Quotations.FirstAsync(x => x.QuotationID == quotationId);
        q.Status = "INVOICED";
        q.SalesInvoiceID = salesInvoiceId;
        await db.SaveChangesAsync();
    }

    // ------------------------------------------------------------------ lists

    /// <summary>The value of a quotation line before it is issued (QuotationShow: Quantity * UnitPrice).</summary>
    public static decimal LineValue(decimal qty, decimal price) => Math.Round(qty * price, 4, MidpointRounding.ToEven);

    /// <summary>The quotations, newest first (QuotationListRefresh): a state (empty = all; EXPIRED is computed).</summary>
    public async Task<List<QuotationRow>> QuotationsAsync(string? state, bool english, int take = 200)
    {
        await using var db = await factory.CreateDbContextAsync();
        var today = DateTime.Today;
        var q = db.Quotations.AsNoTracking().AsQueryable();
        if (state == "EXPIRED")
        {
            q = q.Where(x => x.Status == "ISSUED" && x.ValidUntil < today);
        }
        else if (state == "ISSUED")
        {
            q = q.Where(x => x.Status == "ISSUED" && x.ValidUntil >= today);
        }
        else if (!string.IsNullOrWhiteSpace(state))
        {
            q = q.Where(x => x.Status == state);
        }
        var rows = await q.OrderByDescending(x => x.QuotationID).Take(take).ToListAsync();
        var ids = rows.Select(r => r.QuotationID).ToList();
        var lines = await db.QuotationLines.AsNoTracking().Where(l => ids.Contains(l.QuotationID)).ToListAsync();
        var customers = await db.Customers.AsNoTracking().ToDictionaryAsync(c => c.CustomerID, c => Name(c.CustomerName, c.CustomerNameEn, english));
        return rows.Select(r =>
        {
            var mine = lines.Where(l => l.QuotationID == r.QuotationID).ToList();
            decimal amount = r.Status == "DRAFT" ? mine.Sum(l => LineValue(l.Quantity, l.UnitPrice)) : r.TotalAmount;
            return new QuotationRow(r.QuotationID, r.QuotationNumber, r.QuoteDate, customers.GetValueOrDefault(r.CustomerID, ""), r.ValidUntil,
                                    StateFor(r.Status, r.ValidUntil, today), mine.Count, amount);
        }).ToList();
    }

    /// <summary>One quotation with its lines (QuotationShow, qryQuotationPrint).</summary>
    public async Task<QuotationView?> QuotationAsync(int quotationId, bool english)
    {
        await using var db = await factory.CreateDbContextAsync();
        var q = await db.Quotations.AsNoTracking().FirstOrDefaultAsync(x => x.QuotationID == quotationId);
        if (q is null)
        {
            return null;
        }
        var units = await db.Units.AsNoTracking().ToDictionaryAsync(u => u.UnitID);
        var lines = await (from l in db.QuotationLines.AsNoTracking()
                           join p in db.Products on l.ProductID equals p.ProductID
                           where l.QuotationID == quotationId
                           orderby l.QuotationLineID
                           select new { l, p }).ToListAsync();
        var views = lines.Select(x => new QuotationLineView(x.l.QuotationLineID, x.p.ProductID, x.p.ProductCode,
                                                            Name(x.p.ProductName, x.p.ProductNameEn, english),
                                                            units.TryGetValue(x.p.UnitID, out var u) ? Name(u.UnitName, u.UnitNameEn, english) : "",
                                                            x.l.Quantity, x.l.UnitPrice, LineValue(x.l.Quantity, x.l.UnitPrice),
                                                            x.l.NetAmount, x.l.Tax, x.l.LineTotal)).ToList();
        var c = await db.Customers.AsNoTracking().FirstOrDefaultAsync(x => x.CustomerID == q.CustomerID);
        string employee = await db.Employees.Where(e => e.EmployeeID == q.EmployeeID).Select(e => e.EmployeeName).FirstOrDefaultAsync() ?? "";
        string? order = q.SalesOrderID is { } o ? await db.SalesOrders.Where(x => x.SalesOrderID == o).Select(x => x.OrderNumber).FirstOrDefaultAsync() : null;
        string? invoice = q.SalesInvoiceID is { } i ? await db.SalesInvoices.Where(x => x.SalesInvoiceID == i).Select(x => x.InvoiceNumber).FirstOrDefaultAsync() : null;
        return new QuotationView(q.QuotationID, q.QuotationNumber, q.QuoteDate, q.CustomerID, c is null ? "" : Name(c.CustomerName, c.CustomerNameEn, english),
                                 c?.VATNumber, c?.Mobile, q.ValidUntil, q.Status, StateFor(q.Status, q.ValidUntil, DateTime.Today), q.IssuedAt,
                                 q.SubTotal, q.Tax, q.TotalAmount, views.Sum(v => v.Value), q.SalesOrderID, order, q.SalesInvoiceID, invoice,
                                 employee, q.Terms, q.Notes, views);
    }
}
