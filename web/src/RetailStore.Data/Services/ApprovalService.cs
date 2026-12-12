using System.Globalization;
using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;

namespace RetailStore.Data.Services;

/// <summary>A level of approval as typed on the screen.</summary>
public sealed record ApprovalRuleRequest(string? DocType, int LevelNo, decimal? MinAmount, int RoleID, bool IsActive = true,
                                         string? Notes = null);

/// <summary>A row of ApprovalRuleQuery.</summary>
public sealed record ApprovalRuleRow(int RuleID, string DocType, int LevelNo, decimal MinAmount, int RoleID, string RoleName, bool IsActive,
                                     string? Notes);

/// <summary>A row of ApprovalListQuery: Status PENDING / APPROVED / REJECTED / CANCELLED / USED; WaitingRoleID = the role of the
/// level that waits (pending only).</summary>
public sealed record ApprovalRow(int RequestID, string RequestNumber, string DocType, int? DocID, string? DocNumber, decimal Amount,
                                 decimal DiscountPercent, int? CustomerID, int? ExpenseTypeID, string? Description, string Status,
                                 int CurrentLevel, int LevelCount, int RequestedBy, string RequesterName, DateTime RequestedAt,
                                 DateTime? DecidedAt, string? UsedDocNumber, DateTime? UsedAt, int? WaitingRoleID, string? WaitingRoleName);

/// <summary>A row of ApprovalStepQuery: Decision PENDING / APPROVED / REJECTED.</summary>
public sealed record ApprovalStepRow(int StepID, int RequestID, int LevelNo, int RoleID, string RoleName, string Decision, int? DecidedBy,
                                     string? DeciderName, DateTime? DecidedAt, string? Comment);

/// <summary>The multi-level approval workflow (modApprovals, docs/125, module 18 of docs/69) on the web: the same checks, their order
/// and their Arabic messages, the same rows. The levels of each kind (PURCHASE_ORDER, DISCOUNT, EXPENSE) need the permission
/// APPROVALS; a request is made by the gate (GateAsync) of the document that needs it - approving a purchase order, a sale whose
/// discount is above the user's limit, a cash expense voucher - and decided level after level by a user of the role of the level
/// who did not ask for it; an approved request is used once inside the transaction of its document (MarkUsedAsync).</summary>
public sealed class ApprovalService(IDbContextFactory<RetailDbContext> factory, PermissionService permissions)
{
    public const string Form = "frmApprovals";
    public static readonly string[] DocTypes = ["PURCHASE_ORDER", "DISCOUNT", "EXPENSE"];
    private const decimal MoneyTolerance = 0.005m;
    private const double RateTolerance = 0.00005;
    private const string NoPermission = "ليست لديك صلاحية سير الاعتماد.";
    private const string NotPending = "الطلب ليس بانتظار الاعتماد.";

    public Task<string> OpenProblemAsync(int employeeId) => permissions.OpenProblemAsync(employeeId, Form);

    public Task<bool> CanManageAsync(int employeeId) => permissions.HasPermissionAsync(employeeId, "APPROVALS");

    private static Task<int> RoleOfAsync(RetailDbContext db, int employeeId) =>
        db.Employees.Where(e => e.EmployeeID == employeeId).Select(e => e.RoleID).FirstOrDefaultAsync();

    // ------------------------------------------------------------------ the rules

    /// <summary>modApprovals.ApprovalMatches: whether a request covers this document.</summary>
    public static bool Matches(ApprovalRequests r, string docType, int userId, decimal amount, double pct, int customerId,
                               int expenseTypeId, int docId)
    {
        if (r.DocType != docType || r.Amount < amount - MoneyTolerance)
        {
            return false;
        }
        if (docType == "PURCHASE_ORDER")
        {
            return (r.DocID ?? 0) == docId;
        }
        if (r.RequestedBy != userId)
        {
            return false;
        }
        if (docType == "DISCOUNT")
        {
            return (double)r.DiscountPercent >= pct - RateTolerance && (r.CustomerID is null || r.CustomerID == customerId);
        }
        return (r.ExpenseTypeID ?? 0) == expenseTypeId;
    }

    /// <summary>The levels a request of this kind and amount needs (modApprovals.ApprovalLevelCount), in order.</summary>
    public static async Task<List<ApprovalRules>> LevelsAsync(RetailDbContext db, string docType, decimal amount) =>
        (await db.ApprovalRules.AsNoTracking().Where(r => r.IsActive && r.DocType == docType).ToListAsync())
        .Where(r => r.MinAmount <= amount + MoneyTolerance).OrderBy(r => r.LevelNo).ToList();

    public static string SentMessage(string number) => "يحتاج هذا اعتمادًا: أُرسل طلب الاعتماد" + " " + number + "؛ أعد المحاولة بعد اعتماده.";

    public static string WaitMessage(string number) => "طلب الاعتماد" + " " + number + " بانتظار القرار؛ أعد المحاولة بعد اعتماده.";

    /// <summary>modApprovals.ApprovalGate: ("", 0) = no approval needed; ("", id) = an approved request to use (MarkUsedAsync inside the
    /// document's transaction); otherwise the message: a pending request covers it, or a new one was sent.</summary>
    public static async Task<(string Message, int RequestID)> GateAsync(RetailDbContext db, ActingUser user, string docType, decimal amount,
                                                                        double pct, int customerId, int expenseTypeId, int docId,
                                                                        string docNumber, string description)
    {
        var levels = await LevelsAsync(db, docType, amount);
        if (levels.Count == 0)
        {
            return ("", 0);
        }
        var found = (await db.ApprovalRequests.AsNoTracking()
                             .Where(r => (r.Status == "APPROVED" || r.Status == "PENDING") && r.DocType == docType)
                             .OrderBy(r => r.RequestID).ToListAsync())
                    .Where(r => Matches(r, docType, user.EmployeeID, amount, pct, customerId, expenseTypeId, docId)).ToList();
        var approved = found.FirstOrDefault(r => r.Status == "APPROVED");
        if (approved is not null)
        {
            return ("", approved.RequestID);
        }
        var waiting = found.FirstOrDefault(r => r.Status == "PENDING");
        if (waiting is not null)
        {
            return (WaitMessage(waiting.RequestNumber), 0);
        }
        return (SentMessage(await CreateRequestAsync(db, user, docType, amount, pct, customerId, expenseTypeId, docId, docNumber,
                                                     description, levels)), 0);
    }

    /// <summary>modApprovals.CreateApprovalRequest: the request and its levels frozen from the rules of today, in one transaction.</summary>
    private static async Task<string> CreateRequestAsync(RetailDbContext db, ActingUser user, string docType, decimal amount, double pct,
                                                         int customerId, int expenseTypeId, int docId, string docNumber, string description,
                                                         List<ApprovalRules> levels)
    {
        bool own = db.Database.CurrentTransaction is null;
        var tx = own ? await db.Database.BeginTransactionAsync() : null;
        try
        {
            var req = new ApprovalRequests
            {
                RequestNumber = await NumberSequences.NextNumberAsync(db, "APPROVAL"), DocType = docType, DocID = docId > 0 ? docId : null,
                DocNumber = SalesService.Clip(docNumber, 20) is { Length: > 0 } n ? n : null, Amount = amount,
                DiscountPercent = (decimal)Math.Round(pct, 6), CustomerID = customerId > 0 ? customerId : null,
                ExpenseTypeID = expenseTypeId > 0 ? expenseTypeId : null,
                Description = description.Trim().Length > 0 ? SalesService.Clip(description.Trim(), 255) : null, Status = "PENDING",
                CurrentLevel = (short)levels[0].LevelNo, LevelCount = (short)levels.Count, RequestedBy = user.EmployeeID,
                RequestedAt = DateTime.Now,
            };
            db.ApprovalRequests.Add(req);
            await db.SaveChangesAsync();
            foreach (var l in levels)
            {
                db.ApprovalSteps.Add(new ApprovalSteps { RequestID = req.RequestID, LevelNo = l.LevelNo, RoleID = l.RoleID, Decision = "PENDING" });
            }
            Audit.LogAction(db, user, "APPROVAL_REQUEST", "ApprovalRequests", req.RequestNumber,
                            docType + " Amount=" + Domain.Sales.InvoiceCalculator.Plain(amount));
            await db.SaveChangesAsync();
            if (tx is not null)
            {
                await tx.CommitAsync();
            }
            return req.RequestNumber;
        }
        finally
        {
            if (tx is not null)
            {
                await tx.DisposeAsync();
            }
        }
    }

    /// <summary>modApprovals.MarkApprovalUsed: inside the transaction of the document, the approved request is used once (the caller
    /// saves).</summary>
    public static async Task MarkUsedAsync(RetailDbContext db, int requestId, string docNumber)
    {
        var r = await db.ApprovalRequests.FirstOrDefaultAsync(x => x.RequestID == requestId);
        if (r is null || r.Status != "APPROVED")
        {
            throw new InvalidOperationException("طلب الاعتماد لم يعد معتمدًا.");
        }
        r.Status = "USED";
        r.UsedDocNumber = SalesService.Clip(docNumber, 20);
        r.UsedAt = DateTime.Now;
    }

    // ------------------------------------------------------------------ the levels

    /// <summary>modApprovals.ApprovalRuleProblem.</summary>
    public async Task<string> RuleProblemAsync(int employeeId, int ruleId, ApprovalRuleRequest req)
    {
        if (!await CanManageAsync(employeeId))
        {
            return "ليست لديك صلاحية سير الاعتماد.";
        }
        if (!DocTypes.Contains(req.DocType ?? ""))
        {
            return "اختر نوع الطلب (أمر شراء، خصم، مصروف).";
        }
        if (req.LevelNo < 1 || req.LevelNo > 9)
        {
            return "المستوى من 1 إلى 9.";
        }
        if (req.MinAmount < 0)
        {
            return "حد المبلغ لا يكون سالبًا.";
        }
        await using var db = await factory.CreateDbContextAsync();
        if (!await db.Roles.AnyAsync(r => r.RoleID == req.RoleID))
        {
            return "اختر دور المعتمِد.";
        }
        if (await db.ApprovalRules.AnyAsync(r => r.DocType == req.DocType && r.LevelNo == req.LevelNo && r.RuleID != ruleId))
        {
            return "هذا المستوى معرّف لهذا النوع من قبل.";
        }
        return "";
    }

    /// <summary>modApprovals.SaveApprovalRule: a new level (id 0) or one changed.</summary>
    public async Task<StockResult> SaveRuleAsync(ActingUser user, int ruleId, ApprovalRuleRequest req)
    {
        string msg = await RuleProblemAsync(user.EmployeeID, ruleId, req);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var r = ruleId > 0 ? await db.ApprovalRules.FirstOrDefaultAsync(x => x.RuleID == ruleId) : null;
        if (ruleId > 0 && r is null)
        {
            return StockResult.Refused("اختر المستوى.");
        }
        var before = r is null ? null : Audit.Snapshot("ApprovalRules", r);
        if (r is null)
        {
            r = new ApprovalRules();
            db.ApprovalRules.Add(r);
        }
        r.DocType = req.DocType!;
        r.LevelNo = (short)req.LevelNo;
        r.MinAmount = req.MinAmount ?? 0;
        r.RoleID = req.RoleID;
        r.IsActive = req.IsActive;
        string notes = (req.Notes ?? "").Trim();
        r.Notes = notes.Length > 0 ? SalesService.Clip(notes, 100) : null;
        await using var tx = await db.Database.BeginTransactionAsync();
        await db.SaveChangesAsync();
        string id = r.RuleID.ToString(CultureInfo.InvariantCulture);
        if (before is null)
        {
            Audit.LogAction(db, user, "APPROVAL_RULE_ADD", "ApprovalRules", id, req.DocType + " L" + req.LevelNo);
            await db.SaveChangesAsync();
        }
        else
        {
            var after = Audit.Snapshot("ApprovalRules", r);
            await Audit.WriteAsync(db, user, "APPROVAL_RULE_EDIT", "ApprovalRules", id, Audit.Label(after.Select(s => (s.Field, s.Value))),
                                   Changes(before, after));
        }
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", r.RuleID);
    }

    /// <summary>modApprovals.DeleteApprovalRule: the requests keep their levels.</summary>
    public async Task<StockResult> DeleteRuleAsync(ActingUser user, int ruleId)
    {
        if (!await CanManageAsync(user.EmployeeID))
        {
            return StockResult.Refused(NoPermission);
        }
        await using var db = await factory.CreateDbContextAsync();
        var r = await db.ApprovalRules.FirstOrDefaultAsync(x => x.RuleID == ruleId);
        if (r is null)
        {
            return new StockResult(SaveStatus.Saved, "");
        }
        var snapshot = Audit.Snapshot("ApprovalRules", r);
        await using var tx = await db.Database.BeginTransactionAsync();
        db.ApprovalRules.Remove(r);
        await db.SaveChangesAsync();
        var changes = snapshot.Where(s => !Audit.IsEmpty(s.Value))
                              .Select(s => new AuditChange(s.Field, s.Caption, Audit.ValueText(s.Value), "")).ToList();
        await Audit.WriteAsync(db, user, "APPROVAL_RULE_DELETE", "ApprovalRules", ruleId.ToString(CultureInfo.InvariantCulture),
                               Audit.Label(snapshot.Select(s => (s.Field, s.Value))), changes);
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", ruleId);
    }

    private static List<AuditChange> Changes(List<(string Field, string Caption, object? Value)> before,
                                             List<(string Field, string Caption, object? Value)> after) =>
        before.Zip(after).Where(x => !Audit.SameValue(x.First.Value, x.Second.Value))
              .Select(x => new AuditChange(x.First.Field, x.First.Caption, Audit.ValueText(x.First.Value), Audit.ValueText(x.Second.Value)))
              .ToList();

    // ------------------------------------------------------------------ the decisions

    /// <summary>modApprovals.DecideProblem.</summary>
    public async Task<string> DecideProblemAsync(int employeeId, int requestId, bool approve, string? comment)
    {
        await using var db = await factory.CreateDbContextAsync();
        var r = await db.ApprovalRequests.AsNoTracking().FirstOrDefaultAsync(x => x.RequestID == requestId);
        if (r is null || r.Status != "PENDING")
        {
            return "الطلب ليس بانتظار الاعتماد.";
        }
        if (r.RequestedBy == employeeId)
        {
            return "لا يعتمد صاحب الطلب طلبه.";
        }
        int? stepRole = await db.ApprovalSteps.Where(s => s.RequestID == requestId && s.LevelNo == r.CurrentLevel)
                                .Select(s => (int?)s.RoleID).FirstOrDefaultAsync();
        if (stepRole != await RoleOfAsync(db, employeeId))
        {
            return "القرار في هذا المستوى لدور آخر.";
        }
        if (!approve && (comment ?? "").Trim().Length == 0)
        {
            return "اكتب سبب الرفض.";
        }
        return "";
    }

    /// <summary>modApprovals.DecideApproval: the decision of the current level, then the next level, APPROVED or REJECTED.</summary>
    public async Task<StockResult> DecideAsync(ActingUser user, int requestId, bool approve, string? comment)
    {
        string msg = await DecideProblemAsync(user.EmployeeID, requestId, approve, comment);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        await using var tx = await db.Database.BeginTransactionAsync();
        var r = await db.ApprovalRequests.FirstAsync(x => x.RequestID == requestId);
        if (r.Status != "PENDING")
        {
            return StockResult.Refused(NotPending);
        }
        int level = r.CurrentLevel;
        var step = await db.ApprovalSteps.FirstAsync(s => s.RequestID == requestId && s.LevelNo == level);
        var now = DateTime.Now;
        step.Decision = approve ? "APPROVED" : "REJECTED";
        step.DecidedBy = user.EmployeeID;
        step.DecidedAt = now;
        step.Comment = (comment ?? "").Trim().Length > 0 ? SalesService.Clip(comment!.Trim(), 255) : null;
        int next = approve ? await db.ApprovalSteps.Where(s => s.RequestID == requestId && s.LevelNo > level)
                                     .Select(s => (int?)s.LevelNo).MinAsync() ?? 0 : 0;
        r.Status = !approve ? "REJECTED" : next > 0 ? "PENDING" : "APPROVED";
        r.CurrentLevel = (short)next;
        r.DecidedAt = now;
        Audit.LogAction(db, user, approve ? "APPROVAL_APPROVE" : "APPROVAL_REJECT", "ApprovalRequests", r.RequestNumber,
                        "L" + level + " -> " + r.Status);
        await db.SaveChangesAsync();
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", requestId, r.RequestNumber);
    }

    /// <summary>modApprovals.CancelProblem.</summary>
    public async Task<string> CancelProblemAsync(int employeeId, int requestId)
    {
        await using var db = await factory.CreateDbContextAsync();
        var r = await db.ApprovalRequests.AsNoTracking().FirstOrDefaultAsync(x => x.RequestID == requestId);
        if (r is null || (r.Status != "PENDING" && r.Status != "APPROVED"))
        {
            return "يُلغى الطلب المعلّق، أو المعتمد قبل استعماله.";
        }
        if (r.RequestedBy != employeeId && !await CanManageAsync(employeeId))
        {
            return "يلغي الطلب صاحبه أو من يملك صلاحية سير الاعتماد.";
        }
        return "";
    }

    /// <summary>modApprovals.CancelApproval.</summary>
    public async Task<StockResult> CancelAsync(ActingUser user, int requestId)
    {
        string msg = await CancelProblemAsync(user.EmployeeID, requestId);
        if (msg.Length > 0)
        {
            return StockResult.Refused(msg);
        }
        await using var db = await factory.CreateDbContextAsync();
        var r = await db.ApprovalRequests.FirstAsync(x => x.RequestID == requestId);
        var before = Audit.Snapshot("ApprovalRequests", r);
        r.Status = "CANCELLED";
        r.CurrentLevel = 0;
        r.DecidedAt = DateTime.Now;
        await using var tx = await db.Database.BeginTransactionAsync();
        await db.SaveChangesAsync();
        var after = Audit.Snapshot("ApprovalRequests", r);
        await Audit.WriteAsync(db, user, "APPROVAL_CANCEL", "ApprovalRequests", requestId.ToString(CultureInfo.InvariantCulture),
                               Audit.Label(after.Select(s => (s.Field, s.Value))), Changes(before, after));
        await tx.CommitAsync();
        return new StockResult(SaveStatus.Saved, "", requestId, r.RequestNumber);
    }

    // ------------------------------------------------------------------ reading

    /// <summary>The levels of every kind (ApprovalRuleQuery).</summary>
    public async Task<List<ApprovalRuleRow>> RulesAsync(bool english = false)
    {
        await using var db = await factory.CreateDbContextAsync();
        var roles = await RoleNamesAsync(db, english);
        return (await db.ApprovalRules.AsNoTracking().OrderBy(r => r.DocType).ThenBy(r => r.LevelNo).ToListAsync())
               .Select(r => new ApprovalRuleRow(r.RuleID, r.DocType, r.LevelNo, r.MinAmount, r.RoleID, roles.GetValueOrDefault(r.RoleID, ""),
                                                r.IsActive, r.Notes)).ToList();
    }

    private static async Task<Dictionary<int, string>> RoleNamesAsync(RetailDbContext db, bool english) =>
        await db.Roles.AsNoTracking().ToDictionaryAsync(r => r.RoleID,
                                                        r => english && !string.IsNullOrWhiteSpace(r.RoleNameEn) ? r.RoleNameEn! : r.RoleName);

    /// <summary>The roles (the combo of the levels).</summary>
    public async Task<List<(int Id, string Name)>> RolesAsync(bool english = false)
    {
        await using var db = await factory.CreateDbContextAsync();
        return (await RoleNamesAsync(db, english)).OrderBy(r => r.Key).Select(r => (r.Key, r.Value)).ToList();
    }

    /// <summary>The requests of a view (modApprovals.ApprovalsRefresh): TODO = waiting for the decision of the user (his role at their
    /// current level, not his own), MINE = his own, ALL = all of them (APPROVALS, else his own); newest first.</summary>
    public async Task<List<ApprovalRow>> RequestsAsync(int employeeId, string view, bool english = false, int take = 300)
    {
        await using var db = await factory.CreateDbContextAsync();
        if (view == "ALL" && !await CanManageAsync(employeeId))
        {
            view = "MINE";
        }
        int role = await RoleOfAsync(db, employeeId);
        var q = db.ApprovalRequests.AsNoTracking().AsQueryable();
        if (view == "MINE")
        {
            q = q.Where(r => r.RequestedBy == employeeId);
        }
        else if (view != "ALL")
        {
            q = q.Where(r => r.Status == "PENDING" && r.RequestedBy != employeeId &&
                             db.ApprovalSteps.Any(s => s.RequestID == r.RequestID && s.LevelNo == r.CurrentLevel && s.RoleID == role));
        }
        var rows = await q.OrderByDescending(r => r.RequestID).Take(take).ToListAsync();
        var ids = rows.Select(r => r.RequestID).ToList();
        var waiting = await db.ApprovalSteps.AsNoTracking().Where(s => ids.Contains(s.RequestID)).ToListAsync();
        var people = rows.Select(r => r.RequestedBy).Distinct().ToList();
        var names = await db.Employees.AsNoTracking().Where(e => people.Contains(e.EmployeeID)).ToDictionaryAsync(e => e.EmployeeID, e => e.EmployeeName);
        var roles = await RoleNamesAsync(db, english);
        return rows.Select(r =>
        {
            var step = waiting.FirstOrDefault(s => s.RequestID == r.RequestID && s.LevelNo == r.CurrentLevel);
            return new ApprovalRow(r.RequestID, r.RequestNumber, r.DocType, r.DocID, r.DocNumber, r.Amount, r.DiscountPercent, r.CustomerID,
                                   r.ExpenseTypeID, r.Description, r.Status, r.CurrentLevel, r.LevelCount, r.RequestedBy,
                                   names.GetValueOrDefault(r.RequestedBy, ""), r.RequestedAt, r.DecidedAt, r.UsedDocNumber, r.UsedAt,
                                   step?.RoleID, step is null ? null : roles.GetValueOrDefault(step.RoleID, ""));
        }).ToList();
    }

    /// <summary>The levels of a request with their decisions (ApprovalStepQuery).</summary>
    public async Task<List<ApprovalStepRow>> StepsAsync(int requestId, bool english = false)
    {
        await using var db = await factory.CreateDbContextAsync();
        var steps = await db.ApprovalSteps.AsNoTracking().Where(s => s.RequestID == requestId).OrderBy(s => s.LevelNo).ToListAsync();
        var people = steps.Where(s => s.DecidedBy != null).Select(s => s.DecidedBy!.Value).Distinct().ToList();
        var names = await db.Employees.AsNoTracking().Where(e => people.Contains(e.EmployeeID)).ToDictionaryAsync(e => e.EmployeeID, e => e.EmployeeName);
        var roles = await RoleNamesAsync(db, english);
        return steps.Select(s => new ApprovalStepRow(s.StepID, s.RequestID, s.LevelNo, s.RoleID, roles.GetValueOrDefault(s.RoleID, ""),
                                                     s.Decision, s.DecidedBy,
                                                     s.DecidedBy is { } d ? names.GetValueOrDefault(d) : null, s.DecidedAt, s.Comment)).ToList();
    }

    /// <summary>modApprovals.ApprovalWaitingCount: the requests waiting for the decision of the user.</summary>
    public async Task<int> WaitingCountAsync(int employeeId) => (await RequestsAsync(employeeId, "TODO")).Count;
}
