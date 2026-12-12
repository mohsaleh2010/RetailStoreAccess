using Microsoft.EntityFrameworkCore;
using RetailStore.Data.Entities;
using RetailStore.Data.Services;

namespace RetailStore.Tests;

/// <summary>modApprovals (module 18 of docs/69, docs/125): the case of TestApprovals - two levels of expense, the request sent by the
/// gate and not sent twice, decided level after level by the role of each level and never by its owner, the reason of a rejection,
/// used once, cancelled - then the gates of a cash expense voucher and of a purchase order, with the messages of Access.</summary>
public class ApprovalTests
{
    private sealed class Store : IDisposable
    {
        public TestDb Db { get; } = new();
        public ApprovalService Approvals => new(Db, Db.Permissions);
        public TreasuryService Treasury => new(Db, Db.Permissions);
        public PurchaseOrderService Buys => new(Db, Db.Permissions);
        public ActingUser Manager = TestDb.Admin, Admin2 = TestDb.Admin;
        public int ExpenseType, Product, Supplier;

        public Store()
        {
            using var db = Db.CreateDbContext();
            var mgr = new Employees { EmployeeName = "TEST مدير الاعتماد", Username = "test_apr_mgr", RoleID = 2, IsActive = true };
            var adm = new Employees { EmployeeName = "TEST مدير النظام الثاني", Username = "test_apr_adm", RoleID = 1, IsActive = true };
            var s = new Suppliers { SupplierName = "TEST مورد الاعتماد" };
            db.AddRange(mgr, adm, s);
            db.SaveChanges();
            var p = new Products { ProductCode = "TEST-APR-P", ProductName = "TEST صنف الاعتماد", SellingPrice = 30, PurchasePrice = 10,
                                   SupplierID = s.SupplierID };
            db.Add(p);
            db.SaveChanges();
            Manager = new ActingUser(mgr.EmployeeID, "TEST");
            Admin2 = new ActingUser(adm.EmployeeID, "TEST");
            ExpenseType = db.ExpenseTypes.Select(t => t.ExpenseTypeID).Min();
            (Product, Supplier) = (p.ProductID, s.SupplierID);
        }

        public async Task<ApprovalRequests> LastAsync()
        {
            await using var db = Db.CreateDbContext();
            return await db.ApprovalRequests.AsNoTracking().OrderByDescending(r => r.RequestID).FirstAsync();
        }

        public void Dispose() => Db.Dispose();
    }

    [Fact]
    public void The_rules_are_those_of_the_python_mirror()
    {
        var discount = new ApprovalRequests { DocType = "DISCOUNT", Amount = 50, DiscountPercent = 0.1m, RequestedBy = 7 };
        Assert.True(ApprovalService.Matches(discount, "DISCOUNT", 7, 40, 0.08, 3, 0, 0));
        Assert.False(ApprovalService.Matches(discount, "DISCOUNT", 8, 40, 0.08, 3, 0, 0));          // another user
        Assert.False(ApprovalService.Matches(discount, "DISCOUNT", 7, 60, 0.08, 3, 0, 0));          // a bigger value
        discount.CustomerID = 4;
        Assert.False(ApprovalService.Matches(discount, "DISCOUNT", 7, 40, 0.08, 3, 0, 0));          // another customer
        var order = new ApprovalRequests { DocType = "PURCHASE_ORDER", Amount = 900, DocID = 12, RequestedBy = 7 };
        Assert.True(ApprovalService.Matches(order, "PURCHASE_ORDER", 9, 900, 0, 0, 0, 12));        // any user, the same order
        Assert.False(ApprovalService.Matches(order, "PURCHASE_ORDER", 9, 901, 0, 0, 0, 12));
        Assert.Equal("يحتاج هذا اعتمادًا: أُرسل طلب الاعتماد APR-000001؛ أعد المحاولة بعد اعتماده.", ApprovalService.SentMessage("APR-000001"));
        Assert.Equal("طلب الاعتماد APR-000001 بانتظار القرار؛ أعد المحاولة بعد اعتماده.", ApprovalService.WaitMessage("APR-000001"));
    }

    [Fact]
    public async Task Levels_are_decided_in_turn_by_their_roles_and_an_approval_is_used_once()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        Assert.Equal("المستوى من 1 إلى 9.", (await s.Approvals.SaveRuleAsync(a, 0, new ApprovalRuleRequest("EXPENSE", 0, 0, 2))).Message);
        Assert.Equal("اختر نوع الطلب (أمر شراء، خصم، مصروف).", (await s.Approvals.SaveRuleAsync(a, 0, new ApprovalRuleRequest("SALE", 1, 0, 2))).Message);
        Assert.Equal("اختر دور المعتمِد.", (await s.Approvals.SaveRuleAsync(a, 0, new ApprovalRuleRequest("EXPENSE", 1, 0, 99))).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Approvals.SaveRuleAsync(a, 0, new ApprovalRuleRequest("EXPENSE", 1, 100, 2))).Status);
        var r2 = await s.Approvals.SaveRuleAsync(a, 0, new ApprovalRuleRequest("EXPENSE", 2, 1000, 1));
        Assert.Equal("هذا المستوى معرّف لهذا النوع من قبل.", (await s.Approvals.SaveRuleAsync(a, 0, new ApprovalRuleRequest("EXPENSE", 2, 500, 2))).Message);
        Assert.Equal("ليست لديك صلاحية سير الاعتماد.", (await s.Approvals.SaveRuleAsync(s.Manager, 0, new ApprovalRuleRequest("EXPENSE", 3, 0, 2))).Message);

        await using (var db = s.Db.CreateDbContext())
        {
            Assert.Empty(await ApprovalService.LevelsAsync(db, "EXPENSE", 50));
            Assert.Single(await ApprovalService.LevelsAsync(db, "EXPENSE", 500));
            Assert.Equal(2, (await ApprovalService.LevelsAsync(db, "EXPENSE", 1500)).Count);
            Assert.Equal(("", 0), await ApprovalService.GateAsync(db, a, "EXPENSE", 50, 0, 0, s.ExpenseType, 0, "", ""));
            var sent = await ApprovalService.GateAsync(db, a, "EXPENSE", 1500, 0, 0, s.ExpenseType, 0, "", "TEST إيجار");
            Assert.StartsWith("يحتاج هذا اعتمادًا: أُرسل طلب الاعتماد APR-", sent.Message);
            var wait = await ApprovalService.GateAsync(db, a, "EXPENSE", 1500, 0, 0, s.ExpenseType, 0, "", "");
            Assert.EndsWith(" بانتظار القرار؛ أعد المحاولة بعد اعتماده.", wait.Message);
        }
        var req = await s.LastAsync();
        Assert.Equal(("PENDING", 1, 2), (req.Status, (int)req.CurrentLevel, (int)req.LevelCount));
        Assert.Equal("لا يعتمد صاحب الطلب طلبه.", (await s.Approvals.DecideAsync(a, req.RequestID, true, null)).Message);
        Assert.Equal("القرار في هذا المستوى لدور آخر.", (await s.Approvals.DecideAsync(s.Admin2, req.RequestID, true, null)).Message);
        Assert.Equal("اكتب سبب الرفض.", (await s.Approvals.DecideAsync(s.Manager, req.RequestID, false, " ")).Message);
        Assert.Single(await s.Approvals.RequestsAsync(s.Manager.EmployeeID, "TODO"));
        Assert.Equal(SaveStatus.Saved, (await s.Approvals.DecideAsync(s.Manager, req.RequestID, true, "موافق")).Status);
        Assert.Equal(("PENDING", 2), ((await s.LastAsync()).Status, (int)(await s.LastAsync()).CurrentLevel));
        Assert.Empty(await s.Approvals.RequestsAsync(s.Manager.EmployeeID, "TODO"));
        Assert.Equal(1, await s.Approvals.WaitingCountAsync(s.Admin2.EmployeeID));
        Assert.Equal(SaveStatus.Saved, (await s.Approvals.DecideAsync(s.Admin2, req.RequestID, true, null)).Status);
        Assert.Equal("APPROVED", (await s.LastAsync()).Status);

        await using (var db = s.Db.CreateDbContext())
        {
            var pass = await ApprovalService.GateAsync(db, a, "EXPENSE", 1500, 0, 0, s.ExpenseType, 0, "", "");
            Assert.Equal(("", req.RequestID), pass);
            await ApprovalService.MarkUsedAsync(db, req.RequestID, "TEST-1");
            await db.SaveChangesAsync();
            await Assert.ThrowsAsync<InvalidOperationException>(() => ApprovalService.MarkUsedAsync(db, req.RequestID, "TEST-2"));
        }
        Assert.Equal("يُلغى الطلب المعلّق، أو المعتمد قبل استعماله.", (await s.Approvals.CancelAsync(a, req.RequestID)).Message);
        var steps = await s.Approvals.StepsAsync(req.RequestID);
        Assert.Equal(["APPROVED", "APPROVED"], steps.Select(x => x.Decision));
        Assert.Equal("موافق", steps[0].Comment);

        await using (var db = s.Db.CreateDbContext())
        {
            Assert.StartsWith("يحتاج هذا اعتمادًا", (await ApprovalService.GateAsync(db, a, "EXPENSE", 1500, 0, 0, s.ExpenseType, 0, "", "")).Message);
        }
        var again = await s.LastAsync();
        Assert.Equal("يلغي الطلب صاحبه أو من يملك صلاحية سير الاعتماد.", (await s.Approvals.CancelAsync(s.Manager, again.RequestID)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Approvals.CancelAsync(a, again.RequestID)).Status);
        Assert.Equal("الطلب ليس بانتظار الاعتماد.", (await s.Approvals.DecideAsync(s.Manager, again.RequestID, true, null)).Message);
        Assert.Equal(SaveStatus.Saved, (await s.Approvals.DeleteRuleAsync(a, r2.Id)).Status);
        Assert.Equal(2, (await s.Approvals.StepsAsync(req.RequestID)).Count);                   // the requests keep their levels
        await using var check = s.Db.CreateDbContext();
        Assert.True(await check.AuditLog.AnyAsync(l => l.ActionType == "APPROVAL_CANCEL"));
        Assert.True(await check.AuditLog.AnyAsync(l => l.ActionType == "APPROVAL_RULE_DELETE"));
        Assert.True(await check.AuditLog.AnyAsync(l => l.ActionType == "APPROVAL_APPROVE"));
    }

    [Fact]
    public async Task An_expense_voucher_and_a_purchase_order_wait_for_their_approval()
    {
        using var s = new Store();
        var a = TestDb.Admin;
        await s.Approvals.SaveRuleAsync(a, 0, new ApprovalRuleRequest("EXPENSE", 1, 100, 2));
        await s.Approvals.SaveRuleAsync(a, 0, new ApprovalRuleRequest("PURCHASE_ORDER", 1, 0, 2));
        Assert.Equal(SaveStatus.Saved, (await s.Treasury.PostCashVoucherAsync(a, new CashVoucherRequest("IN", 1, null, "OTHER", 1000, null, "TEST", null))).Status);
        Assert.Equal(SaveStatus.Saved,
                     (await s.Treasury.PostCashVoucherAsync(a, new CashVoucherRequest("OUT", 1, null, "EXPENSE", 50, null, null, s.ExpenseType))).Status);
        var refused = await s.Treasury.PostCashVoucherAsync(a, new CashVoucherRequest("OUT", 1, null, "EXPENSE", 500, null, "TEST", s.ExpenseType));
        Assert.StartsWith("يحتاج هذا اعتمادًا", refused.Message);
        var req = await s.LastAsync();
        Assert.Equal(("EXPENSE", 500m, s.ExpenseType), (req.DocType, req.Amount, req.ExpenseTypeID!.Value));
        Assert.Equal(SaveStatus.Saved, (await s.Approvals.DecideAsync(s.Manager, req.RequestID, true, null)).Status);
        var paid = await s.Treasury.PostCashVoucherAsync(a, new CashVoucherRequest("OUT", 1, null, "EXPENSE", 500, null, "TEST", s.ExpenseType));
        Assert.Equal(SaveStatus.Saved, paid.Status);
        Assert.Equal(("USED", paid.Number), ((await s.LastAsync()).Status, (await s.LastAsync()).UsedDocNumber));

        var o = await s.Buys.CreateOrderAsync(a, new PurchaseOrderRequest(s.Supplier, 1, null, "TEST", [new PurchaseOrderLineInput(null, s.Product, 10, 0)]));
        Assert.StartsWith("يحتاج هذا اعتمادًا", (await s.Buys.ApproveAsync(a, o.Id)).Message);
        Assert.Contains("بانتظار القرار", (await s.Buys.ApproveAsync(a, o.Id)).Message);
        var po = await s.LastAsync();
        Assert.Equal(("PURCHASE_ORDER", 100m, o.Id, o.Number), (po.DocType, po.Amount, po.DocID!.Value, po.DocNumber));
        Assert.Equal(SaveStatus.Saved, (await s.Approvals.DecideAsync(s.Manager, po.RequestID, true, null)).Status);
        Assert.Equal(SaveStatus.Saved, (await s.Buys.ApproveAsync(a, o.Id)).Status);
        Assert.Equal(("USED", o.Number), ((await s.LastAsync()).Status, (await s.LastAsync()).UsedDocNumber));
    }
}
