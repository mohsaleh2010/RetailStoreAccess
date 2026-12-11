using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The body of POST /installments/{id}/collect: the amount and the payment method of the receipt voucher.</summary>
public sealed record InstallmentCollectRequest(decimal Amount, int PaymentMethodID);

/// <summary>The late instalments of every plan: their count and what is left of them.</summary>
public sealed record InstallmentLateSummary(int Count, decimal Amount);

/// <summary>Instalment sales (module 12 of docs/69, docs/115): the same service as the page /installments (modInstallments in
/// Access): the plans, a plan for a credit invoice, collecting an instalment and deleting a plan.</summary>
public static class InstallmentsApi
{
    private const string Form = InstallmentService.InstallmentsForm;

    public static void Map(RouteGroupBuilder secured)
    {
        var ins = secured.MapGroup("/installments").WithTags("Sales");

        ins.MapGet("", async (HttpContext http, InstallmentService service, string? show, int? customer) =>
            Results.Ok(await service.PlansAsync(show ?? "OPEN", customer, ApiResults.English(http))))
        .Needs("INSTALLMENTS", Form).WithName("ListInstallmentPlans")
        .WithSummary("The instalment plans: show OPEN (something left, the default), LATE, DONE or ALL; customer = one customer; the most late first")
        .Produces<List<InstallmentPlanRow>>();

        ins.MapGet("/late", async (InstallmentService service) =>
        {
            var (count, amount) = await service.LateAsync();
            return Results.Ok(new InstallmentLateSummary(count, amount));
        })
        .Needs("INSTALLMENTS", Form).WithName("LateInstallments")
        .WithSummary("The count of the late instalments of every plan and what is left of them (the alert of the dashboard)")
        .Produces<InstallmentLateSummary>();

        ins.MapGet("/invoices", async (HttpContext http, InstallmentService service) =>
            Results.Ok(await service.OpenInvoicesAsync(ApiResults.English(http))))
        .Needs("INSTALLMENTS", Form).WithName("InstallmentInvoices")
        .WithSummary("The credit sales invoices with something left and no plan yet, newest first")
        .Produces<List<InstallmentInvoice>>();

        ins.MapGet("/{id:int}", async (int id, HttpContext http, InstallmentService service) =>
            await service.PlanAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("INSTALLMENTS", Form).WithName("GetInstallmentPlan")
        .WithSummary("One plan with its instalments: amount, paid part, what is left (the paid amount pays the instalments in their order)")
        .Produces<InstallmentPlanView>().ProducesProblem(StatusCodes.Status404NotFound);

        ins.MapPost("", async (InstallmentPlanRequest body, HttpContext http, InstallmentService service) =>
        {
            var r = await service.CreateAsync(UserInfo.Acting(http.User), body);
            return r.Status == SaveStatus.Saved
                ? Results.Created(ApiEndpoints.Prefix + "/installments/" + r.Id, new PostedDocument(r.Id, r.Number, 0, 0))
                : ApiResults.Refused(http, r.Message);
        })
        .Needs("INSTALLMENTS", Form, ScreenAction.Add).WithName("CreateInstallmentPlan")
        .WithSummary("Split what is left on a credit sales invoice into instalments (modInstallments.CreateInstallmentPlan)")
        .WithDescription("Count 1..120, IntervalMonths 1..12, FirstDue not before the invoice date. Each instalment = the amount / the count " +
                         "rounded down to the cent, the last takes the rest; the invoice due date becomes the last instalment date.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        ins.MapPost("/{id:int}/collect", async (int id, InstallmentCollectRequest body, HttpContext http, InstallmentService service, bool? confirm) =>
        {
            var r = await service.CollectAsync(UserInfo.Acting(http.User), id, body.Amount, body.PaymentMethodID, confirm == true);
            return r.Status switch
            {
                SaveStatus.Saved => Results.Ok(new PostedDocument(r.InvoiceID, r.InvoiceNumber, r.Total, 0)),
                SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
                _ => ApiResults.Refused(http, r.Message),
            };
        })
        .Needs("INSTALLMENTS", Form, ScreenAction.Add).WithName("CollectInstallment")
        .WithSummary("Collect instalments: a customer receipt voucher linked at once to the invoice of the plan (modInstallments.CollectInstallment)")
        .WithDescription("The amount may not pass what is left of the plan. A voucher over the customer balance asks first (409 confirm, " +
                         "answered by ?confirm=true). Needs CUSTOMER_PAYMENTS too.")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status409Conflict).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        ins.MapDelete("/{id:int}", async (int id, HttpContext http, InstallmentService service) =>
        {
            var r = await service.DeleteAsync(UserInfo.Acting(http.User), id);
            return r.Status == SaveStatus.Saved ? Results.NoContent() : ApiResults.Refused(http, r.Message);
        })
        .Needs("INSTALLMENTS", Form, ScreenAction.Delete).WithName("DeleteInstallmentPlan")
        .WithSummary("Delete a plan: the vouchers stay linked to the invoice, which gets its old due date back (modInstallments.DeleteInstallmentPlan)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
