using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>A link of part of a payment to a credit invoice of the same party: Kind C (customers) or S (suppliers).</summary>
public sealed record AllocationRequest(string Kind, int PaymentID, int InvoiceID, decimal Amount);

/// <summary>An automatic link of every free payment amount of a party to its oldest invoices.</summary>
public sealed record AutoAllocationRequest(string Kind, int PartyID);

/// <summary>The result of an automatic link: the links made.</summary>
public sealed record AutoAllocationResult(int Count);

/// <summary>What the allocation screen shows for a party: its payments, its open invoices and the links made.</summary>
public sealed record PartyAllocations(List<PaymentFreeRow> Payments, List<InvoiceFreeRow> Invoices, List<AllocationRow> Allocations);

/// <summary>The aging of receivables and payables and the links between payments and invoices (plan 8, batch 8F-2, docs/99): the
/// same service as the pages /aging and /allocation (modAging in Access).</summary>
public static class AgingApi
{
    private static string Kind(string? kind) => kind == "S" ? "S" : "C";

    public static void Map(RouteGroupBuilder secured)
    {
        var aging = secured.MapGroup("/aging").WithTags("Aging");

        aging.MapGet("", async (HttpContext http, AgingService service, string? kind, DateTime? asOf, int? party) =>
            Results.Ok(await service.AgingAsync(Kind(kind), (asOf ?? DateTime.Today).Date, ApiResults.English(http), party ?? 0)))
        .Needs("REPORTS", "frmAging").WithName("AgingDocuments")
        .WithSummary("The open documents of the customers (kind C) or the suppliers (kind S) on a day with their age column (modAging.FillAging)")
        .WithDescription("Each credit invoice and opening balance keeps what payments, returns and links have not covered: a link pays its " +
                         "invoice, the rest pays the oldest due first. A CREDIT row is a credit left to the party. asOf defaults to today; " +
                         "party = one customer or supplier.")
        .Produces<List<AgingRow>>();

        aging.MapGet("/parties", async (HttpContext http, AgingService service, string? kind, DateTime? asOf) =>
            Results.Ok(AgingService.Parties(await service.AgingAsync(Kind(kind), (asOf ?? DateTime.Today).Date, ApiResults.English(http)))))
        .Needs("REPORTS", "frmAging").WithName("AgingParties")
        .WithSummary("The sums of the open documents of each customer or supplier, the most late first (AgingRefresh)")
        .Produces<List<AgingPartyRow>>();

        var allocations = secured.MapGroup("/allocations").WithTags("Aging");

        allocations.MapGet("/{kind}/{party:int}", async (string kind, int party, AgingService service) =>
        {
            var (payments, invoices) = await service.FreeAsync(Kind(kind), party);
            return Results.Ok(new PartyAllocations(payments, invoices, await service.AllocationsAsync(Kind(kind), party)));
        })
        .Needs("CUSTOMER_PAYMENTS", "frmAllocation").WithName("PartyAllocations")
        .WithSummary("The payments of a party with what is free on each, its credit invoices with something left to link, and its links (AllocationRefresh)")
        .Produces<PartyAllocations>();

        allocations.MapPost("", async (AllocationRequest body, HttpContext http, AgingService service) =>
            ApiResults.OfMessage(http, await service.AllocateAsync(UserInfo.Acting(http.User), Kind(body.Kind), body.PaymentID, body.InvoiceID, body.Amount),
                            () => Results.NoContent()))
        .Needs("CUSTOMER_PAYMENTS", "frmAllocation", ScreenAction.Add).WithName("AllocatePayment")
        .WithSummary("Link part of a payment to a credit invoice of the same party, added to an existing link (modAging.AllocatePayment)")
        .WithDescription("The amount may not pass what is free on the payment nor what is left of the invoice after its links and returns. " +
                         "Supplier links need SUPPLIER_PAYMENTS, customer links CUSTOMER_PAYMENTS.")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        allocations.MapDelete("/{kind}/{id:int}", async (string kind, int id, HttpContext http, AgingService service) =>
            ApiResults.OfMessage(http, await service.RemoveAsync(UserInfo.Acting(http.User), Kind(kind), id), () => Results.NoContent()))
        .Needs("CUSTOMER_PAYMENTS", "frmAllocation", ScreenAction.Delete).WithName("RemoveAllocation")
        .WithSummary("Remove a link between a payment and an invoice (modAging.RemoveAllocation)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        allocations.MapPost("/auto", async (AutoAllocationRequest body, HttpContext http, AgingService service) =>
        {
            var (message, count) = await service.AutoAllocateAsync(UserInfo.Acting(http.User), Kind(body.Kind), body.PartyID);
            return message.Length > 0 ? ApiResults.Refused(http, message) : Results.Ok(new AutoAllocationResult(count));
        })
        .Needs("CUSTOMER_PAYMENTS", "frmAllocation", ScreenAction.Add).WithName("AutoAllocate")
        .WithSummary("Link every free payment amount of a party (oldest payment first) to its invoices (oldest due first) (modAging.AutoAllocate)")
        .Produces<AutoAllocationResult>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
