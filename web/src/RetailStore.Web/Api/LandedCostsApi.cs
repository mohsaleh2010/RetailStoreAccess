using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>Landed costs (module 6 of docs/69, docs/122): the same service as the page /landed-costs (modLandedCost in Access).</summary>
public static class LandedCostsApi
{
    private const string Form = LandedCostService.LandedForm;

    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) => r.Status switch
    {
        SaveStatus.Saved => ok(),
        SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
        _ => ApiResults.Refused(http, r.Message),
    };

    public static void Map(RouteGroupBuilder secured)
    {
        var lc = secured.MapGroup("/landed-costs").WithTags("Purchases");

        lc.MapGet("/", async (int? purchaseInvoiceId, HttpContext http, LandedCostService service) =>
            Results.Ok(await service.ListAsync(purchaseInvoiceId, ApiResults.English(http))))
        .Needs("LANDED_COSTS", Form).WithName("LandedCosts")
        .WithSummary("The landed cost documents, the newest first, optionally of one purchase invoice: the service supplier, the method, " +
                     "the status (DRAFT, POSTED), the charges, the VAT and the total owed")
        .Produces<List<LandedCostRow>>();

        lc.MapGet("/{id:int}", async (int id, HttpContext http, LandedCostService service) =>
            await service.GetAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("LANDED_COSTS", Form).WithName("LandedCost")
        .WithSummary("A landed cost document with its charges and the share of each line of the purchase invoice (a draft is spread again); " +
                     "a posted one also shows the stock on hand, the part on the stock and on the cost of sales and the average before and after")
        .Produces<LandedCostView>().ProducesProblem(StatusCodes.Status404NotFound);

        lc.MapPost("/", async (LandedCostRequest body, HttpContext http, LandedCostService service) =>
        {
            var r = await service.SaveAsync(UserInfo.Acting(http.User), 0, body);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("LANDED_COSTS", Form, ScreenAction.Add).WithName("SaveLandedCost")
        .WithSummary("A new draft on a purchase invoice: the service supplier, the method VALUE or QTY, the currency and its rate, the VAT " +
                     "in that currency (modLandedCost.SaveLandedCost)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        lc.MapPut("/{id:int}", async (int id, LandedCostRequest body, HttpContext http, LandedCostService service) =>
            Done(http, await service.SaveAsync(UserInfo.Acting(http.User), id, body), Results.NoContent))
        .Needs("LANDED_COSTS", Form, ScreenAction.Edit).WithName("ChangeLandedCost")
        .WithSummary("Change a draft; its charges are converted again at the rate (modLandedCost.SaveLandedCost)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        lc.MapPost("/{id:int}/charges", async (int id, LandedChargeRequest body, HttpContext http, LandedCostService service) =>
        {
            var r = await service.AddChargeAsync(UserInfo.Acting(http.User), id, body);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("LANDED_COSTS", Form, ScreenAction.Edit).WithName("AddLandedCharge")
        .WithSummary("Add a charge to a draft in its currency: FREIGHT, CUSTOMS, CLEARANCE, INSURANCE or OTHER (modLandedCost.AddLandedCharge); Id = the charge")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        lc.MapDelete("/charges/{chargeId:int}", async (int chargeId, HttpContext http, LandedCostService service) =>
            Done(http, await service.RemoveChargeAsync(UserInfo.Acting(http.User), chargeId), Results.NoContent))
        .Needs("LANDED_COSTS", Form, ScreenAction.Edit).WithName("RemoveLandedCharge")
        .WithSummary("Remove a charge of a draft (modLandedCost.RemoveLandedCharge)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        lc.MapPost("/{id:int}/post", async (int id, HttpContext http, LandedCostService service) =>
        {
            var r = await service.PostAsync(UserInfo.Acting(http.User), id);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("LANDED_COSTS", Form, ScreenAction.Edit).WithName("PostLandedCost")
        .WithSummary("Post a draft: the part of each share on the stock on hand raises the average cost, the rest goes to the cost of " +
                     "sales, the total is added to the service supplier; then the journal (modLandedCost.PostLandedCost)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        lc.MapPost("/{id:int}/unpost", async (int id, HttpContext http, LandedCostService service) =>
            Done(http, await service.UnpostAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("LANDED_COSTS", Form, ScreenAction.Edit).WithName("UnpostLandedCost")
        .WithSummary("Unpost a document while no product of it moved since: the averages and the supplier balance go back " +
                     "(modLandedCost.UnpostLandedCost)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        lc.MapDelete("/{id:int}", async (int id, HttpContext http, LandedCostService service) =>
            Done(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("LANDED_COSTS", Form, ScreenAction.Delete).WithName("DeleteLandedCost")
        .WithSummary("Delete a draft with its charges (modLandedCost.DeleteLandedCost)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
