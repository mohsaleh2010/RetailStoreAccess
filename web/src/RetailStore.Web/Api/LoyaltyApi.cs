using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The body of POST /loyalty/redeem and /loyalty/adjust: the customer, the points (+ or - for an adjustment) and its reason.</summary>
public sealed record LoyaltyPointsRequest(int CustomerID, int Points, string? Notes = null);

/// <summary>Loyalty points and gift cards (module 9 of docs/69, docs/118): the same service as the page /loyalty (modLoyalty in Access).</summary>
public static class LoyaltyApi
{
    private const string Form = LoyaltyService.LoyaltyForm;

    public static void Map(RouteGroupBuilder secured)
    {
        var loy = secured.MapGroup("/loyalty").WithTags("Sales");

        loy.MapGet("", async (HttpContext http, LoyaltyService service) =>
        {
            await service.SyncAsync();
            return Results.Ok(await service.CustomersAsync(ApiResults.English(http)));
        })
        .Needs("LOYALTY", Form).WithName("LoyaltyBalances")
        .WithSummary("The points balance of each customer (earned, redeemed, adjusted, balance and its value), after the points of new invoices are added")
        .Produces<List<LoyaltyCustomerRow>>();

        loy.MapGet("/customers/{id:int}", async (int id, LoyaltyService service) => Results.Ok(await service.MovesAsync(id)))
        .Needs("LOYALTY", Form).WithName("LoyaltyMoves")
        .WithSummary("The moves of a customer, newest first: EARN (its invoice), REDEEM (its coupon), ADJUST")
        .Produces<List<LoyaltyMoveRow>>();

        loy.MapGet("/settings", async (LoyaltyService service) => Results.Ok(await service.SettingsAsync()))
        .Needs("LOYALTY", Form).WithName("LoyaltySettings")
        .WithSummary("The settings of the points: on or off, the amount that earns a point, the value of a point, the least redemption, the coupon days, the first invoice date")
        .Produces<LoyaltySettings>();

        loy.MapPut("/settings", async (LoyaltySettings body, HttpContext http, LoyaltyService service) =>
        {
            string msg = await service.SaveSettingsAsync(UserInfo.Acting(http.User), body);
            return msg.Length == 0 ? Results.NoContent() : ApiResults.Refused(http, msg);
        })
        .Needs("LOYALTY", Form, ScreenAction.Edit).WithName("SaveLoyaltySettings")
        .WithSummary("Save the settings of the points (modLoyalty.LoyaltySaveSettings); the points of the invoices follow them")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        loy.MapPost("/redeem", async (LoyaltyPointsRequest body, HttpContext http, LoyaltyService service) =>
        {
            var r = await service.RedeemAsync(UserInfo.Acting(http.User), body.CustomerID, body.Points);
            return r.Status == SaveStatus.Saved ? Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)) : ApiResults.Refused(http, r.Message);
        })
        .Needs("LOYALTY", Form, ScreenAction.Add).WithName("RedeemLoyaltyPoints")
        .WithSummary("Redeem points as a coupon of one use worth points x the value of a point (modLoyalty.RedeemPoints); Number = the coupon code")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        loy.MapPost("/adjust", async (LoyaltyPointsRequest body, HttpContext http, LoyaltyService service) =>
        {
            var r = await service.AdjustAsync(UserInfo.Acting(http.User), body.CustomerID, body.Points, body.Notes);
            return r.Status == SaveStatus.Saved ? Results.Ok(new PostedDocument(r.Id, "", 0, 0)) : ApiResults.Refused(http, r.Message);
        })
        .Needs("LOYALTY", Form, ScreenAction.Edit).WithName("AdjustLoyaltyPoints")
        .WithSummary("Adjust the points of a customer by hand with a reason; the balance never goes below zero (modLoyalty.AdjustPoints)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        loy.MapDelete("/moves/{id:int}", async (int id, HttpContext http, LoyaltyService service) =>
        {
            var r = await service.CancelRedemptionAsync(UserInfo.Acting(http.User), id);
            return r.Status == SaveStatus.Saved ? Results.NoContent() : ApiResults.Refused(http, r.Message);
        })
        .Needs("LOYALTY", Form, ScreenAction.Delete).WithName("CancelLoyaltyRedemption")
        .WithSummary("Cancel a redemption whose coupon was not used: the coupon goes and the points come back (modLoyalty.CancelRedemption)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        loy.MapGet("/gift-cards", async (LoyaltyService service) => Results.Ok(await service.CardsAsync()))
        .Needs("LOYALTY", Form).WithName("GiftCards")
        .WithSummary("The gift cards, newest first: the value, what was spent and the balance left (the credit balance of the customer of the card)")
        .Produces<List<GiftCardRow>>();

        loy.MapPost("/gift-cards", async (GiftCardRequest body, HttpContext http, LoyaltyService service) =>
        {
            var r = await service.CreateGiftCardAsync(UserInfo.Acting(http.User), body);
            return r.Status == SaveStatus.Saved
                ? Results.Created(ApiEndpoints.Prefix + "/loyalty/gift-cards", new PostedDocument(r.Id, r.Number, body.Amount, 0))
                : ApiResults.Refused(http, r.Message);
        })
        .Needs("LOYALTY", Form, ScreenAction.Add).WithName("SellGiftCard")
        .WithSummary("Sell a gift card: a customer of the card and a receipt voucher on it (modLoyalty.CreateGiftCard); Number = the card code")
        .WithDescription("The card is spent at the POS by a credit sale to its customer; its credit limit (0.01) stops a sale above what is left. " +
                         "Needs CUSTOMER_PAYMENTS too.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
