using RetailStore.Data.Services;
using RetailStore.Domain.Sales;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The body of a touch sale: the order (type, table, delivery, name on the cup), the payment method (1 = cash, 2 = card:
/// the exact total) and the amount handed over, and the lines (LineNote = the size and notes of a cafe drink, AddOnNote of an add-on).</summary>
public sealed record TouchSaleBody(TouchOrderInfo? Order, int CustomerID, int PaymentMethodID, decimal? Tendered, IReadOnlyList<CartLine> Lines);

/// <summary>The restaurant and cafe touch screens (modTouchPOS, plan 8 batch 8L, docs/110): what the tiles read and the sale with
/// its order (SalesService.PostSaleAsync with a TouchOrderInfo, the checks of TouchOrderProblem then of PostSaleFromCart).</summary>
public static class TouchApi
{
    public static void Map(RouteGroupBuilder secured)
    {
        var touch = secured.MapGroup("/touch").WithTags("Touch POS");

        touch.MapGet("/categories", async (HttpContext http, TouchService service) =>
            Results.Ok(await service.CategoriesAsync(ApiResults.English(http))))
        .Needs("SALES_POS", "frmTouchPOS").WithName("TouchCategories")
        .WithSummary("The category tiles: active, not add-ons, with an active product, by SortOrder then name, with their colour (LoadCategories)")
        .Produces<List<TouchCategory>>();

        touch.MapGet("/categories/{id:int}/products", async (int id, int? customerId, HttpContext http, TouchService service) =>
            Results.Ok(await service.ProductsAsync(UserInfo.EmployeeId(http.User), id, customerId ?? 0, ApiResults.English(http))))
        .Needs("SALES_POS", "frmTouchPOS").WithName("TouchProducts")
        .WithSummary("The product tiles of a category, priced for the customer as a new line, with the cafe size prices (LoadProducts)")
        .Produces<List<TouchProduct>>();

        touch.MapGet("/add-ons", async (HttpContext http, TouchService service) =>
            Results.Ok(await service.AddOnsAsync(ApiResults.English(http))))
        .Needs("SALES_POS", "frmCafePOS").WithName("TouchAddOns")
        .WithSummary("The add-ons of a cafe drink: products of an add-on category at their selling price, eight at most (frmCafeItem)")
        .Produces<List<TouchProduct>>();

        touch.MapGet("/delivery-contact/{customerId:int}", async (int customerId, HttpContext http, TouchService service) =>
            await service.DeliveryContactAsync(customerId) is { } c ? Results.Ok(c) : ApiResults.NotFound(http))
        .Needs("SALES_POS", "frmTouchPOS").WithName("TouchDeliveryContact")
        .WithSummary("The mobile and address a registered customer brings to a delivery order (DeliveryCustomerChanged)")
        .Produces<DeliveryContact>().ProducesProblem(StatusCodes.Status404NotFound);

        touch.MapPost("/restaurant/sales", (TouchSaleBody body, bool? confirm, HttpContext http, SalesService service) =>
            PostAsync(body with { Order = (body.Order ?? new(TouchOrder.RestaurantDefault)) with { Cafe = false } }, confirm, http, service))
        .Needs("SALES_POS", "frmTouchPOS").WithName("PostRestaurantSale")
        .WithSummary("A restaurant sale (frmTouchPOS): DINE_IN with a table, TAKEAWAY or DELIVERY with the mobile and the address")
        .WithDescription("The order is checked first (TouchOrderProblem: a delivery needs the mobile, then the address), then the " +
                         "checks of POST /sales in their order. A cash sale, PaymentMethodID 1 (cash, Tendered empty = the total) or " +
                         "2 (card, the total). The invoice keeps OrderType, TableNo, DeliveryPhone, DeliveryAddress.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status409Conflict)
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        touch.MapPost("/cafe/sales", (TouchSaleBody body, bool? confirm, HttpContext http, SalesService service) =>
            PostAsync(body with { Order = (body.Order ?? new(TouchOrder.CafeDefault)) with { Cafe = true, TableNo = null, DeliveryPhone = null, DeliveryAddress = null } },
                      confirm, http, service))
        .Needs("SALES_POS", "frmCafePOS").WithName("PostCafeSale")
        .WithSummary("A cafe sale (frmCafePOS): TAKEAWAY or DINE_IN with the name on the cup; a size price is not a price change")
        .WithDescription("Each drink line carries its LineNote (the size and the notes); each add-on is its own line. The checks of " +
                         "POST /sales in their order; the invoice keeps OrderType and OrderName.")
        .Produces<PostedDocument>(StatusCodes.Status201Created).ProducesProblem(StatusCodes.Status409Conflict)
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }

    private static async Task<IResult> PostAsync(TouchSaleBody body, bool? confirm, HttpContext http, SalesService service) =>
        SalesApi.Posted(http, await service.PostSaleAsync(UserInfo.Acting(http.User),
            new SaleRequest(body.CustomerID, "CASH", body.PaymentMethodID == TouchOrder.CardMethodId ? TouchOrder.CardMethodId : 1, 0,
                            body.PaymentMethodID == TouchOrder.CardMethodId ? null : body.Tendered, null, body.Lines ?? [], body.Order),
            confirm == true), "/sales/");
}
