using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>Assembly and simple manufacturing (module 13 of docs/69, docs/123): the same service as the page /assembly (modAssembly
/// in Access).</summary>
public static class AssemblyApi
{
    private const string Form = AssemblyService.AssemblyForm;

    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) => r.Status switch
    {
        SaveStatus.Saved => ok(),
        SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
        _ => ApiResults.Refused(http, r.Message),
    };

    public static void Map(RouteGroupBuilder secured)
    {
        var asm = secured.MapGroup("/assembly").WithTags("Stock");

        asm.MapGet("/boms", async (HttpContext http, AssemblyService service) => Results.Ok(await service.BomsAsync(ApiResults.English(http))))
        .Needs("ASSEMBLY", Form).WithName("AssemblyBoms")
        .WithSummary("The products that have a bill of materials, with the number of their components and the estimated cost of one piece")
        .Produces<List<BomRow>>();

        asm.MapGet("/boms/{productId:int}", async (int productId, int? warehouseId, HttpContext http, AssemblyService service) =>
            await service.BomAsync(productId, warehouseId ?? 1, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("ASSEMBLY", Form).WithName("ProductComponents")
        .WithSummary("The bill of materials of a product: each component and its quantity for one piece, its average and estimated cost, " +
                     "the estimated cost of one piece and how many pieces the free stock of the warehouse (default 1) can make")
        .Produces<BomView>().ProducesProblem(StatusCodes.Status404NotFound);

        asm.MapPut("/boms/{productId:int}", async (int productId, ComponentRequest body, HttpContext http, AssemblyService service) =>
        {
            var r = await service.SetComponentAsync(UserInfo.Acting(http.User), productId, body);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("ASSEMBLY", Form, ScreenAction.Edit).WithName("SetProductComponent")
        .WithSummary("Add a component to the bill of materials of a product, or change its quantity for one piece; a component tracks " +
                     "stock and is never the product itself nor a product made with it (modAssembly.SetProductComponent); Id = the line")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        asm.MapDelete("/boms/lines/{lineId:int}", async (int lineId, HttpContext http, AssemblyService service) =>
            Done(http, await service.RemoveComponentAsync(UserInfo.Acting(http.User), lineId), Results.NoContent))
        .Needs("ASSEMBLY", Form, ScreenAction.Edit).WithName("RemoveProductComponent")
        .WithSummary("Remove a component from a bill of materials (modAssembly.RemoveProductComponent)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        asm.MapGet("/orders", async (int? productId, HttpContext http, AssemblyService service) =>
            Results.Ok(await service.ListAsync(productId, ApiResults.English(http))))
        .Needs("ASSEMBLY", Form).WithName("AssemblyOrders")
        .WithSummary("The assembly orders, the newest first, optionally of one product: the quantity, the warehouse, the status (DRAFT, " +
                     "POSTED), the components cost and the cost of one piece")
        .Produces<List<AssemblyRow>>();

        asm.MapGet("/orders/{id:int}", async (int id, HttpContext http, AssemblyService service) =>
            await service.GetAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs("ASSEMBLY", Form).WithName("AssemblyOrder")
        .WithSummary("An assembly order with the components it issues (a draft is built again from the bill of materials at today's averages)")
        .Produces<AssemblyView>().ProducesProblem(StatusCodes.Status404NotFound);

        asm.MapPost("/orders", async (AssemblyRequest body, HttpContext http, AssemblyService service) =>
        {
            var r = await service.SaveAsync(UserInfo.Acting(http.User), 0, body);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("ASSEMBLY", Form, ScreenAction.Add).WithName("SaveAssemblyOrder")
        .WithSummary("A new draft: a product with a bill of materials, the quantity to assemble and the warehouse (modAssembly.SaveAssemblyOrder)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        asm.MapPut("/orders/{id:int}", async (int id, AssemblyRequest body, HttpContext http, AssemblyService service) =>
            Done(http, await service.SaveAsync(UserInfo.Acting(http.User), id, body), Results.NoContent))
        .Needs("ASSEMBLY", Form, ScreenAction.Edit).WithName("ChangeAssemblyOrder")
        .WithSummary("Change a draft; its lines are built again (modAssembly.SaveAssemblyOrder)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        asm.MapPost("/orders/{id:int}/post", async (int id, bool? confirm, HttpContext http, AssemblyService service) =>
        {
            var r = await service.PostAsync(UserInfo.Acting(http.User), id, confirm == true);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("ASSEMBLY", Form, ScreenAction.Edit).WithName("PostAssemblyOrder")
        .WithSummary("Post a draft: the components leave the warehouse at their average cost and the product enters it at their total " +
                     "cost / the quantity, updating its average; no journal entry (modAssembly.PostAssembly). Components over the free " +
                     "stock with ALLOW_NEGATIVE_STOCK answer 409 (code confirm): post again with ?confirm=true")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status409Conflict).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        asm.MapPost("/orders/{id:int}/unpost", async (int id, bool? confirm, HttpContext http, AssemblyService service) =>
            Done(http, await service.UnpostAsync(UserInfo.Acting(http.User), id, confirm == true), Results.NoContent))
        .Needs("ASSEMBLY", Form, ScreenAction.Edit).WithName("UnpostAssemblyOrder")
        .WithSummary("Unpost an order: the product leaves again and the components come back, each average taken back; it needs the " +
                     "stock of the product (409 confirm as for posting) (modAssembly.UnpostAssembly)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status409Conflict)
        .ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        asm.MapDelete("/orders/{id:int}", async (int id, HttpContext http, AssemblyService service) =>
            Done(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("ASSEMBLY", Form, ScreenAction.Delete).WithName("DeleteAssemblyOrder")
        .WithSummary("Delete a draft with its lines (modAssembly.DeleteAssembly)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
