using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The body of POST /product-variants/{id}: the sizes and the colours, separated by a comma or a line.</summary>
public sealed record VariantsRequest(string? Sizes, string? Colors);

/// <summary>The body of PUT /product-variants/{id}/price.</summary>
public sealed record VariantPriceRequest(decimal SellingPrice);

/// <summary>Sizes and colours (module 11 of docs/69, docs/120): the same service as the page /product-variants
/// (modVariants in Access).</summary>
public static class VariantsApi
{
    private const string Form = VariantService.VariantsForm;

    public static void Map(RouteGroupBuilder secured)
    {
        var v = secured.MapGroup("/product-variants").WithTags("Products");

        v.MapGet("", async (HttpContext http, VariantService service) => Results.Ok(await service.ModelsAsync(ApiResults.English(http))))
        .Needs("PRODUCTS", Form).WithName("VariantModels")
        .WithSummary("The products that can be a model, the models with sizes and colours first, with how many variants and their stock")
        .Produces<List<VariantModelRow>>();

        v.MapGet("/{id:int}", async (int id, HttpContext http, VariantService service) =>
            Results.Ok(await service.VariantsAsync(id, ApiResults.English(http))))
        .Needs("PRODUCTS", Form).WithName("ModelVariants")
        .WithSummary("The sizes and colours of a model, each a product with its own code, barcode, stock and price (VariantStockQuery)")
        .Produces<List<VariantRow>>();

        v.MapPost("/{id:int}", async (int id, VariantsRequest body, HttpContext http, VariantService service) =>
        {
            var r = await service.GenerateAsync(UserInfo.Acting(http.User), id, body.Sizes, body.Colors);
            return r.Status == SaveStatus.Saved ? Results.Ok(new PostedDocument(r.Id, "", 0, 0)) : ApiResults.Refused(http, r.Message);
        })
        .Needs("PRODUCTS", Form, ScreenAction.Add).WithName("GenerateVariants")
        .WithSummary("Make a product for each new size x colour of a model, then the model inactive (modVariants.GenerateVariants); Id = how many")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        v.MapPut("/{id:int}/price", async (int id, VariantPriceRequest body, HttpContext http, VariantService service) =>
        {
            var r = await service.ApplyPriceAsync(UserInfo.Acting(http.User), id, body.SellingPrice);
            return r.Status == SaveStatus.Saved ? Results.NoContent() : ApiResults.Refused(http, r.Message);
        })
        .Needs("PRODUCTS", Form, ScreenAction.Edit).WithName("ApplyVariantPrice")
        .WithSummary("One selling price for a model and every size and colour of it (modVariants.ApplyVariantPrice)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
