using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The months to record: every month not recorded yet until the month of this day.</summary>
public sealed record DepreciationRequest(DateTime Through);

/// <summary>The months recorded.</summary>
public sealed record DepreciationRecorded(int Months);

/// <summary>A revaluation: the day, the new value and the months of life left.</summary>
public sealed record RevaluationRequest(DateTime? RevalDate, decimal NewValue, int MonthsLeft, string? Notes);

/// <summary>A transfer to another cost centre (empty = none).</summary>
public sealed record AssetTransferRequest(DateTime? TransferDate, int? ToCenterID, string? Notes);

/// <summary>A document created: its id.</summary>
public sealed record AssetCreated(int ID);

/// <summary>Fixed assets, the monthly depreciation, the revaluations and the transfers (plan 8, batch 8H-1, docs/104): the same service
/// as the pages /fixed-assets, /depreciation and /asset-changes (modAssets in Access).</summary>
public static class AssetsApi
{
    private const string Perm = "FIXED_ASSETS";

    public static void Map(RouteGroupBuilder secured)
    {
        var g = secured.MapGroup("/fixed-assets").WithTags("Fixed assets");

        g.MapGet("", async (string? search, bool? activeOnly, HttpContext http, AssetService service) =>
            Results.Ok(await service.AssetsAsync(ApiResults.English(http), search, activeOnly ?? false)))
        .Needs(Perm, AssetService.AssetsForm).WithName("ListFixedAssets")
        .WithSummary("The fixed assets with their value, accumulated depreciation, book value and monthly instalment (FixedAssetsQuery)")
        .Produces<List<AssetRow>>();

        g.MapGet("/{id:int}", async (int id, HttpContext http, AssetService service) =>
            await service.ShowAsync(id, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs(Perm, AssetService.AssetsForm).WithName("GetFixedAsset")
        .WithSummary("A fixed asset with its figures (AssetShow)")
        .Produces<AssetView>().ProducesProblem(StatusCodes.Status404NotFound);

        g.MapPost("", async (AssetRequest body, HttpContext http, AssetService service) =>
        {
            var (msg, id) = await service.SaveAsync(UserInfo.Acting(http.User), 0, body);
            return id > 0 ? Results.Ok(new AssetCreated(id)) : ApiResults.Refused(http, msg);
        })
        .Needs(Perm, AssetService.AssetsForm, ScreenAction.Add).WithName("CreateFixedAsset")
        .WithSummary("A new fixed asset with its purchase entry (modAssets.SaveAsset)")
        .Produces<AssetCreated>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPut("/{id:int}", async (int id, AssetRequest body, HttpContext http, AssetService service) =>
        {
            var (msg, _) = await service.SaveAsync(UserInfo.Acting(http.User), id, body);
            return ApiResults.OfMessage(http, msg, () => Results.NoContent());
        })
        .Needs(Perm, AssetService.AssetsForm, ScreenAction.Edit).WithName("UpdateFixedAsset")
        .WithSummary("Change an asset without depreciation, revaluation or transfer (modAssets.SaveAsset)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/{id:int}", async (int id, HttpContext http, AssetService service) =>
            ApiResults.OfMessage(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, AssetService.AssetsForm, ScreenAction.Delete).WithName("DeleteFixedAsset")
        .WithSummary("Delete an asset and its purchase entry (modAssets.DeleteAsset)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/disposal", async (int id, DisposalRequest body, HttpContext http, AssetService service) =>
            ApiResults.OfMessage(http, await service.DisposeAsync(UserInfo.Acting(http.User), id, body), () => Results.NoContent()))
        .Needs(Perm, AssetService.AssetsForm, ScreenAction.Edit).WithName("DisposeFixedAsset")
        .WithSummary("Sell or scrap an asset, with the output VAT on the price when asked (modAssets.DisposeAsset)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/{id:int}/disposal", async (int id, HttpContext http, AssetService service) =>
            ApiResults.OfMessage(http, await service.UndoDisposalAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, AssetService.AssetsForm, ScreenAction.Edit).WithName("UndoFixedAssetDisposal")
        .WithSummary("Take back the sale or scrapping of an asset (modAssets.UndoDisposal)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapGet("/depreciation", async (AssetService service) => Results.Ok(await service.PreviewAsync()))
        .Needs(Perm, AssetService.DepreciationForm).WithName("PreviewDepreciation")
        .WithSummary("The next month to record and what it will record for each asset (DepreciationRefresh)")
        .Produces<DepreciationPreview>();

        g.MapGet("/depreciation/runs", async (AssetService service) => Results.Ok(await service.RunsAsync()))
        .Needs(Perm, AssetService.DepreciationForm).WithName("ListDepreciationRuns")
        .WithSummary("The months of depreciation recorded, the latest first")
        .Produces<List<DepreciationRunRow>>();

        g.MapPost("/depreciation", async (DepreciationRequest body, HttpContext http, AssetService service) =>
        {
            var (msg, months) = await service.RecordThroughAsync(UserInfo.Acting(http.User), body.Through);
            return months > 0 ? Results.Ok(new DepreciationRecorded(months)) : ApiResults.Refused(http, msg);
        })
        .Needs(Perm, AssetService.DepreciationForm, ScreenAction.Add).WithName("RecordDepreciation")
        .WithSummary("Record the depreciation of every month not recorded yet until a month, in order (RecordDepreciationThrough)")
        .Produces<DepreciationRecorded>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/depreciation/last", async (HttpContext http, AssetService service) =>
            ApiResults.OfMessage(http, await service.DeleteLastRunAsync(UserInfo.Acting(http.User)), () => Results.NoContent()))
        .Needs(Perm, AssetService.DepreciationForm, ScreenAction.Delete).WithName("DeleteLastDepreciation")
        .WithSummary("Delete the depreciation of the last month recorded (modAssets.DeleteLastRun)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapGet("/{id:int}/changes", async (int id, DateTime? onDay, HttpContext http, AssetService service) =>
            await service.ChangesAsync(id, onDay ?? DateTime.Today, ApiResults.English(http)) is { } v ? Results.Ok(v) : ApiResults.NotFound(http))
        .Needs(Perm, AssetService.ChangesForm).WithName("GetFixedAssetChanges")
        .WithSummary("The revaluations and transfers of an asset and the months left of a revaluation on a day (AssetChangesRefresh)")
        .Produces<AssetChangesView>().ProducesProblem(StatusCodes.Status404NotFound);

        g.MapPost("/{id:int}/revaluations", async (int id, RevaluationRequest body, HttpContext http, AssetService service) =>
        {
            var (msg, rid) = await service.RevalueAsync(UserInfo.Acting(http.User), id, body.RevalDate, body.NewValue, body.MonthsLeft, body.Notes);
            return rid > 0 ? Results.Ok(new AssetCreated(rid)) : ApiResults.Refused(http, msg);
        })
        .Needs(Perm, AssetService.ChangesForm, ScreenAction.Add).WithName("RevalueFixedAsset")
        .WithSummary("Revalue an asset: surplus 3500 or impairment loss 5660 (modAssets.RevalueAsset)")
        .Produces<AssetCreated>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/{id:int}/revaluations/last", async (int id, HttpContext http, AssetService service) =>
            ApiResults.OfMessage(http, await service.DeleteLastRevaluationAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, AssetService.ChangesForm, ScreenAction.Delete).WithName("DeleteLastRevaluation")
        .WithSummary("Delete the last revaluation of an asset (modAssets.DeleteLastRevaluation)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/transfers", async (int id, AssetTransferRequest body, HttpContext http, AssetService service) =>
        {
            var (msg, tid) = await service.TransferAsync(UserInfo.Acting(http.User), id, body.TransferDate, body.ToCenterID, body.Notes);
            return tid > 0 ? Results.Ok(new AssetCreated(tid)) : ApiResults.Refused(http, msg);
        })
        .Needs(Perm, AssetService.ChangesForm, ScreenAction.Add).WithName("TransferFixedAsset")
        .WithSummary("Move an asset to another cost centre with its value and accumulated depreciation (modAssets.TransferAsset)")
        .Produces<AssetCreated>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapDelete("/{id:int}/transfers/last", async (int id, HttpContext http, AssetService service) =>
            ApiResults.OfMessage(http, await service.DeleteLastTransferAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs(Perm, AssetService.ChangesForm, ScreenAction.Delete).WithName("DeleteLastAssetTransfer")
        .WithSummary("Delete the last transfer of an asset, which goes back to its centre (modAssets.DeleteLastTransfer)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
