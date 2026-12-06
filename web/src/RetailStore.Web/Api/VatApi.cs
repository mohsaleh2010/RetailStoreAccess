using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>A draft of the period: the corrections of earlier periods (+/-) and the credit carried from the last return (empty = the
/// credit of the last filed return).</summary>
public sealed record VatDraftRequest(DateTime? PeriodFrom, DateTime? PeriodTo, decimal Corrections, decimal? CarriedCredit);

/// <summary>The filing of a draft: the day (after its period, not after today) and the reference at the authority.</summary>
public sealed record VatFileRequest(DateTime? FiledDate, string? FilingRef);

/// <summary>The reason a filed return goes back to a draft.</summary>
public sealed record VatUnfileRequest(string? Reason);

/// <summary>The payment of a filed return: the day, the amount and the bank account it was paid from.</summary>
public sealed record VatPayRequest(DateTime? PaidDate, decimal Amount, int AccountCode);

/// <summary>The new draft and its id.</summary>
public sealed record VatDraftSaved(int VatReturnID);

/// <summary>The VAT return (plan 8, batch 8G-2, docs/101): the same service as the page /vat-return (modVat in Access).</summary>
public static class VatApi
{
    public static void Map(RouteGroupBuilder secured)
    {
        var vat = secured.MapGroup("/vat-returns").WithTags("VAT return");

        vat.MapGet("", async (VatService service) => Results.Ok(await service.HistoryAsync()))
        .Needs("VAT_RETURN", VatService.Form).WithName("ListVatReturns")
        .WithSummary("The saved returns, the latest period first (lstReturns)")
        .Produces<List<VatHistoryRow>>();

        vat.MapGet("/calculate", async (DateTime? from, DateTime? to, HttpContext http, VatService service) =>
        {
            var (msg, view) = await service.CalculateAsync(UserInfo.Acting(http.User), from, to);
            return view is null ? ApiResults.Refused(http, msg) : Results.Ok(view);
        })
        .Needs("VAT_RETURN", VatService.Form).WithName("CalculateVatReturn")
        .WithSummary("The return of a period: the saved one (a draft follows the documents), else the boxes from the documents now (VatCalculate)")
        .WithDescription("The boxes are those of the operating country: 16 of the Saudi return, 14 of the Egyptian form 10. Info warns about an " +
                         "overlapping return and the e-invoices of the period the platform has not accepted.")
        .Produces<VatView>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        vat.MapGet("/{id:int}", async (int id, HttpContext http, VatService service) =>
        {
            var (_, view) = await service.ShowAsync(id);
            return view is null ? ApiResults.NotFound(http) : Results.Ok(view);
        })
        .Needs("VAT_RETURN", VatService.Form).WithName("GetVatReturn")
        .WithSummary("A saved return with its boxes, its state and the change of the documents since its filing (VatShowReturn)")
        .Produces<VatView>().ProducesProblem(StatusCodes.Status404NotFound);

        vat.MapGet("/pay-accounts", async (HttpContext http, VatService service) => Results.Ok(await service.PayAccountsAsync(ApiResults.English(http))))
        .Needs("VAT_RETURN", VatService.Form).WithName("VatPayAccounts")
        .WithSummary("The accounts a payment of VAT may come from (banks and Mada / wallets)")
        .Produces<List<VatPayAccount>>();

        vat.MapPost("", async (VatDraftRequest body, HttpContext http, VatService service) =>
        {
            if (body.PeriodFrom is not { } from || body.PeriodTo is not { } to)
            {
                return ApiResults.Refused(http, "أدخل بداية الفترة الضريبية ونهايتها.");
            }
            var (msg, id) = await service.SaveDraftAsync(UserInfo.Acting(http.User), from, to, body.Corrections, body.CarriedCredit);
            return ApiResults.OfMessage(http, msg, () => Results.Ok(new VatDraftSaved(id)));
        })
        .Needs("VAT_RETURN", VatService.Form, ScreenAction.Add).WithName("SaveVatDraft")
        .WithSummary("Save a new draft of a period with the figures of the documents (modVat.SaveVatDraft)")
        .WithDescription("One return per period: a period that overlaps another return is refused.")
        .Produces<VatDraftSaved>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        vat.MapPut("/{id:int}", async (int id, VatDraftRequest body, HttpContext http, VatService service) =>
        {
            if (body.PeriodFrom is not { } from || body.PeriodTo is not { } to)
            {
                return ApiResults.Refused(http, "أدخل بداية الفترة الضريبية ونهايتها.");
            }
            var (msg, _) = await service.SaveDraftAsync(UserInfo.Acting(http.User), from, to, body.Corrections, body.CarriedCredit, id);
            return ApiResults.OfMessage(http, msg, () => Results.NoContent());
        })
        .Needs("VAT_RETURN", VatService.Form, ScreenAction.Edit).WithName("UpdateVatDraft")
        .WithSummary("Save a draft again: the figures of the documents now with the corrections and the carried credit sent")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        vat.MapDelete("/{id:int}", async (int id, HttpContext http, VatService service) =>
            ApiResults.OfMessage(http, await service.DeleteDraftAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs("VAT_RETURN", VatService.Form, ScreenAction.Delete).WithName("DeleteVatDraft")
        .WithSummary("Delete a draft (modVat.DeleteVatDraft); a filed return is unfiled first")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        vat.MapPost("/{id:int}/file", async (int id, VatFileRequest body, HttpContext http, VatService service) =>
            body.FiledDate is not { } day
                ? ApiResults.Refused(http, WorkPages.VatFiledDateMissing)
                : ApiResults.OfMessage(http, await service.FileAsync(UserInfo.Acting(http.User), id, day, body.FilingRef), () => Results.NoContent()))
        .Needs("VAT_RETURN", VatService.Form, ScreenAction.Add).WithName("FileVatReturn")
        .WithSummary("File a draft: its figures kept as they are and the settlement entry made on the day (modVat.FileVatReturn)")
        .WithDescription("The returns are filed in order; the journal is synced (VAT_RETURN: output and input VAT to the settlement account 2250).")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        vat.MapPost("/{id:int}/unfile", async (int id, VatUnfileRequest body, HttpContext http, VatService service) =>
            ApiResults.OfMessage(http, await service.UnfileAsync(UserInfo.Acting(http.User), id, body.Reason), () => Results.NoContent()))
        .Needs("VAT_RETURN", VatService.Form, ScreenAction.Delete).WithName("UnfileVatReturn")
        .WithSummary("Back to a draft with a reason, the settlement entry removed (modVat.UnfileVatReturn); not while paid or a later return is filed")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        vat.MapPost("/{id:int}/payment", async (int id, VatPayRequest body, HttpContext http, VatService service) =>
            body.PaidDate is not { } day
                ? ApiResults.Refused(http, WorkPages.VatPayMissing)
                : ApiResults.OfMessage(http, await service.PayAsync(UserInfo.Acting(http.User), id, day, body.Amount, body.AccountCode),
                                       () => Results.NoContent()))
        .Needs("VAT_RETURN", VatService.Form, ScreenAction.Edit).WithName("PayVatReturn")
        .WithSummary("Record the payment of a filed return (modVat.PayVatReturn; journal VAT_PAYMENT: 2250 / the bank)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        vat.MapDelete("/{id:int}/payment", async (int id, HttpContext http, VatService service) =>
            ApiResults.OfMessage(http, await service.CancelPaymentAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs("VAT_RETURN", VatService.Form, ScreenAction.Edit).WithName("CancelVatPayment")
        .WithSummary("Cancel the payment of a return (modVat.CancelVatPayment)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
