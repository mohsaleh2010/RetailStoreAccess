using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The answer of a button of a screen: the message (in the language of the request) and whether it is a warning.</summary>
public sealed record ScreenNoteResponse(string Message, bool Warning);

/// <summary>The settings of e-invoicing of frmEInvoices: the environment (TEST, SIMULATION, PRODUCTION) and the switch.</summary>
public sealed record EInvoiceSettingsRequest(string? Environment, bool Enabled);

/// <summary>The cancellation of a valid Egyptian document at ETA: the reason sent to the authority.</summary>
public sealed record EInvoiceCancelRequest(string? Reason);

/// <summary>The setting of the office tasks: the computer that runs them (empty = by hand only) and every how many minutes (0..1440).</summary>
public sealed record OfficeSyncSettingsRequest(string? Computer, string? Minutes);

/// <summary>A run of the office tasks: what it did and the message of the screen.</summary>
public sealed record OfficeSyncRunResponse(OfficeSyncRun Run, ScreenNoteResponse Note);

/// <summary>The English names to save.</summary>
public sealed record EnglishNamesRequest(EnglishNameChange[]? Names);

/// <summary>How many English names were saved, with the message of the screen.</summary>
public sealed record EnglishNamesSaved(int Saved, string Message);

/// <summary>E-invoicing, the office tasks and the English names (plan 8, batch 8J-1, docs/107): the same services as the pages
/// /einvoices, /office-sync and /english-names (modEInvoice, modOfficeSync and modEnglishNames in Access).</summary>
public static class EInvoicingApi
{
    private static ScreenNoteResponse Note(HttpContext http, ScreenNote n) => new(ApiResults.Text(http, n.Message), n.Warning);

    public static void Map(RouteGroupBuilder secured)
    {
        var einv = secured.MapGroup("/einvoices").WithTags("E-invoicing");

        einv.MapGet("/state", async (EInvoiceScreenService service) => Results.Ok(await service.StateAsync(DateTime.Now)))
        .Needs("EINVOICE", EInvoiceScreenService.Form).WithName("EInvoiceState")
        .WithSummary("The switch, the environment, the platform of the country, the documents pending more than 20 hours and why it cannot send yet")
        .Produces<EInvoiceScreenState>();

        einv.MapGet("", async (DateTime? from, DateTime? to, string? choice, HttpContext http, EInvoiceScreenService service) =>
            Results.Ok(await service.DocsAsync(from, to, choice ?? "ATTENTION", ApiResults.English(http))))
        .Needs("EINVOICE", EInvoiceScreenService.Form).WithName("ListEInvoiceDocs")
        .WithSummary("The sales invoices and returns of a period with their e-invoicing status (EInvoicesShow), the latest first")
        .WithDescription("choice: ATTENTION (pending, rejected, invalid, warning; the default), SENT, NOT_SENT or ALL.")
        .Produces<List<EInvoiceDocRow>>();

        einv.MapGet("/{kind}/{id:int}/log", async (string kind, int id, EInvoiceScreenService service) =>
            Results.Ok(await service.LogAsync(kind.ToUpperInvariant(), id)))
        .Needs("EINVOICE", EInvoiceScreenService.Form).WithName("EInvoiceDocLog")
        .WithSummary("The requests of a document (SALE or RETURN) to the platform and its replies (EInvoicesPick)")
        .Produces<List<EInvoiceLogRow>>();

        einv.MapPut("/settings", async (EInvoiceSettingsRequest body, HttpContext http, EInvoiceScreenService service) =>
            ApiResults.OfMessage(http, await service.SaveSettingsAsync(UserInfo.Acting(http.User), body.Environment ?? "TEST", body.Enabled),
                                 () => Results.NoContent()))
        .Needs("EINVOICE", EInvoiceScreenService.Form).WithName("SaveEInvoiceSettings")
        .WithSummary("Change the environment and the switch of e-invoicing (EInvoiceSettingChanged)")
        .WithDescription("Needs the store settings permission; sending is enabled only when the platform of the country is set up. Audited.")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        einv.MapPost("/{kind}/{id:int}/send", async (string kind, int id, HttpContext http, EInvoiceScreenService service) =>
            Results.Ok(Note(http, await service.SendPickedAsync(UserInfo.Acting(http.User), kind.ToUpperInvariant(), id))))
        .Needs("EINVOICE", EInvoiceScreenService.Form, ScreenAction.Edit).WithName("SendEInvoiceDoc")
        .WithSummary("Send one document to the platform again (EInvoicesSendPicked)")
        .Produces<ScreenNoteResponse>();

        einv.MapPost("/send-pending", async (HttpContext http, EInvoiceScreenService service) =>
            Results.Ok(Note(http, await service.SendAllAsync(UserInfo.Acting(http.User)))))
        .Needs("EINVOICE", EInvoiceScreenService.Form, ScreenAction.Edit).WithName("SendPendingEInvoices")
        .WithSummary("Send every pending document, oldest first; stops at the first network problem (EInvoicesSendAll)")
        .Produces<ScreenNoteResponse>();

        einv.MapPost("/refresh", async (HttpContext http, EInvoiceScreenService service) =>
            Results.Ok(Note(http, await service.RefreshAsync(UserInfo.Acting(http.User)))))
        .Needs("EINVOICE", EInvoiceScreenService.Form, ScreenAction.Edit).WithName("RefreshEInvoices")
        .WithSummary("Egypt: read the result of every submitted document (EInvoicesRefresh)")
        .Produces<ScreenNoteResponse>();

        einv.MapPost("/{kind}/{id:int}/cancel", async (string kind, int id, EInvoiceCancelRequest body, HttpContext http,
                                                       EInvoiceScreenService service) =>
        {
            var note = await service.CancelPickedAsync(UserInfo.Acting(http.User), kind.ToUpperInvariant(), id, body.Reason);
            return note is null ? ApiResults.Refused(http, "سبب إلغاء المستند لدى المصلحة:") : Results.Ok(Note(http, note));
        })
        .Needs("EINVOICE", EInvoiceScreenService.Form, ScreenAction.Edit).WithName("CancelEInvoiceDoc")
        .WithSummary("Egypt: cancel a valid document at ETA with a reason (EInvoicesCancelPicked)")
        .WithDescription("In Saudi Arabia a document is corrected by a credit note, never cancelled: the answer says so.")
        .Produces<ScreenNoteResponse>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var office = secured.MapGroup("/office-sync").WithTags("Office tasks");

        office.MapGet("", async (OfficeSyncScreenService service) => Results.Ok(await service.StateAsync(DateTime.Now)))
        .Needs("OFFICE_SYNC", OfficeSyncScreenService.Form).WithName("OfficeSyncScreen")
        .WithSummary("The setting and the state of the office tasks as frmOfficeSync shows them (OfficeSyncShow)")
        .Produces<OfficeSyncScreenState>();

        office.MapGet("/log", async (OfficeSyncScreenService service) => Results.Ok(await service.LogAsync()))
        .Needs("OFFICE_SYNC", OfficeSyncScreenService.Form).WithName("OfficeSyncLog")
        .WithSummary("The last 200 runs of the office tasks, the latest first")
        .Produces<List<OfficeSyncLogRow>>();

        office.MapPut("/settings", async (OfficeSyncSettingsRequest body, HttpContext http, OfficeSyncScreenService service) =>
            ApiResults.OfMessage(http, await service.SaveAsync(UserInfo.Acting(http.User), body.Computer, body.Minutes), () => Results.NoContent()))
        .Needs("OFFICE_SYNC", OfficeSyncScreenService.Form).WithName("SaveOfficeSyncSettings")
        .WithSummary("The computer that runs the office tasks and every how many minutes (OfficeSyncSave)")
        .WithDescription("Minutes from 0 (by hand only) to 1440. Audited (OFFICE_SYNC_SETTINGS).")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        office.MapPost("/run", async (HttpContext http, OfficeSyncScreenService service) =>
        {
            var (run, note) = await service.RunNowAsync(UserInfo.Acting(http.User));
            return Results.Ok(new OfficeSyncRunResponse(run, Note(http, note)));
        })
        .Needs("OFFICE_SYNC", OfficeSyncScreenService.Form).WithName("RunOfficeSync")
        .WithSummary("Run the office tasks now on the web server: the journal, then the pending e-invoices (OfficeSyncRunNow)")
        .Produces<OfficeSyncRunResponse>();

        var names = secured.MapGroup("/english-names").WithTags("English names");

        names.MapGet("", async (string? table, bool? missingOnly, EnglishNamesService service) =>
            Results.Ok(await service.ListAsync(table, missingOnly ?? true)))
        .Needs("SETTINGS", EnglishNamesService.Form).WithName("ListEnglishNames")
        .WithSummary("The names of a table (or ALL) with their English name; by default only those without one (EnglishNamesShow)")
        .Produces<List<EnglishNameRow>>();

        names.MapGet("/suggest", (string? text) => Results.Ok(RetailStore.Domain.Common.Transliteration.Suggest(text)))
        .Needs("SETTINGS", EnglishNamesService.Form).WithName("SuggestEnglishName")
        .WithSummary("The English name suggested for an Arabic name (Transliterate)")
        .Produces<string>();

        names.MapPut("", async (EnglishNamesRequest body, HttpContext http, EnglishNamesService service) =>
        {
            var (problem, saved) = await service.SaveAsync(UserInfo.Acting(http.User), body.Names ?? []);
            return problem.Length > 0 ? ApiResults.Refused(http, problem)
                                      : Results.Ok(new EnglishNamesSaved(saved, ApiResults.Text(http, EnglishNamesService.SavedMessage(saved))));
        })
        .Needs("SETTINGS", EnglishNamesService.Form, ScreenAction.Edit).WithName("SaveEnglishNames")
        .WithSummary("Save English names (SaveEnglishNameRows): nothing is written when one is longer than its field")
        .WithDescription("Each name that changed is an EDIT line of the audit trail; an empty name removes it.")
        .Produces<EnglishNamesSaved>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
