using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The key file, the certificate and OpenSSL of frmZatcaSetup (an empty value clears it).</summary>
public sealed record ZatcaSetupRequest(string? OpenSslPath, string? KeyFile, string? Certificate);

/// <summary>A step of the onboarding: the OTP of the Fatoora portal (step 1), the branch and the activity in the certificate.</summary>
public sealed record ZatcaStepRequest(string? Otp, string? Branch, string? Industry);

/// <summary>The fields of frmEtaSetup by their Settings name (EInvoiceSetupService.EtaFields); a secret left out (null) keeps its value.</summary>
public sealed record EtaSetupRequest(Dictionary<string, string?>? Values);

/// <summary>The setup of the e-invoicing platforms (plan 8, batch 8J-2, docs/108): the same service as the pages /zatca-setup and
/// /eta-setup (modZatcaApi / modZatcaXml frmZatcaSetup and modEtaReceipt frmEtaSetup in Access). A question of the screen is a 409
/// "confirm", answered by the same request with ?confirm=true.</summary>
public static class EInvoiceSetupApi
{
    private static ScreenNoteResponse Note(HttpContext http, ScreenNote n) => new(ApiResults.Text(http, n.Message), n.Warning);

    private static IResult Answer(HttpContext http, SetupAnswer a) => a.Question is { } q
        ? ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", q)
        : Results.Ok(Note(http, a.Note!));

    public static void Map(RouteGroupBuilder secured)
    {
        var zatca = secured.MapGroup("/zatca-setup").WithTags("E-invoicing setup");

        zatca.MapGet("", async (EInvoiceSetupService service) => Results.Ok(await service.ZatcaStateAsync()))
        .Needs("SETTINGS", EInvoiceSetupService.ZatcaForm).WithName("ZatcaSetupState")
        .WithSummary("The key file, the certificate and the stage of the onboarding of the device (ZatcaSetupLoad, ZatcaOnboardShow)")
        .Produces<ZatcaSetupState>();

        zatca.MapPut("", async (ZatcaSetupRequest body, HttpContext http, EInvoiceSetupService service) =>
            ApiResults.OfMessage(http, await service.ZatcaSaveAsync(UserInfo.Acting(http.User), body.OpenSslPath, body.KeyFile, body.Certificate),
                                 () => Results.NoContent()))
        .Needs("SETTINGS", EInvoiceSetupService.ZatcaForm).WithName("SaveZatcaSetup")
        .WithSummary("Save OpenSSL, the key file and the certificate of the device (ZatcaSetupSave)")
        .WithDescription("Audited. The certificate may be pasted as PEM or base64.")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        zatca.MapPost("/steps/{step:int}", async (int step, ZatcaStepRequest body, bool? confirm, HttpContext http, EInvoiceSetupService service) =>
            step is < 1 or > 3
                ? ApiResults.NotFound(http)
                : Answer(http, await service.ZatcaStepAsync(UserInfo.Acting(http.User), step, body.Otp, body.Branch, body.Industry, confirm == true)))
        .Needs("SETTINGS", EInvoiceSetupService.ZatcaForm).WithName("ZatcaOnboardStep")
        .WithSummary("Step 1 (compliance CSID with the OTP), 2 (the six compliance samples) or 3 (production CSID) of the onboarding (ZatcaOnboardStep)")
        .WithDescription("The key and the certificate request are made by .NET on the server; step 1 over an earlier onboarding answers 409 confirm.")
        .Produces<ScreenNoteResponse>().ProducesProblem(StatusCodes.Status409Conflict);

        zatca.MapPost("/test-certificate", async (bool? confirm, HttpContext http, EInvoiceSetupService service) =>
            Answer(http, await service.ZatcaTestCertificateAsync(UserInfo.Acting(http.User), confirm == true)))
        .Needs("SETTINGS", EInvoiceSetupService.ZatcaForm).WithName("ZatcaTestCertificate")
        .WithSummary("A key and a self-signed certificate to try the signing, in the test environment only (ZatcaSetupTestCertificate)")
        .Produces<ScreenNoteResponse>().ProducesProblem(StatusCodes.Status409Conflict);

        zatca.MapGet("/signed-xml", async (string? number, HttpContext http, EInvoiceSetupService service) =>
            await service.ZatcaExportXmlAsync(number) is not { } r
                ? ApiResults.Refused(http, "رقم فاتورة البيع:")
                : r.Xml.Length == 0
                    ? ApiResults.Refused(http, r.Note.Message)
                    : Results.File(System.Text.Encoding.UTF8.GetBytes(r.Xml), "application/xml", r.FileName))
        .Needs("SETTINGS", EInvoiceSetupService.ZatcaForm).WithName("ZatcaSignedXml")
        .WithSummary("The signed XML of a sales invoice by its number, to check with ZATCA's SDK; nothing is saved (ZatcaSetupExportXml)")
        .Produces(StatusCodes.Status200OK, contentType: "application/xml").ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        var eta = secured.MapGroup("/eta-setup").WithTags("E-invoicing setup");

        eta.MapGet("", async (EInvoiceSetupService service) => Results.Ok(await service.EtaStateAsync()))
        .Needs("SETTINGS", EInvoiceSetupService.EtaForm).WithName("EtaSetupState")
        .WithSummary("The fields of the Egyptian setup (never a secret: only whether it is set) and what is missing (EtaSetupLoad, EtaSetupShow)")
        .Produces<EtaSetupState>();

        eta.MapPut("", async (EtaSetupRequest body, HttpContext http, EInvoiceSetupService service) =>
            ApiResults.OfMessage(http, await service.EtaSaveAsync(UserInfo.Acting(http.User), body.Values ?? []), () => Results.NoContent()))
        .Needs("SETTINGS", EInvoiceSetupService.EtaForm).WithName("SaveEtaSetup")
        .WithSummary("Save the credentials of the POS and of the program and the signing program (EtaSetupSave)")
        .WithDescription("Every field of EtaFields; a field left out is cleared, except a secret, which keeps its value. Audited.")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        eta.MapPost("/test-login", async (HttpContext http, EInvoiceSetupService service) =>
            Results.Ok(Note(http, await service.EtaTestLoginAsync(UserInfo.Acting(http.User)))))
        .Needs("SETTINGS", EInvoiceSetupService.EtaForm).WithName("EtaTestLogin")
        .WithSummary("Log in with the saved credentials of the POS and of the program; nothing is sent (EtaSetupTestLogin)")
        .Produces<ScreenNoteResponse>();
    }
}
