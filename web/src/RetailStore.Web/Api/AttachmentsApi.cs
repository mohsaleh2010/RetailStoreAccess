using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>Attachments (module 17 of docs/69, docs/126): the same service as the page /attachments (modAttachments in Access). A
/// file is sent in JSON as Base64 and kept inside the database; it is read back as the file itself. Everything needs ATTACHMENTS
/// (frmAttachments); a file of another user is deleted with SETTINGS, and the largest file is changed with SETTINGS.</summary>
public static class AttachmentsApi
{
    private const string Form = AttachmentService.Form;

    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) => r.Status switch
    {
        SaveStatus.Saved => ok(),
        SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
        _ => ApiResults.Refused(http, r.Message),
    };

    /// <summary>A new attachment: the kind and id of its record, the file name, its content in Base64 and a description.</summary>
    public sealed record NewAttachment(string? Kind, int DocId, string? FileName, string? Content, string? Description);

    /// <summary>The largest file allowed, in KB (10 to 10240).</summary>
    public sealed record AttachLimit(decimal? MaxKB);

    public static void Map(RouteGroupBuilder secured)
    {
        var a = secured.MapGroup("/attachments").WithTags("Attachments");

        a.MapGet("", async (string? kind, int? docId, HttpContext http, AttachmentService service) =>
            Results.Ok(await service.ListAsync(kind?.ToUpperInvariant(), docId ?? 0, ApiResults.English(http))))
        .Needs("ATTACHMENTS", Form).WithName("Attachments")
        .WithSummary("The attachments of one record (kind = PURCHASE, SALE, PURCHASE_ORDER, EXPENSE, CASH_VOUCHER, CHEQUE, MANUAL_ENTRY, " +
                     "ASSET, CONTRACT, EMPLOYEE, CUSTOMER, SUPPLIER, and docId), or every attachment without a kind; newest first, " +
                     "without their content")
        .Produces<List<AttachmentRow>>();

        a.MapGet("/records", async (string kind, HttpContext http, AttachmentService service) =>
            Results.Ok(await service.RecordsAsync(kind.ToUpperInvariant(), ApiResults.English(http))))
        .Needs("ATTACHMENTS", Form).WithName("AttachmentRecords")
        .WithSummary("The records of a kind a file can be attached to: the newest documents first by their number, the customers, " +
                     "suppliers and employees by name")
        .Produces<List<AttachRecordChoice>>();

        a.MapGet("/{id:int}/file", async (int id, HttpContext http, AttachmentService service) =>
            await service.FileAsync(UserInfo.EmployeeId(http.User), id) is { } f
                ? Results.File(f.Content, f.ContentType, f.FileName)
                : Results.NotFound())
        .Needs("ATTACHMENTS", Form).WithName("AttachmentFile")
        .WithSummary("The file of an attachment, with its name and content type")
        .Produces(StatusCodes.Status200OK).Produces(StatusCodes.Status404NotFound);

        a.MapPost("", async (NewAttachment body, HttpContext http, AttachmentService service) =>
        {
            byte[]? content;
            try
            {
                content = string.IsNullOrEmpty(body.Content) ? null : Convert.FromBase64String(body.Content);
            }
            catch (FormatException)
            {
                return ApiResults.Refused(http, "الملف فارغ.");
            }
            var r = await service.AddAsync(UserInfo.Acting(http.User), body.Kind?.ToUpperInvariant(), body.DocId, body.FileName, content,
                                           body.Description);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, "", 0, 0)));
        })
        .Needs("ATTACHMENTS", Form, ScreenAction.Add).WithName("AddAttachment")
        .WithSummary("Attach a file to a record: its kind and id, the file name (pictures, PDF, Word, Excel and text only), its content " +
                     "in Base64 and a description; refused above the largest size of the settings (modAttachments.SaveAttachmentData)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        a.MapDelete("/{id:int}", async (int id, HttpContext http, AttachmentService service) =>
            Done(http, await service.DeleteAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("ATTACHMENTS", Form, ScreenAction.Delete).WithName("DeleteAttachment")
        .WithSummary("Delete an attachment: the user who added it, or a user with SETTINGS (modAttachments.DeleteAttachment)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        a.MapGet("/settings", async (AttachmentService service) =>
            Results.Ok(new AttachLimit((await service.SummaryAsync("", 0)).MaxKB)))
        .Needs("ATTACHMENTS", Form).WithName("AttachmentSettings")
        .WithSummary("The largest file allowed, in KB")
        .Produces<AttachLimit>();

        a.MapPut("/settings", async (AttachLimit body, HttpContext http, AttachmentService service) =>
            Done(http, await service.SaveLimitAsync(UserInfo.Acting(http.User), body.MaxKB), Results.NoContent))
        .Needs("SETTINGS").WithName("ChangeAttachmentSettings")
        .WithSummary("Change the largest file allowed, 10 to 10240 KB (modAttachments.SaveAttachLimit)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
