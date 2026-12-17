using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web;

/// <summary>The file of an attachment for the page /attachments (docs/126): the signed-in user of the site who may open frmAttachments
/// gets it by its id, opened in the browser for a picture or a PDF, else downloaded; the API has the same at
/// /api/v1/attachments/{id}/file.</summary>
public static class AttachmentDownload
{
    public const string Route = "/attachment-files";

    public static void MapAttachmentDownload(this WebApplication app)
    {
        app.MapGet(Route + "/{id:int}", async (int id, bool? download, HttpContext http, PermissionService permissions,
                                               AttachmentService attachments) =>
        {
            int user = UserInfo.EmployeeId(http.User);
            if (await permissions.OpenProblemAsync(user, AttachmentService.Form) is { Length: > 0 })
            {
                return Results.Forbid();
            }
            if (await attachments.FileAsync(user, id) is not { } f)
            {
                return Results.NotFound();
            }
            http.Response.Headers.XContentTypeOptions = "nosniff";
            bool inline = download != true && (f.ContentType.StartsWith("image/", StringComparison.Ordinal) || f.ContentType == "application/pdf");
            return inline ? Results.File(f.Content, f.ContentType) : Results.File(f.Content, f.ContentType, f.FileName);
        }).RequireAuthorization();
    }
}
