using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web;

/// <summary>The download of a data copy of the backup page (docs/109): the signed-in user of the site who may open frmBackup gets one
/// of the zipped copies of App_Data/Backups by its name (never a path); the API has the same at /api/v1/backups/files/{name}.</summary>
public static class BackupDownload
{
    public const string Route = "/backup-files";

    public static void MapBackupDownload(this WebApplication app)
    {
        app.MapGet(Route + "/{name}", async (string name, HttpContext http, PermissionService permissions, BackupService backups) =>
        {
            if (await permissions.OpenProblemAsync(UserInfo.EmployeeId(http.User), BackupService.Form) is { Length: > 0 })
            {
                return Results.Forbid();
            }
            return backups.CopyPath(name) is { } path
                ? Results.File(path, "application/zip", name, enableRangeProcessing: true)
                : Results.NotFound();
        }).RequireAuthorization();
    }
}
