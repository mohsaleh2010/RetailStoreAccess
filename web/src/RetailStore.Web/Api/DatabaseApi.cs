using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>The backup list: the backups the server remembers and the data copies of the site, and why the server list could not be
/// read ("" = it could).</summary>
public sealed record BackupListResponse(List<BackupFileRow> Rows, string Problem);

/// <summary>A backup made: the file, whether it is a data copy (to download from /backups/files/{name}) and the message.</summary>
public sealed record BackupMadeResponse(string File, bool DataCopy, string Message);

/// <summary>The database, the backup and the activations (plan 8, batch 8K, docs/109): the same services as the pages /backup,
/// /database and /activation. As docs/89 decision 7, what changes the database itself (the restore, the upgrade scripts, the
/// backup folder) stays on the pages, never in the API.</summary>
public static class DatabaseApi
{
    public static void Map(RouteGroupBuilder secured)
    {
        var backups = secured.MapGroup("/backups").WithTags("Backup");

        backups.MapGet("", async (HttpContext http, BackupService service) => Results.Ok(await service.StateAsync(UserInfo.Acting(http.User))))
        .Needs("BACKUP", BackupService.Form).WithName("BackupState")
        .WithSummary("Where the data is, the last backup and how many are kept (BackupLoad)")
        .Produces<BackupState>();

        backups.MapGet("/list", async (HttpContext http, BackupService service) =>
        {
            var (rows, problem) = await service.ListAsync();
            return Results.Ok(new BackupListResponse(rows, ApiResults.Text(http, problem)));
        })
        .Needs("BACKUP", BackupService.Form).WithName("ListBackups")
        .WithSummary("The backups of the server (msdb history) and the data copies of the site, newest first (BackupRefreshList)")
        .Produces<BackupListResponse>();

        backups.MapPost("", async (HttpContext http, BackupService service) =>
        {
            var r = await service.BackupAsync(UserInfo.Acting(http.User));
            return r.Ok ? Results.Ok(new BackupMadeResponse(r.File, r.DataCopy, ApiResults.Text(http, BackupService.DoneMessage(r))))
                        : ApiResults.Refused(http, r.Problem);
        })
        .Needs("BACKUP", BackupService.Form).WithName("MakeBackup")
        .WithSummary("A backup now: BACKUP DATABASE ... COPY_ONLY verified, else a data copy of every table with its rows counted (BackupRun)")
        .Produces<BackupMadeResponse>();

        backups.MapGet("/files/{name}", (string name, BackupService service) =>
            service.CopyPath(name) is { } path ? Results.File(path, "application/zip", name, enableRangeProcessing: true) : Results.NotFound())
        .Needs("BACKUP", BackupService.Form).WithName("DownloadDataCopy")
        .WithSummary("Download a data copy of the site (a zipped SQLite file of every table)")
        .Produces(StatusCodes.Status200OK, contentType: "application/zip");

        var database = secured.MapGroup("/database").WithTags("Database");

        database.MapGet("", async (HttpContext http, DatabaseStatusService service) =>
        {
            var s = await service.StateAsync();
            return Results.Ok(s with { QueriesProblem = ApiResults.Text(http, s.QueriesProblem) });
        })
        .Needs("SQL_SERVER", DatabaseStatusService.Form).WithName("DatabaseState")
        .WithSummary("The server and database, the version of the query views against this program, the tables missing, ServerLiveSince")
        .Produces<DatabaseState>();

        database.MapGet("/tables", async (DatabaseStatusService service) => Results.Ok(await service.TablesAsync()))
        .Needs("SQL_SERVER", DatabaseStatusService.Form).WithName("DatabaseTables")
        .WithSummary("Every table of the program: whether the database has it and its rows")
        .Produces<List<DatabaseTableRow>>();

        var activations = secured.MapGroup("/activations").WithTags("Activation");

        activations.MapGet("", async (HttpContext http, PermissionService permissions, ActivationService service) =>
            await permissions.IsAdministratorAsync(UserInfo.EmployeeId(http.User))
                ? Results.Ok(await service.ListAsync())
                : ApiResults.Problem(http, StatusCodes.Status403Forbidden, "forbidden", ActivationService.AdminOnly))
        .Needs("", ActivationService.Form).WithName("ListActivations")
        .WithSummary("The computers on which Access is activated (administrators; the site itself needs no activation)")
        .Produces<List<ActivationRow>>();

        activations.MapDelete("/{id:int}", async (int id, HttpContext http, ActivationService service) =>
            ApiResults.OfMessage(http, await service.RemoveAsync(UserInfo.Acting(http.User), id), () => Results.NoContent()))
        .Needs("", ActivationService.Form).WithName("RemoveActivation")
        .WithSummary("Remove the activation of a computer (RemoveActivation): Access asks it for a new code")
        .WithDescription("Administrators only. Audited as DEACTIVATE.");
    }
}
