using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>Human resources (module 14 of docs/69, docs/124): the same service as the pages /hr, /attendance and /my-attendance
/// (modHR in Access). The check-in and check-out of the user himself need no permission (frmMyAttendance opens for every user).</summary>
public static class HrApi
{
    private const string Form = HrService.HrForm;
    private const string AttendanceForm = HrService.AttendanceForm;

    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) => r.Status switch
    {
        SaveStatus.Saved => ok(),
        SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
        _ => ApiResults.Refused(http, r.Message),
    };

    /// <summary>The end of a contract: its date and reason.</summary>
    public sealed record ContractEnd(DateTime? EndedOn, string? Reason);

    public static void Map(RouteGroupBuilder secured)
    {
        var hr = secured.MapGroup("/hr").WithTags("Human resources");

        hr.MapGet("/employees", async (HrService service) => Results.Ok(await service.EmployeesAsync()))
        .Needs("HR", Form).WithName("HrEmployees")
        .WithSummary("The active employees with their job title, hire date and basic salary")
        .Produces<List<HrEmployeeRow>>();

        hr.MapGet("/expiring", async (HrService service) => Results.Ok(await service.ExpiringAsync()))
        .Needs("HR", Form).WithName("HrExpiring")
        .WithSummary("The documents expired or expiring within the alert days of the settings, the fixed-term contracts that end within " +
                     "them and the probations that end within them (HrExpiringQuery), by due date")
        .Produces<List<HrExpiringRow>>();

        hr.MapGet("/documents", async (int? employeeId, HrService service) => Results.Ok(await service.DocumentsAsync(employeeId ?? 0)))
        .Needs("HR", Form).WithName("EmployeeDocuments")
        .WithSummary("The documents of an employee (or of all): type, number, issue and expiry dates, the days left and the state " +
                     "(NONE, EXPIRED, NEAR, OK)")
        .Produces<List<EmployeeDocRow>>();

        hr.MapPost("/documents", async (EmployeeDocRequest body, HttpContext http, HrService service) =>
        {
            var r = await service.SaveDocumentAsync(UserInfo.Acting(http.User), 0, body);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("HR", Form, ScreenAction.Add).WithName("AddEmployeeDocument")
        .WithSummary("Add a document of an employee: IQAMA, NATIONAL_ID, PASSPORT, WORK_PERMIT, HEALTH_CARD, DRIVING or OTHER, its number " +
                     "once per employee and type (modHR.SaveEmployeeDocument)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        hr.MapPut("/documents/{id:int}", async (int id, EmployeeDocRequest body, HttpContext http, HrService service) =>
            Done(http, await service.SaveDocumentAsync(UserInfo.Acting(http.User), id, body), Results.NoContent))
        .Needs("HR", Form, ScreenAction.Edit).WithName("ChangeEmployeeDocument")
        .WithSummary("Change a document of an employee (modHR.SaveEmployeeDocument)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        hr.MapDelete("/documents/{id:int}", async (int id, HttpContext http, HrService service) =>
            Done(http, await service.DeleteDocumentAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("HR", Form, ScreenAction.Delete).WithName("DeleteEmployeeDocument")
        .WithSummary("Delete a document of an employee (modHR.DeleteEmployeeDocument)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        hr.MapGet("/contracts", async (int? employeeId, HrService service) => Results.Ok(await service.ContractsAsync(employeeId ?? 0)))
        .Needs("HR", Form).WithName("EmployeeContracts")
        .WithSummary("The contracts of an employee (or of all), the newest first: type (FIXED, OPEN), dates, probation, pay, status " +
                     "(DRAFT, ACTIVE, ENDED)")
        .Produces<List<ContractRow>>();

        hr.MapPost("/contracts", async (ContractRequest body, HttpContext http, HrService service) =>
        {
            var r = await service.SaveContractAsync(UserInfo.Acting(http.User), 0, body);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, r.Number, 0, 0)));
        })
        .Needs("HR", Form, ScreenAction.Add).WithName("AddEmployeeContract")
        .WithSummary("A new draft contract (HRC-): a fixed-term one has an end after its start (modHR.SaveContract)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        hr.MapPut("/contracts/{id:int}", async (int id, ContractRequest body, HttpContext http, HrService service) =>
            Done(http, await service.SaveContractAsync(UserInfo.Acting(http.User), id, body), Results.NoContent))
        .Needs("HR", Form, ScreenAction.Edit).WithName("ChangeEmployeeContract")
        .WithSummary("Change a draft contract (modHR.SaveContract)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        hr.MapPost("/contracts/{id:int}/activate", async (int id, HttpContext http, HrService service) =>
            Done(http, await service.ActivateAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("HR", Form, ScreenAction.Edit).WithName("ActivateEmployeeContract")
        .WithSummary("Activate a draft contract: the contract active before ends the day before its start (a renewal) and its pay, job " +
                     "title and hire date go to the employee for the payroll (modHR.ActivateContract)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        hr.MapPost("/contracts/{id:int}/end", async (int id, ContractEnd body, HttpContext http, HrService service) =>
            Done(http, await service.EndAsync(UserInfo.Acting(http.User), id, body.EndedOn, body.Reason), Results.NoContent))
        .Needs("HR", Form, ScreenAction.Edit).WithName("EndEmployeeContract")
        .WithSummary("End an active contract on a date, not before its start, with a reason (modHR.EndContract)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        hr.MapDelete("/contracts/{id:int}", async (int id, HttpContext http, HrService service) =>
            Done(http, await service.DeleteContractAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("HR", Form, ScreenAction.Delete).WithName("DeleteEmployeeContract")
        .WithSummary("Delete a draft contract (modHR.DeleteContract)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        hr.MapGet("/attendance", async (int? employeeId, DateTime? from, DateTime? to, HrService service) =>
            Results.Ok(await service.AttendanceAsync(employeeId ?? 0, from, to)))
        .Needs("HR", AttendanceForm).WithName("Attendance")
        .WithSummary("The days of attendance of an employee (or of all) in a period: status (PRESENT, ABSENT, LEAVE), check-in and " +
                     "check-out, worked, late, early and overtime minutes, who recorded it (SELF, MANUAL)")
        .Produces<List<AttendanceRow>>();

        hr.MapPut("/attendance", async (AttendanceRequest body, HttpContext http, HrService service) =>
            Done(http, await service.SaveAttendanceAsync(UserInfo.Acting(http.User), body), Results.NoContent))
        .Needs("HR", AttendanceForm, ScreenAction.Edit).WithName("SaveAttendance")
        .WithSummary("Record the day of an employee (added or replaced: one row per employee and day), its minutes counted against the " +
                     "working day of the settings (modHR.SaveAttendance)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        hr.MapDelete("/attendance/{id:int}", async (int id, HttpContext http, HrService service) =>
            Done(http, await service.DeleteAttendanceAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("HR", AttendanceForm, ScreenAction.Delete).WithName("DeleteAttendance")
        .WithSummary("Delete a day of attendance (modHR.DeleteAttendance)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        hr.MapPut("/settings", async (HrSettingsRequest body, HttpContext http, HrService service) =>
            Done(http, await service.SaveSettingsAsync(UserInfo.Acting(http.User), body), Results.NoContent))
        .Needs("HR", AttendanceForm, ScreenAction.Edit).WithName("SaveHrSettings")
        .WithSummary("The working day (hh:mm), the grace of lateness, the alert days and whether employees check themselves in " +
                     "(modHR.SaveHrSettings)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        secured.MapGet("/my-attendance", async (HttpContext http, HrService service) =>
            Results.Ok(await service.AttendanceAsync(UserInfo.EmployeeId(http.User), DateTime.Today.AddDays(-30), null)))
        .WithTags("Human resources").WithName("MyAttendance")
        .WithSummary("The days of attendance of the user himself in the last 31 days")
        .Produces<List<AttendanceRow>>();

        secured.MapPost("/my-attendance/check-in", async (HttpContext http, HrService service) =>
            Done(http, await service.CheckInAsync(UserInfo.Acting(http.User)), Results.NoContent))
        .WithTags("Human resources").WithName("CheckIn")
        .WithSummary("The user checks himself in now, once a day, while self attendance is on (modHR.CheckInNow)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        secured.MapPost("/my-attendance/check-out", async (HttpContext http, HrService service) =>
            Done(http, await service.CheckOutAsync(UserInfo.Acting(http.User)), Results.NoContent))
        .WithTags("Human resources").WithName("CheckOut")
        .WithSummary("The user checks himself out now, after his check-in of today (modHR.CheckOutNow)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
