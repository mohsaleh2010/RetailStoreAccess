using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.Web.Api;

/// <summary>Messages to customers by SMS or WhatsApp (module 16 of docs/69, docs/127): the same service as the page /messages
/// (modMessages in Access). Everything needs MESSAGES (frmMessages); the gateways and the templates are changed with SETTINGS, and
/// the gateway keys are never returned.</summary>
public static class MessagesApi
{
    private const string Form = MessageService.Form;

    private static IResult Done(HttpContext http, StockResult r, Func<IResult> ok) => r.Status switch
    {
        SaveStatus.Saved => ok(),
        SaveStatus.NeedsConfirmation => ApiResults.Problem(http, StatusCodes.Status409Conflict, "confirm", r.Message),
        _ => ApiResults.Refused(http, r.Message),
    };

    /// <summary>A new message: its kind, channel, the document (invoice or order) or the customer, and the free text.</summary>
    public sealed record NewMessage(string? Kind, string? Channel, int DocId, int CustomerId, string? Text);

    /// <summary>A reminder to every customer owing at least MinBalance.</summary>
    public sealed record Reminders(string? Channel, decimal? MinBalance);

    /// <summary>The text of a template.</summary>
    public sealed record TemplateText(string? Text);

    public static void Map(RouteGroupBuilder secured)
    {
        var g = secured.MapGroup("/messages").WithTags("Messages");

        g.MapGet("", async (string? status, HttpContext http, MessageService service) =>
            Results.Ok(await service.ListAsync(status?.ToUpperInvariant(), ApiResults.English(http))))
        .Needs("MESSAGES", Form).WithName("Messages")
        .WithSummary("The messages, newest first, of one status (PENDING, SENT, FAILED, CANCELLED) or all")
        .Produces<List<MessageRow>>();

        g.MapGet("/records", async (string kind, HttpContext http, MessageService service) =>
            Results.Ok(await service.RecordsAsync(kind.ToUpperInvariant(), ApiResults.English(http))))
        .Needs("MESSAGES", Form).WithName("MessageRecords")
        .WithSummary("What a message of a kind can be about: the sales invoices (INVOICE), the ready orders (ORDER_READY), the customers " +
                     "who owe (REMINDER) or every customer (CUSTOM)")
        .Produces<List<MessageChoice>>();

        g.MapPost("", async (NewMessage body, HttpContext http, MessageService service) =>
        {
            var r = await service.QueueAsync(UserInfo.Acting(http.User), body.Kind?.ToUpperInvariant(), body.Channel?.ToUpperInvariant(),
                                             body.DocId, body.CustomerId, body.Text);
            return Done(http, r, () => Results.Ok(new PostedDocument(r.Id, "", 0, 0)));
        })
        .Needs("MESSAGES", Form, ScreenAction.Add).WithName("QueueMessage")
        .WithSummary("Add a message waiting to be sent: INVOICE or ORDER_READY with docId (its customer), REMINDER or CUSTOM with customerId " +
                     "(and the text), by SMS or WHATSAPP; the text comes from the template of the kind (modMessages.QueueMessage)")
        .Produces<PostedDocument>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/reminders", async (Reminders body, HttpContext http, MessageService service) =>
        {
            var r = await service.QueueRemindersAsync(UserInfo.Acting(http.User), body.Channel?.ToUpperInvariant(), body.MinBalance);
            return r.Message.Length > 0 ? ApiResults.Refused(http, r.Message) : Results.Ok(r);
        })
        .Needs("MESSAGES", Form, ScreenAction.Add).WithName("QueueReminders")
        .WithSummary("A payment reminder to every active customer owing at least minBalance, the largest balance first; a customer " +
                     "without a mobile or with a reminder waiting is skipped (modMessages.QueueReminders)")
        .Produces<MessageBatchResult>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/send", async (int id, HttpContext http, MessageService service) =>
        {
            var r = await service.SendAsync(UserInfo.Acting(http.User), id);
            return r.Status == SaveStatus.Saved ? Results.Ok(r) : ApiResults.Refused(http, r.Message);
        })
        .Needs("MESSAGES", Form).WithName("SendMessage")
        .WithSummary("Send a message waiting or failed: through the gateway of its channel, or WhatsApp by link (chatLink to open, the " +
                     "message counted sent); a failure is kept with its error (modMessages.SendMessage)")
        .Produces<MessageSendResult>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/send-pending", async (HttpContext http, MessageService service) =>
        {
            var r = await service.SendPendingAsync(UserInfo.Acting(http.User));
            return r.Message.Length > 0 ? ApiResults.Refused(http, r.Message) : Results.Ok(r);
        })
        .Needs("MESSAGES", Form).WithName("SendPendingMessages")
        .WithSummary("Send every message waiting through a gateway, the oldest first; WhatsApp by link is left for the user " +
                     "(modMessages.SendPendingMessages)")
        .Produces<MessageBatchResult>().ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPost("/{id:int}/cancel", async (int id, HttpContext http, MessageService service) =>
            Done(http, await service.CancelAsync(UserInfo.Acting(http.User), id), Results.NoContent))
        .Needs("MESSAGES", Form).WithName("CancelMessage")
        .WithSummary("Cancel a message before it is sent (modMessages.CancelMessage)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapGet("/settings", async (MessageService service) => Results.Ok(await service.SettingsAsync()))
        .Needs("MESSAGES", Form).WithName("MessageSettings")
        .WithSummary("The SMS and WhatsApp gateways (without their keys: only whether each is saved) and the three templates")
        .Produces<MessageSettingsView>();

        g.MapPut("/settings", async (MessageSettingsInput body, HttpContext http, MessageService service) =>
            Done(http, await service.SaveSettingsAsync(UserInfo.Acting(http.User), body), Results.NoContent))
        .Needs("SETTINGS").WithName("ChangeMessageSettings")
        .WithSummary("Change the gateways: addresses https:// with {PHONE} {TEXT} {SENDER}, an empty body = GET, a body starting with { = " +
                     "JSON, WhatsApp LINK or API; an empty key keeps the saved one (modMessages.SaveMessageSettings)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);

        g.MapPut("/templates/{kind}", async (string kind, TemplateText body, HttpContext http, MessageService service) =>
            Done(http, await service.SaveTemplateAsync(UserInfo.Acting(http.User), kind.ToUpperInvariant(), body.Text), Results.NoContent))
        .Needs("SETTINGS").WithName("ChangeMessageTemplate")
        .WithSummary("Change the template of INVOICE, REMINDER or ORDER_READY (up to 255 characters, with {CUSTOMER} {STORE} {NUMBER} " +
                     "{DATE} {AMOUNT} {BALANCE} {CURRENCY}; modMessages.SaveMessageTemplate)")
        .Produces(StatusCodes.Status204NoContent).ProducesProblem(StatusCodes.Status422UnprocessableEntity);
    }
}
