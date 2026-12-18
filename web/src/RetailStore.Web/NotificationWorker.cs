using System.Net;
using System.Net.Mail;
using RetailStore.Data.Services;

namespace RetailStore.Web;

/// <summary>The scheduled notifications (docs/89 4.7 item 1, docs/94): every Notifications:Minutes (default 5, 0 = off) the
/// site brings every user's notifications up to date (NotificationService.RefreshAllAsync); the new ones reach his open pages
/// at once through NotificationBus and his e-mail when he chose it.</summary>
public sealed class NotificationWorker(IServiceScopeFactory scopes, IConfiguration config, ILogger<NotificationWorker> log) : BackgroundService
{
    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        int minutes = config.GetValue("Notifications:Minutes", 5);
        if (minutes <= 0)
        {
            return;
        }
        // a moment after the start, so the site answers first
        await Task.Delay(TimeSpan.FromSeconds(20), stoppingToken).ContinueWith(_ => { }, CancellationToken.None);
        using var timer = new PeriodicTimer(TimeSpan.FromMinutes(minutes));
        do
        {
            try
            {
                using var scope = scopes.CreateScope();
                int added = await scope.ServiceProvider.GetRequiredService<NotificationService>().RefreshAllAsync(DateTime.Now, stoppingToken);
                if (added > 0)
                {
                    log.LogInformation("Notifications: {Count} new", added);
                }
            }
            catch (OperationCanceledException) when (stoppingToken.IsCancellationRequested)
            {
                return;
            }
            catch (Exception e)
            {
                log.LogWarning(e, "Notifications: the run failed; the next one tries again");
            }
        }
        while (await timer.WaitForNextTickAsync(stoppingToken).AsTask().ContinueWith(t => !t.IsCanceled && t.Result, CancellationToken.None));
    }
}

/// <summary>The e-mail of the notifications through the SMTP server of Notifications:Smtp (Host, Port, User, Password, From,
/// Ssl). The password stays in appsettings.Production.json of the site, never in the repository (docs/88).</summary>
public sealed class SmtpNotificationMailer(IConfiguration config) : INotificationMailer
{
    private IConfigurationSection Smtp => config.GetSection("Notifications:Smtp");

    public bool Ready => !string.IsNullOrWhiteSpace(Smtp["Host"]) && !string.IsNullOrWhiteSpace(Smtp["From"]);

    public async Task SendAsync(string to, string subject, string body, CancellationToken cancel = default)
    {
        var s = Smtp;
        using var client = new SmtpClient(s["Host"], s.GetValue("Port", 587)) { EnableSsl = s.GetValue("Ssl", true) };
        if (!string.IsNullOrEmpty(s["User"]))
        {
            client.Credentials = new NetworkCredential(s["User"], s["Password"]);
        }
        using var mail = new MailMessage(s["From"]!, to, subject, body) { BodyEncoding = System.Text.Encoding.UTF8, SubjectEncoding = System.Text.Encoding.UTF8 };
        await client.SendMailAsync(mail, cancel);
    }
}
