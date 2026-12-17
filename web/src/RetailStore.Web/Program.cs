using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.HttpOverrides;
using Microsoft.EntityFrameworkCore;
using MudBlazor;
using MudBlazor.Services;
using RetailStore.Data;
using RetailStore.UI;
using RetailStore.Web;
using RetailStore.Web.Api;
using RetailStore.Web.Components;

var builder = WebApplication.CreateBuilder(args);

// The data: the SQL Server database of plan 5 (the same one Access links to), or a SQLite file for development
// (created with the seed rows on first run). appsettings.json: Database:Provider = SqlServer | Sqlite.
string provider = builder.Configuration["Database:Provider"] ?? "Sqlite";
builder.Services.AddDbContextFactory<RetailDbContext>(options =>
{
    if (provider.Equals("SqlServer", StringComparison.OrdinalIgnoreCase))
    {
        options.UseSqlServer(builder.Configuration.GetConnectionString("SqlServer")
                             ?? throw new InvalidOperationException("ConnectionStrings:SqlServer is missing"));
    }
    else
    {
        options.UseSqlite(builder.Configuration.GetConnectionString("Sqlite") ?? "Data Source=App_Data/retailstore-dev.db");
    }
});

// Hosting (docs/88). The keys that protect the login cookie and the forms are kept in App_Data/keys (Hosting:KeysFolder),
// so a restart of the site (a shared host recycles it often) does not log everybody out. Behind a proxy that ends HTTPS,
// Hosting:ForwardedHeaders = true reads the client address and scheme from X-Forwarded-For / X-Forwarded-Proto.
string keysFolder = builder.Configuration["Hosting:KeysFolder"] is { Length: > 0 } folder
    ? folder
    : Path.Combine(builder.Environment.ContentRootPath, "App_Data", "keys");
builder.Services.AddDataProtection()
    .SetApplicationName("RetailStore.Web")
    .PersistKeysToFileSystem(new DirectoryInfo(keysFolder));
// The keys of the device made by the ZATCA onboarding of the web (docs/108) stay in App_Data/ZATCA (EInvoice:KeyFolder):
// an upload never touches App_Data, and the office tasks of the site sign with them.
builder.Services.AddSingleton(new RetailStore.Data.Services.EInvoiceSetupOptions(
    builder.Configuration["EInvoice:KeyFolder"] is { Length: > 0 } keyFolder
        ? keyFolder
        : Path.Combine(builder.Environment.ContentRootPath, "App_Data", "ZATCA")));
// The data copies of the backup page (docs/109) stay in App_Data/Backups (Backup:Folder), never uploaded over; the restore of a
// server backup from the web is off unless Backup:AllowRestore = true (a server the customer owns; a shared host refuses it).
builder.Services.AddSingleton(new RetailStore.Data.Services.BackupOptions(
    builder.Configuration["Backup:Folder"] is { Length: > 0 } backupFolder
        ? backupFolder
        : Path.Combine(builder.Environment.ContentRootPath, "App_Data", "Backups"),
    builder.Configuration.GetValue("Backup:AllowRestore", false)));
bool forwardedHeaders = builder.Configuration.GetValue("Hosting:ForwardedHeaders", false);
if (forwardedHeaders)
{
    builder.Services.Configure<ForwardedHeadersOptions>(options =>
    {
        options.ForwardedHeaders = ForwardedHeaders.XForwardedFor | ForwardedHeaders.XForwardedProto;
        options.KnownIPNetworks.Clear();
        options.KnownProxies.Clear();
    });
}

builder.Services.AddAuthentication(CookieAuthenticationDefaults.AuthenticationScheme)
    .AddCookie(options =>
    {
        options.LoginPath = "/account/login";
        options.LogoutPath = "/account/logout";
        options.AccessDeniedPath = "/account/login";
        options.Cookie.Name = "RetailStore.Auth";
        options.Cookie.HttpOnly = true;
        options.Cookie.SameSite = SameSiteMode.Strict;
        options.Cookie.SecurePolicy = CookieSecurePolicy.SameAsRequest;
        options.ExpireTimeSpan = TimeSpan.FromHours(10);
        options.SlidingExpiration = true;
    });
builder.Services.AddAuthorization();
builder.AddRetailApi();             // the REST API /api/v1 (docs/77): JWT tokens, OpenAPI
builder.Services.AddCascadingAuthenticationState();
builder.Services.AddRetailStoreUi();
builder.Services.AddMudServices(options =>
{
    // the messages of the screens: bottom-left, three seconds
    options.SnackbarConfiguration.PositionClass = Defaults.Classes.Position.BottomLeft;
    options.SnackbarConfiguration.VisibleStateDuration = 3000;
    options.SnackbarConfiguration.PreventDuplicates = true;
    options.SnackbarConfiguration.SnackbarVariant = Variant.Filled;
});

builder.Services.AddRazorComponents()
    .AddInteractiveServerComponents();

var app = builder.Build();

if (!provider.Equals("SqlServer", StringComparison.OrdinalIgnoreCase))
{
    Directory.CreateDirectory(Path.Combine(app.Environment.ContentRootPath, "App_Data"));
    using var scope = app.Services.CreateScope();
    using var db = scope.ServiceProvider.GetRequiredService<IDbContextFactory<RetailDbContext>>().CreateDbContext();
    DbSetup.EnsureSqliteDatabase(db);
}

if (forwardedHeaders)
{
    app.UseForwardedHeaders();
}
if (!app.Environment.IsDevelopment())
{
    app.UseHsts();
}
// The screens answer errors with pages; the API (/api) with problem details (JSON), never a page.
app.UseWhen(context => !ApiSetup.IsApi(context), screens =>
{
    if (!app.Environment.IsDevelopment())
    {
        screens.UseExceptionHandler("/Error", createScopeForErrors: true);
    }
    screens.UseStatusCodePagesWithReExecute("/not-found", createScopeForStatusCodePages: true);
});
app.UseWhen(ApiSetup.IsApi, api => api.UseExceptionHandler());
// routing after the error pages: a re-executed request (/not-found for an unknown address, /Error) finds its page again;
// with the implicit routing at the start of the pipeline it kept no page and answered 404 with an empty body
app.UseRouting();
app.UseHttpsRedirection();

app.UseAuthentication();
app.UseAuthorization();
app.UseRetailApi();
app.UseAntiforgery();

app.MapStaticAssets();
app.MapHealth();                    // GET /health: the site answers and reaches its database (docs/88)
app.MapAccountEndpoints();
app.MapBackupDownload();   // the data copies of the backup page (docs/109)
app.MapAttachmentDownload();   // the files of the attachments page (docs/126)
app.MapRetailApiDocs();
app.MapRazorComponents<App>()
    .AddInteractiveServerRenderMode()
    .AddAdditionalAssemblies(typeof(RetailStore.UI.Layout.MainLayout).Assembly);

app.Run();

/// <summary>The entry point, visible to the tests.</summary>
public partial class Program;
