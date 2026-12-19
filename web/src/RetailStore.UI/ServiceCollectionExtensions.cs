using Microsoft.Extensions.DependencyInjection.Extensions;
using Microsoft.Extensions.DependencyInjection;
using MudBlazor;
using MudBlazor.Services;
using RetailStore.Data.Journal;
using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.UI;

public static class ServiceCollectionExtensions
{
    /// <summary>The services of the screens (the database itself is registered by the host: web or MAUI).</summary>
    public static IServiceCollection AddRetailStoreUi(this IServiceCollection services)
    {
        // MudBlazor (docs/91): messages at the end of the line, below (docs/90 10)
        services.AddMudServices(config =>
        {
            config.SnackbarConfiguration.PositionClass = Defaults.Classes.Position.BottomEnd;
            config.SnackbarConfiguration.VisibleStateDuration = 4000;
            config.SnackbarConfiguration.ShowTransitionDuration = 200;
            config.SnackbarConfiguration.HideTransitionDuration = 150;
        });
        services.AddScoped<UiLanguage>();
        services.AddScoped<PreferenceService>();
        services.AddScoped<IStoreInfo, StoreInfo>();
        services.AddScoped<PermissionService>();
        services.AddScoped<DataScreenService>();
        services.AddScoped<DataScreenListService>();     // docs/93: the list pages
        services.AddScoped<SavedViewService>();
        services.AddScoped<DraftService>();
        services.AddScoped<ActivityService>();
        services.AddScoped<SalesListService>();
        services.AddScoped<DocumentListService>();       // docs/95: the document lists and record pages
        services.AddScoped<DocumentRecordService>();
        services.AddScoped<PartyRecordService>();
        services.AddScoped<ProductRecordService>();
        services.AddScoped<MasterRecordService>();
        services.AddScoped<SalesService>();
        services.AddScoped<PosService>();
        services.AddScoped<PurchaseService>();
        services.AddScoped<StockService>();
        services.AddScoped<StockDocsService>();
        services.AddScoped<SecurityService>();
        services.AddScoped<AccountSecurityService>();       // docs/92 (the host registers ISecretProtector)
        services.AddScoped<UserAdminService>();
        services.AddScoped<MenuRefresh>();
        services.AddScoped<Notifier>();          // docs/93: messages, shortcuts, the list left by the user
        services.AddScoped<ShortcutHub>();
        services.AddScoped<ListState>();
        services.AddScoped<IJournalSourceReader, ServerViewJournalReader>();
        services.AddScoped<JournalService>();
        services.AddScoped<TreasuryService>();
        services.AddScoped<BankReconService>();
        services.AddScoped<ManualEntryService>();
        services.AddScoped<RepDocService>();
        services.AddScoped<AccountingService>();
        services.AddScoped<DashboardService>();
        services.AddScoped<IndicatorsService>();
        services.AddScoped<NotificationService>();          // docs/94: notifications, search, dashboard cards
        services.TryAddSingleton<NotificationBus>();
        services.TryAddSingleton<INotificationMailer, NoMailer>();
        services.AddScoped<SearchService>();
        services.AddScoped<DashboardWidgetService>();
        services.AddScoped<ReportService>();
        return services;
    }
}
