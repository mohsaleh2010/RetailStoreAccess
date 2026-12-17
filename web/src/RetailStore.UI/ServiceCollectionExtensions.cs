using Microsoft.Extensions.DependencyInjection;
using RetailStore.Data.Journal;
using RetailStore.Data.Services;
using RetailStore.UI.Services;

namespace RetailStore.UI;

public static class ServiceCollectionExtensions
{
    /// <summary>The services of the screens (the database itself is registered by the host: web or MAUI).</summary>
    public static IServiceCollection AddRetailStoreUi(this IServiceCollection services)
    {
        services.AddErpUiKit();   // UiLanguage, UiTheme, UiCurrency, ShortcutService, ErpMudLocalizer (RetailStore.UI.Kit)
        services.AddScoped<IStoreInfo, StoreInfo>();
        services.AddScoped<ICurrencySource>(sp => sp.GetRequiredService<IStoreInfo>());   // the currency of the settings
        services.AddScoped<PermissionService>();
        services.AddScoped<DataScreenService>();
        services.AddScoped<SalesService>();
        services.AddScoped<PosService>();
        services.AddScoped<PurchaseService>();
        services.AddScoped<StockService>();
        services.AddScoped<StockDocService>();
        services.AddScoped<StockNoteService>();
        services.AddScoped<SalesOrderService>();
        services.AddScoped<QuotationService>();
        services.AddScoped<InstallmentService>();
        services.AddScoped<LoyaltyService>();
        services.AddScoped<SerialService>();
        services.AddScoped<BatchService>();
        services.AddScoped<LandedCostService>();
        services.AddScoped<AssemblyService>();
        services.AddScoped<HrService>();
        services.AddScoped<ApprovalService>();
        services.AddScoped<AttachmentService>();
        services.AddScoped<MessageService>();
        services.AddScoped<VariantService>();
        services.AddScoped<PurchaseOrderService>();
        services.AddScoped<LabelService>();
        services.AddScoped<SecurityService>();
        services.AddScoped<IJournalSourceReader, ServerViewJournalReader>();
        services.AddScoped<JournalService>();
        services.AddScoped<TreasuryService>();
        services.AddScoped<BankReconService>();
        services.AddScoped<ManualEntryService>();
        services.AddScoped<RepDocService>();
        services.AddScoped<RepDayService>();
        services.AddScoped<CommissionService>();
        services.AddScoped<ChequeService>();
        services.AddScoped<AgingService>();
        services.AddScoped<FiscalService>();
        services.AddScoped<VatService>();
        services.AddScoped<TouchService>();
        services.AddScoped<OpeningService>();
        services.AddScoped<BudgetService>();
        services.AddScoped<AssetService>();
        services.AddScoped<PayrollService>();
        services.AddScoped<UserAdminService>();
        services.AddScoped<AuditLogService>();
        services.AddScoped<SearchService>();
        services.AddScoped<EInvoiceScreenService>();   // plan 8, batch 8J-1 (docs/107)
        services.AddScoped<OfficeSyncScreenService>();
        services.AddScoped<EnglishNamesService>();
        services.AddScoped<EInvoiceSetupService>();   // plan 8, batch 8J-2 (docs/108)
        services.AddScoped<BackupService>();          // plan 8, batch 8K (docs/109)
        services.AddScoped<DatabaseStatusService>();
        services.AddScoped<ActivationService>();
        services.AddScoped<RepService>();
        services.AddScoped<RepDaySession>();   // the rep day the office acts for (docs/96)
        services.AddScoped<AccountingService>();
        services.AddScoped<DashboardService>();
        services.AddScoped<IndicatorsService>();
        services.AddScoped<ReportService>();
        services.AddScoped<HomeReports>();
        services.AddScoped<RetailStore.UI.Layout.NavState>();   // favourites, recent screens, folded menu (localStorage)
        return services;
    }
}
