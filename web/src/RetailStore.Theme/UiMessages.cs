using MudBlazor;

namespace RetailStore.Theme;

/// <summary>The kinds of messages of the pages (docs/90 10) as MudBlazor severities: "error", "warning", "success", else
/// an information.</summary>
public static class UiMessages
{
    public static Severity Severity(string? kind) => kind switch
    {
        "error" => MudBlazor.Severity.Error,
        "warning" => MudBlazor.Severity.Warning,
        "success" => MudBlazor.Severity.Success,
        _ => MudBlazor.Severity.Info,
    };
}
