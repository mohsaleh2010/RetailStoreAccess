using MudBlazor;
using RetailStore.Domain.Lists;

namespace RetailStore.UI.Services;

/// <summary>The one system of messages of the web (docs/89 4.7 item 2, docs/93): four kinds always in the same place (the corner of
/// the page): a success goes away by itself, a warning, an error (stays until closed) and an information. An error may carry a
/// button for the action that fixes it ("عرض المخزون"); a master-data change that can be taken back carries "تراجع" for
/// ListRules.UndoSeconds seconds. The text is the service's message as it is, translated where it is shown.</summary>
public sealed class Notifier(ISnackbar snackbar, UiLanguage l, IDialogService dialogs)
{
    public void Success(string message) => Show(message, Severity.Success, null, null, 4000);
    public void Info(string message) => Show(message, Severity.Info, null, null, 6000);
    public void Warning(string message) => Show(message, Severity.Warning, null, null, 8000);

    /// <summary>An error stays until the user closes it; with an action ("عرض المخزون") its button.</summary>
    public void Error(string message, string? actionText = null, Func<Task>? action = null) =>
        Show(message, Severity.Error, actionText, action, 0);

    /// <summary>A change that can be taken back (docs/89 4.7 item 2: a product stopped, a draft deleted) with "تراجع".</summary>
    public void WithUndo(string message, UndoKind kind, Func<Task> undo)
    {
        if (!ListRules.CanUndo(kind))
        {
            Success(message);
            return;
        }
        DateTime done = DateTime.Now;
        Show(message, Severity.Success, "تراجع", async () =>
        {
            if (ListRules.WithinUndo(done, DateTime.Now))
            {
                await undo();
            }
        }, ListRules.UndoSeconds * 1000);
    }

    /// <summary>A new notification (docs/94): its title already in the user's language, with "فتح" when it has a page.</summary>
    public void Notice(string shownTitle, Func<Task>? open)
    {
        snackbar.Add(shownTitle, Severity.Info, o =>
        {
            o.VisibleStateDuration = 8000;
            o.ShowCloseIcon = true;
            o.CloseAfterNavigation = false;
            if (open is not null)
            {
                o.Action = l.T("فتح");
                o.ActionColor = Color.Inherit;
                o.OnClick = async _ => await open();
            }
        });
    }

    /// <summary>A kind of DataScreen message ("error", "warning", "success", else info).</summary>
    public void Show(string message, string kind)
    {
        switch (kind)
        {
            case "error": Error(message); break;
            case "warning": Warning(message); break;
            case "success": Success(message); break;
            default: Info(message); break;
        }
    }

    private void Show(string message, Severity severity, string? actionText, Func<Task>? action, int visibleMs)
    {
        if (string.IsNullOrWhiteSpace(message))
        {
            return;
        }
        snackbar.Add(l.T(message), severity, o =>
        {
            o.RequireInteraction = visibleMs == 0;
            if (visibleMs > 0)
            {
                o.VisibleStateDuration = visibleMs;
            }
            o.ShowCloseIcon = true;
            o.CloseAfterNavigation = false;
            if (actionText is not null && action is not null)
            {
                o.Action = l.T(actionText);
                o.ActionColor = Color.Inherit;
                o.OnClick = async _ => await action();
            }
        });
    }

    /// <summary>A question (SaveStatus.NeedsConfirmation, 409 confirm): the dialog tells the result and answers yes / no.</summary>
    public async Task<bool> ConfirmAsync(string question, string yes = "نعم", string no = "لا", bool danger = false)
    {
        var parameters = new DialogParameters<Components.Erp.ConfirmDialog>
        {
            { x => x.Message, l.T(question) },
            { x => x.YesText, l.T(yes) },
            { x => x.NoText, l.T(no) },
            { x => x.Danger, danger },
        };
        var dialog = await dialogs.ShowAsync<Components.Erp.ConfirmDialog>(l.T("تأكيد"), parameters,
            new DialogOptions { MaxWidth = MaxWidth.ExtraSmall, FullWidth = true, CloseOnEscapeKey = true });
        var result = await dialog.Result;
        return result is { Canceled: false, Data: true };
    }
}
