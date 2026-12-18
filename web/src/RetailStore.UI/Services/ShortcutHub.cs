using RetailStore.Domain.Lists;

namespace RetailStore.UI.Services;

/// <summary>The keyboard shortcuts of the open page (docs/89 4.7 item 5): the page (or its list, record or form) registers what each
/// command does; the last one registered answers (a side panel over a list). KeyboardShortcuts in the frame listens to the keys.</summary>
public sealed class ShortcutHub
{
    private readonly List<(object Owner, Dictionary<string, Func<Task>> Commands)> stack = [];

    public event Action? HelpRequested;

    /// <summary>Ctrl+K: the global search of the frame (docs/94).</summary>
    public event Action? PaletteRequested;

    public IDisposable Register(object owner, Dictionary<string, Func<Task>> commands)
    {
        stack.Add((owner, commands));
        return new Remover(() => stack.RemoveAll(s => ReferenceEquals(s.Owner, owner)));
    }

    /// <summary>Runs a command: help is the frame's own; else the newest owner that has it. True when something ran.</summary>
    public async Task<bool> RunAsync(string command)
    {
        if (command == Shortcuts.Help)
        {
            HelpRequested?.Invoke();
            return true;
        }
        if (command == Shortcuts.Palette)
        {
            PaletteRequested?.Invoke();
            return true;
        }
        for (int i = stack.Count - 1; i >= 0; i--)
        {
            if (stack[i].Commands.TryGetValue(command, out var run))
            {
                await run();
                return true;
            }
        }
        return false;
    }

    public bool Has(string command) => command is Shortcuts.Help or Shortcuts.Palette || stack.Any(s => s.Commands.ContainsKey(command));

    private sealed class Remover(Action remove) : IDisposable
    {
        public void Dispose() => remove();
    }
}
