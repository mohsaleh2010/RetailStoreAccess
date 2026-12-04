namespace RetailStore.UI.Components.Shared;

/// <summary>Where a step of a document stands (DocLifecycle, template G).</summary>
public enum LifecycleState { Done, Current, Pending, Skipped, Failed }

/// <summary>A step of the cycle of a document: its state code (DRAFT, SENT ...), caption and icon (in the interface
/// language), where it stands, and when / by whom it was reached.</summary>
public sealed record LifecycleStep(string Code, string Caption, string Icon, LifecycleState State, string? Stamp = null);

public static class Lifecycle
{
    /// <summary>The steps of a document from the ordered codes of its cycle and its status: the ones before it done, it
    /// current (done when it is the last one: the cycle is over), the others pending. A status outside the cycle
    /// (CANCELLED, REJECTED) ends the bar: the steps up to reachedBefore done, then a failed step with endCaption.
    /// skipped: codes of the cycle this document did not go through (a transfer received at once is never in transit).</summary>
    public static List<LifecycleStep> Steps(IReadOnlyList<(string Code, string Caption, string Icon)> cycle, string status,
                                            Func<string, string?>? stampOf = null, string? reachedBefore = null,
                                            string? endCaption = null, IReadOnlyCollection<string>? skipped = null)
    {
        var codes = cycle.Select(c => c.Code).ToList();
        int at = codes.IndexOf(status);
        var steps = new List<LifecycleStep>();
        if (at < 0)
        {
            int last = codes.IndexOf(reachedBefore ?? "");
            for (int i = 0; i <= last; i++)
            {
                steps.Add(Step(cycle[i], LifecycleState.Done, stampOf));
            }
            steps.Add(new LifecycleStep(status, endCaption ?? status, "", LifecycleState.Failed, stampOf?.Invoke(status)));
            return steps;
        }
        for (int i = 0; i < cycle.Count; i++)
        {
            var state = skipped is not null && skipped.Contains(cycle[i].Code) && i != at ? LifecycleState.Skipped
                : i < at ? LifecycleState.Done
                : i == at ? (i == cycle.Count - 1 ? LifecycleState.Done : LifecycleState.Current)
                : LifecycleState.Pending;
            steps.Add(Step(cycle[i], state, stampOf));
        }
        return steps;
    }

    private static LifecycleStep Step((string Code, string Caption, string Icon) c, LifecycleState state, Func<string, string?>? stampOf) =>
        new(c.Code, c.Caption, c.Icon, state, state is LifecycleState.Done or LifecycleState.Current ? stampOf?.Invoke(c.Code) : null);
}
