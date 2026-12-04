namespace RetailStore.UI.Components.Shared;

/// <summary>A node of a TreeBrowser (template F): its key, the key of its parent (null = a root), its text and code (in
/// the interface language), its icon, a note shown after it (a balance, a count), and Muted for an inactive node.</summary>
public sealed record TreeNode(string Key, string? ParentKey, string Text, string? Code = null, string? Icon = null,
                              string? Note = null, bool Muted = false);

/// <summary>The tree of a flat list of nodes, and its search (the nodes that match and every parent above them).</summary>
public static class TreeNodes
{
    /// <summary>The children of each key ("" = the roots), in the order of the list; a node whose parent is not in the
    /// list is a root, so no node is ever lost.</summary>
    public static Dictionary<string, List<TreeNode>> Children(IReadOnlyList<TreeNode> nodes)
    {
        var keys = nodes.Select(n => n.Key).ToHashSet();
        var map = new Dictionary<string, List<TreeNode>>();
        foreach (var n in nodes)
        {
            string parent = n.ParentKey is { } p && keys.Contains(p) && p != n.Key ? p : "";
            if (!map.TryGetValue(parent, out var list))
            {
                map[parent] = list = [];
            }
            list.Add(n);
        }
        return map;
    }

    /// <summary>The keys shown by a search: the nodes whose text or code holds it (LookupMatch folding), with their
    /// parents; null = no search (everything).</summary>
    public static HashSet<string>? Matching(IReadOnlyList<TreeNode> nodes, string? text)
    {
        string t = LookupMatch.Fold((text ?? "").Trim());
        if (t.Length == 0)
        {
            return null;
        }
        var byKey = nodes.GroupBy(n => n.Key).ToDictionary(g => g.Key, g => g.First());
        var shown = new HashSet<string>();
        foreach (var n in nodes.Where(n => LookupMatch.Fold(n.Text).Contains(t) || (n.Code ?? "").Contains(t)))
        {
            var cur = n;
            while (cur is not null && shown.Add(cur.Key))
            {
                cur = cur.ParentKey is { } p && byKey.TryGetValue(p, out var parent) ? parent : null;
            }
        }
        return shown;
    }
}
