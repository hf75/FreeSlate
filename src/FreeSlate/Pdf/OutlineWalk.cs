namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // One indexed preorder for the reader, checker and static writer. Index 0 is
    // the outline dictionary. Zero in a sibling/child slot means no such entry.
    internal sealed class OutlineNode(Dict source, int parent, int level, bool open, bool visible)
    {
        internal readonly Dict Source = source;
        internal readonly int Parent = parent, Level = level;
        internal readonly bool Open = open, Visible = visible;
        internal int First, Last, Previous, Next;
        internal int Descendants;
    }

    internal List<OutlineNode> OutlineNodes(Dict root, CancellationToken token = default,
        HashSet<Dict>? seen = null, Action<Dict,string,string>? error = null)
    {
        var nodes = new List<OutlineNode> { new(root,0,-1,true,true) };
        var pending = new Stack<(object? Raw,int Parent)>();
        seen ??= [];
        seen.Add(root);
        pending.Push((root.Get("First"),0));
        while (pending.TryPop(out var step))
        {
            token.ThrowIfCancellationRequested();
            var owner = nodes[step.Parent];
            if (Resolve(step.Raw) is not { } target) continue;
            if (error != null && step.Raw is not Reference || target is not Dict { Stream:null } item)
            {
                error?.Invoke(owner.Source,"OutlineReference","Expected an indirect reference to an outline item.");
                continue;
            }
            if (!seen.Add(item))
            {
                error?.Invoke(item,"OutlineCycle","Circular or repeated outline item.");
                continue;
            }
            if (nodes.Count > 250_000) throw new NotSupportedException("PDF outline count limit.");
            int index = nodes.Count;
            var entry = new OutlineNode(item,step.Parent,owner.Level+1,Num(item.Get("Count"))>0,
                owner.Open && owner.Visible) { Previous=owner.Last };
            if (owner.Last != 0) nodes[owner.Last].Next = index;
            else owner.First = index;
            owner.Last = index;
            nodes.Add(entry);
            if (item.Get("Next") is { } next) pending.Push((next,step.Parent));
            if (item.Get("First") is { } first) pending.Push((first,index));
        }
        // Count is the number visible below a node if it were open, including
        // immediate children even when the node itself is currently closed.
        for (int i = nodes.Count-1; i > 0; i--)
        {
            var node = nodes[i];
            nodes[node.Parent].Descendants += 1 + (node.Open ? node.Descendants : 0);
        }
        return nodes;
    }
}
