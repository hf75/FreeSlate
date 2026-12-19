namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal readonly record struct LookupStep(object? Raw, Dict Node, int? Owner, bool Root, bool Leaving);
    readonly record struct LookupCursor(LookupStep Step,object?[] Children,int Index);

    // In-order walks over stored children, with optional postorder visits
    // for Limits. Keep one position per ancestor even for broad trees, and
    // never chase Limits to decide whether validation reaches a subtree.
    internal IEnumerable<LookupStep> LookupNodes(object? root,
        Action<object?,int?>? invalid=null,bool leave=false,bool indirect=false,
        Func<Dict,bool>? skip=null,CancellationToken token=default)
    {
        if (root==null) yield break;
        var seen=new HashSet<Dict>();
        var path=new Stack<LookupCursor>();
        object? raw=root;
        int? parent=null;
        int remaining=1_000_000;
        for (;;)
        {
            token.ThrowIfCancellationRequested();
            if (--remaining<0) throw new InvalidDataException("PDF lookup tree visit limit.");
            if (indirect && path.Count!=0 && raw is not Reference ||
                Dictionary(raw) is not { Stream:null } node || !seen.Add(node))
                invalid?.Invoke(raw,parent);
            else
            {
                if (seen.Count>250_000) throw new InvalidDataException("PDF lookup tree node limit.");
                if (skip?.Invoke(node)!=true)
                {
                    var current=new LookupStep(raw,node,node.Number ?? parent,path.Count==0,false);
                    yield return current;
                    path.Push(new(current,Array(node.Get("Kids")),0));
                }
            }

            while (true)
            {
                if (!path.TryPop(out var cursor)) yield break;
                if (cursor.Index<cursor.Children.Length)
                {
                    path.Push(cursor with { Index=cursor.Index+1 });
                    raw=cursor.Children[cursor.Index];
                    parent=cursor.Step.Owner;
                    break;
                }
                if (leave) yield return cursor.Step with { Leaving=true };
            }
        }
    }
}
