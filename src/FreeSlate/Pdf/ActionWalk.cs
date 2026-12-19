namespace FreeSlate.Pdf;

/// <summary>12.6.2. A Next array belongs to one parent. Keep its cursor
/// on the heap until the current branch finishes. Only the ancestors are
/// active, so a shared target can occur in two independent branches.</summary>
static class ActionWalk
{
    internal static void Run(PdfFile file,object? root,Func<Dict,int,bool> visit,Action charge,
        Action? leave=null,Action<Dict>? cycle=null,Action? invalid=null,Func<bool>? stop=null)
    {
        if (root==null) return;
        var active=new HashSet<Dict>();
        var pending=new Stack<(Dict? Owner,object?[] Items,int Index)>();
        pending.Push((null,[root],0));
        while (pending.TryPop(out var frame))
        {
            if (stop?.Invoke()==true) break;
            if (frame.Index==frame.Items.Length)
            {
                if (frame.Owner!=null)
                {
                    active.Remove(frame.Owner);
                    leave?.Invoke();
                }
                continue;
            }
            charge();
            object? raw=frame.Items[frame.Index];
            pending.Push((frame.Owner,frame.Items,frame.Index+1));
            if (file.Dictionary(raw) is not { Stream:null } item)
            {
                invalid?.Invoke();
                continue;
            }
            if (!active.Add(item))
            {
                cycle?.Invoke(item);
                continue;
            }
            if (visit(item,active.Count-1) && file.Resolve(item.Get("Next")) is { } next)
                pending.Push((item,next as object?[] ?? [next],0));
            else
            {
                active.Remove(item);
                leave?.Invoke();
            }
        }
    }
}