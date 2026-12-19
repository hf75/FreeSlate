namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Labels and unnamed sublayers have different depth rules. Traverse
    // references iteratively and allow a collection to appear in more than
    // one branch, but never inside itself.
    internal bool WalkLayerOrder(object?[] root, Func<Dict,int,bool> visit,
        Action<byte[],int> label, Action leaveLabel, Action<int> charge)
    {
        Stack<(object?[] Items, int Next, int Depth, bool Label)> pending = [];
        HashSet<object?[]> path = [root];
        charge(root.Length+1);
        pending.Push((root,0,0,false));
        bool valid = true;
        while (pending.TryPop(out var frame))
        {
            if (frame.Next == frame.Items.Length)
            {
                if (frame.Label) leaveLabel();
                path.Remove(frame.Items);
                continue;
            }
            var item = Resolve(frame.Items[frame.Next++]);
            pending.Push(frame);
            if (item == null) continue;
            if (item is Dict group)
            {
                if (!visit(group,frame.Depth)) valid = false;
                continue;
            }
            if (item is not object?[] children || !path.Add(children))
            {
                valid = false;
                continue;
            }
            charge(children.Length+1);
            bool heading = children.Length != 0 && Resolve(children[0]) is byte[];
            if (heading) label((byte[])Resolve(children[0])!,frame.Depth);
            pending.Push((children,heading ? 1 : 0,frame.Depth+1,heading));
        }
        return valid;
    }
}
