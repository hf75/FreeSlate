using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // Action sequences, selectors and clip sections are separate graphs.
    // Keep siblings in source order without copying a large /Next or /R
    // array to the stack. A repeated action or asset is inventoried once.
    static IEnumerable<Dict> ActionSequence(PdfFile file, object? start, HashSet<Dict> seen, Action count)
    {
        if (start == null) yield break;
        var pending = new Stack<(object?[] Values, int Index)>();
        pending.Push(([start],0));
        while (pending.TryPop(out var frame))
        {
            count();
            var value = frame.Values[frame.Index];
            if (frame.Index + 1 < frame.Values.Length)
                pending.Push((frame.Values,frame.Index + 1));
            if (file.Dictionary(value) is not { Stream:null } node || !seen.Add(node)) continue;
            yield return node;
            if (file.Resolve(node.Get("Next")) is object?[] links)
            {
                if (links.Length != 0) pending.Push((links,0));
            }
            else if (node.Get("Next") is { } next) pending.Push(([next],0));
        }
    }

    static IEnumerable<Dict> RenditionObjects(PdfFile file, object? start, HashSet<Dict> seen, Action count)
    {
        var pending = new Stack<(object?[] Values, int Index)>();
        pending.Push(([start],0));
        while (pending.TryPop(out var frame))
        {
            if (frame.Index + 1 < frame.Values.Length)
                pending.Push((frame.Values,frame.Index + 1));
            object? value = frame.Values[frame.Index];
            while (value != null)
            {
                count();
                if (file.Dictionary(value) is not { Stream:null } entry || !seen.Add(entry)) break;
                yield return entry;
                string kind = file.Name(entry.Get("S"));
                if (kind == "SR" && file.Array(entry.Get("R")) is { Length:>0 } choices)
                    pending.Push((choices,0));
                value = kind switch { "MR" => entry.Get("C"), "MCS" => entry.Get("D"), _ => null };
            }
        }
    }
}
