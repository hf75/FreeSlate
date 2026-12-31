namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    /// <summary>7.3.10. How many objects of the file nothing leads to, neither the catalog nor the trailer. They stay when
    /// a program appends its changes, or forgets what it had written before.</summary>
    internal int CountUnused(CancellationToken token)
    {
        var seen = new HashSet<int>();
        var pending = new Stack<object?>();
        pending.Push(trailer);
        for (int i = 0; pending.TryPop(out var value); i++)
        {
            if ((i & 1023) == 0) token.ThrowIfCancellationRequested();
            switch (value)
            {
                case Reference r:
                    while (seen.Add(r.Id))
                    {
                        var item = Resolve(r);
                        if (aliases.TryGetValue(r.Id,out var next)) { r = next; continue; }
                        if (item is Dict or object?[]) pending.Push(item);
                        break;
                    }
                    break;
                case object?[] items: foreach (var item in items) if (item is Reference or Dict or object?[]) pending.Push(item); break;
                case Dict d: foreach (var item in d.Values) if (item is Reference or Dict or object?[]) pending.Push(item); break;
            }
        }
        // F.3. The first object of a file that is made for the web says where the hints are, which nothing refers to.
        var loose = index.Where(p => p.Value.Offset >= 0 && !seen.Contains(p.Key)).Select(p => (p.Value,Item:Resolve(new Reference(p.Key,p.Value.Generation)))).Where(p => p.Item != null).ToArray();
        var hints = loose.Select(p => p.Item).OfType<Dict>().Where(d => d.ContainsKey("Linearized")).SelectMany(d => Numbers(d.Get("H"))).Select(n => (long)n).ToHashSet();
        return loose.Count(p => p.Item is not Dict d || !d.ContainsKey("Linearized") && Name(d.Get("Type")) is not ("XRef" or "ObjStm") && !(p.Value.Container == 0 && hints.Contains(p.Value.Offset)));
    }
}
