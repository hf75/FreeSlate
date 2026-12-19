using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfLinearizedSession
{
    /// <summary>G.3 and G.6. Locate a page or bead in the page offset table
    /// without following the page tree or fetching intervening pages.</summary>
    public int? PageForObject(int objectNumber)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        int lo=0, hi=groups.Length;
        while (lo<hi)
        {
            int mid=(lo+hi)/2;
            if (groups[mid].Group.FirstObject<=objectNumber) lo=mid+1;
            else hi=mid;
        }
        if (lo==0) return null;
        var hint=groups[lo-1];
        return objectNumber-hint.Group.FirstObject<hint.Group.ObjectCount ? hint.Page : null;
    }

    /// <summary>The first bead of a zero-based catalog thread, if it lies in a page group.</summary>
    public int? FirstBead(int threadIndex, CancellationToken token=default) => Access<int?>(() =>
    {
        var threads=source.Array(source.Catalog.Get("Threads"));
        if ((uint)threadIndex>=threads.Length) return null;
        return source.Dictionary(threads[threadIndex])?.Get("F") is Reference r &&
            PageForObject(r.Id).HasValue ? r.Id : null;
    },token);

    /// <summary>Resolve a binary key in the Dests name tree. No URI action
    /// or external file operation is performed.</summary>
    public int? PageForDestination(byte[] key,CancellationToken token=default)
    {
        ArgumentNullException.ThrowIfNull(key);
        return Access(()=>LocalPage(key),token);
    }

    /// <summary>Resolve a name in the legacy catalog Dests dictionary.</summary>
    public int? PageForDestination(string name,CancellationToken token=default)
    {
        ArgumentNullException.ThrowIfNull(name);
        return Access(()=>LocalPage(name),token);
    }

    int? LocalPage(object? entry)
    {
        object? value=source.Resolve(entry);
        if (value is string name) value=source.Resolve(source.Dictionary(source.Catalog.Get("Dests"))?.Get(name));
        else if (value is byte[] key)
        {
            var tree=source.Dictionary(source.Catalog.Get("Names"))?.Get("Dests");
            bool Outside(Dict d) => source.Array(d.Get("Limits")) is [byte[] min,byte[] max] &&
                (key.AsSpan().SequenceCompareTo(min)<0 || key.AsSpan().SequenceCompareTo(max)>0);
            object? Lookup()
            {
                int remaining=1_000_000;
                foreach (var step in source.LookupNodes(tree,skip:Outside))
                {
                    var names=source.Array(step.Node.Get("Names"));
                    for (int i=0;i+1<names.Length;i+=2)
                    {
                        if (--remaining<0) throw new InvalidDataException("Linearized name tree pair limit.");
                        if (source.Resolve(names[i]) is byte[] k && k.AsSpan().SequenceEqual(key))
                            return source.Resolve(names[i+1]);
                    }
                }
                return null;
            }
            value=Lookup();
        }
        if (value is Dict dict) value=source.Resolve(dict.Get("D"));
        if (value is not object?[] { Length:>=2 } dest || dest[0] is not Reference r) return null;
        return PageForObject(r.Id) is int p && Page(p).Group.FirstObject==r.Id ? p : null;
    }

    void Progress(int number,PdfHintGroup group,Action<PdfLinearProgress> report,CancellationToken token)
    {
        if (source.Dictionary(new Reference(group.FirstObject,0)) is not { } page)
            throw new InvalidDataException("Missing linearized page.");
        List<PdfLinearLink> links=[];
        List<PdfLinearBead> beads=[];
        foreach (var raw in source.Array(page.Get("Annots")))
        {
            token.ThrowIfCancellationRequested();
            if (source.Dictionary(raw) is not { } d || source.Name(d.Get("Subtype"))!="Link" ||
                source.Rectangle(d.Get("Rect")) is not { Length:4 } rect ||
                ((int)source.Num(d.Get("F")) & (1|2|32))!=0 || d.Get("OC")!=null) continue;
            object? destination = d.Get("Dest");
            if (destination == null && source.Dictionary(d.Get("A")) is { } action && source.Name(action.Get("S"))=="GoTo")
                destination=action.Get("D");
            if (LocalPage(destination) is int target) links.Add(new(rect,target));
        }
        foreach (var raw in source.Array(page.Get("B")))
        {
            token.ThrowIfCancellationRequested();
            if (raw is not Reference r || source.Dictionary(r) is not { } bead ||
                source.Rectangle(bead.Get("R")) is not { Length:4 } rect) continue;
            int? next=bead.Get("N") is Reference n ? n.Id : null;
            int? prev=bead.Get("V") is Reference v ? v.Id : null;
            beads.Add(new(r.Id,rect,next,prev,PageForObject(next??0),PageForObject(prev??0)));
        }
        report(new(number,"Interaction",BytesRead,links.AsReadOnly(),beads.AsReadOnly(),null));
        token.ThrowIfCancellationRequested();
        int count=source.Resolve(page.Get("Contents")) switch
        {
            object?[] array => array.Length,
            Dict => 1,
            _ => 0
        };
        // One program can be split inside a text object, graphics state or
        // operand sequence. Replaying a bounded number of prefixes retains
        // those semantics. An incomplete prefix is never the final picture.
        int step=Math.Max(1,(count+7)/8);
        for (int n=0;n<count;)
        {
            token.ThrowIfCancellationRequested();
            n=Math.Min(count,n+step);
            PdfPageResult? drawing;
            var saved=source.Warnings.ToArray();
            try { drawing=PdfDocument.DrawLinearPage(source,group.FirstObject,number,n); }
            catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or OverflowException)
            {
                drawing=null;
            }
            finally
            {
                source.Warnings.Clear();
                source.Warnings.UnionWith(saved);
            }
            if (drawing!=null)
                report(new(number,"Content",BytesRead,links.AsReadOnly(),beads.AsReadOnly(),drawing));
        }
    }
}
