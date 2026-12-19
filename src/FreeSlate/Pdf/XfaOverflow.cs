using System.Xml.Linq;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

sealed partial class XfaMerge
{
    internal readonly Dictionary<string,XfaInstance> Decorations = new(StringComparer.Ordinal);

    internal void PrepareDecorations(XfaPrototypes prototypes)
    {
        foreach (var e in Root.Source.Descendants().Where(n => n.Name.LocalName is "overflow" or "breakBefore" or "breakAfter" or "break"))
        {
            foreach (var attr in e.Attributes().Where(a => a.Name.LocalName is "leader" or "trailer" or
                "overflowLeader" or "overflowTrailer" or "beforeLeader" or "beforeTrailer" or "afterLeader" or "afterTrailer"))
                foreach (var name in attr.Value.Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries))
                {
                    if (Decorations.ContainsKey(name)) continue;
                    if (prototypes.Decoration(e,name) is { } source)
                        Decorations.Add(name,StaticPart(source,null,record));
                }
        }
    }

    XfaInstance StaticPart(XElement source,XfaInstance? parent,XElement? scope)
    {
        som.Charge(1);
        var bind = Child(source,"bind");
        string path = Attr(bind,"ref"),key = Attr(source,"name");
        XObject? target = null;
        if (path.Length > 0) target = som.Select(scope,path,0).Matches.FirstOrDefault();
        else if (key.Length > 0 && source.Name.LocalName != "draw" && Attr(bind,"match") != "none")
            target = som.Named(scope,key,true).FirstOrDefault();
        bool secret = target != null && Sensitive.Contains(target) || Child(Child(source,"ui"),"passwordEdit") != null;
        var item = new XfaInstance(source,"")
        {
            Target = target, Parent = parent, Private = secret, Locked = true,
            Bound = secret || target == null ? null : values.GetValueOrDefault(target)
        };
        foreach (var child in source.Elements().Where(Item))
            item.Children.Add(StaticPart(child,item,target as XElement ?? scope));
        return item;
    }
}

sealed partial class XfaLayout
{
    // An overflow marker has its own occurrence count, shared by leader
    // and trailer lists on the same subform. Nested declarations can inherit
    // either list independently. Reserve the trailer before breaking a line.
    sealed record Markers(XfaInstance[] Options,Dictionary<XfaInstance,int> Used,double X);
    sealed record Overflow(Markers? Leader,Markers? Trailer,string Target);
    Overflow? activeOverflow;
    readonly Dictionary<(XfaInstance,double),Part> markers = [];

    Markers? MarkerSet(string spec,Markers? inherited,Dictionary<XfaInstance,int> used,double x)
    {
        if (spec.Length == 0) return inherited;
        var options = spec.Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries)
            .Select(name => merge.Decorations.GetValueOrDefault(name)).OfType<XfaInstance>().ToArray();
        return new(options,used,x);
    }

    Part? Marker(Markers? list,bool place)
    {
        if (list == null) return null;
        foreach (var item in list.Options)
        {
            if ((remaining -= 4) < 0) throw Limit();
            int max = Number(Child(item.Source,"occur"),"max",-1);
            int used = list.Used.GetValueOrDefault(item);
            if (max >= 0 && used >= max) continue;
            if (!markers.TryGetValue((item,width),out var part))
                markers[(item,width)] = part = Measure(item,width);
            if (part.H <= 0 || part.H >= height-.001) continue;
            if (place)
            {
                if (cursor+part.H > height+.001) return null;
                list.Used[item] = used+1;
                Charge(item.Source,null);
                Place(part,left+list.X,top+cursor);
                cursor += part.H;
            }
            return part;
        }
        return null;
    }

    double Available => height-(Marker(activeOverflow?.Trailer,false)?.H ?? 0);

    void Spill()
    {
        var scope = activeOverflow;
        Marker(scope?.Trailer,true);
        if (scope != null && targets.GetValueOrDefault(scope.Target) is { } target)
            Advance(new(target.Region < 0 ? "pageArea" : "contentArea",scope.Target,true));
        else NextRegion();
        Marker(scope?.Leader,true);
    }

    void Flow(Part part,double x)
    {
        var before = activeOverflow;
        XElement? split = Child(part.Source,"overflow"), legacy = Child(part.Source,"break");
        if (split != null || legacy != null)
        {
            var properties = split ?? legacy;
            Dictionary<XfaInstance,int> used = [];
            string Read(string key) => Attr(properties,split == null ? "overflow"+char.ToUpperInvariant(key[0])+key[1..] : key);
            string target = Read("target");
            activeOverflow = new(MarkerSet(Read("leader"),before?.Leader,used,x),
                MarkerSet(Read("trailer"),before?.Trailer,used,x),target == "" ? before?.Target ?? "" : target);
        }
        FlowPart(part,x);
        activeOverflow = before;
    }
}
