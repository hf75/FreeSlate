using System.Collections.Concurrent;
using System.Runtime.CompilerServices;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 12.7.4.1. Inheritance has no fixed range. Counts and text budgets
    // belong to the consumer. Keep only the next unvisited sibling per level.
    internal void WalkFields<T>(object?[] roots,T initial,Func<object?,Dict?,T,bool,T?> visit) where T:struct
    {
        if (roots.Length==0) return;
        var pending=new Stack<(object?[] Children,int Next,T State)>();
        pending.Push((roots,0,initial));
        while (pending.TryPop(out var branch))
        {
            var (items,i,state)=branch;
            if (i+1<items.Length) pending.Push((items,i+1,state));
            var raw=items[i];
            var node=Dictionary(raw);
            if (visit(raw,node,state,items.Length>1) is { } next &&
                node!=null && Array(node.Get("Kids")) is { Length:>0 } kids)
                pending.Push((kids,0,next));
        }
    }

    // A single, separate widget need not carry Parent. Only infer the
    // missing relationship from an unambiguous single-child field.
    readonly record struct WidgetAncestor(Dict? Owner);
    Dictionary<Dict,Dict?>? implicitWidgetParents;
    internal Dict? FieldParent(Dict node)
    {
        if (node.WidgetOwner!=null) return node.WidgetOwner;
        if (Resolve(node.Get("Parent")) is { } raw) return raw as Dict;
        if (Name(node.Get("Subtype"))!="Widget" || Resolve(node.Get("T"))!=null || Resolve(node.Get("FT"))!=null)
            return null;
        return (implicitWidgetParents ??= LinkedWidgets()).GetValueOrDefault(node);
    }

    Dictionary<Dict,Dict?> LinkedWidgets()
    {
        var links=new Dictionary<Dict,Dict?>();
        var seen=new HashSet<Dict>();
        int budget=2_000_000;
        WalkFields(Array(Dictionary(Catalog.Get("AcroForm"))?.Get("Fields")),
            new WidgetAncestor(null),(_,child,state,several)=>
            {
                if (--budget<0) throw new InvalidDataException("PDF field relationship limit.");
                if (child==null) return null;
                if (!seen.Add(child))
                {
                    if (links.ContainsKey(child)) links[child]=null;
                    return null;
                }
                if (!several && state.Owner!=null && Name(child.Get("Subtype"))=="Widget" &&
                    Resolve(child.Get("Parent"))==null && Resolve(child.Get("FT"))==null && Resolve(child.Get("T"))==null)
                    links[child]=state.Owner;
                return new WidgetAncestor(child);
            });
        return links;
    }

    // I, TI, DS and RV describe a terminal field. A detached representation
    // can find them on its field, but never on a more distant ancestor.
    internal object? TerminalAttribute(Dict node,string key)
    {
        if (Resolve(node.Get(key)) is { } value) return value;
        if (Name(node.Get("Subtype"))=="Widget" && Resolve(node.Get("FT"))==null &&
            Resolve(node.Get("T"))==null && FieldParent(node) is { } field)
            return Resolve(field.Get(key));
        return null;
    }

    // Stored dictionaries are immutable during a document session. An edit
    // creates a new widget dictionary. A weak cache cannot keep old edits alive.
    readonly ConditionalWeakTable<Dict,ConcurrentDictionary<string,object?>> inheritedValues=new();
    internal object? FieldAttribute(Dict node,string key,Action? charge=null)
    {
        if (Resolve(node.Get(key)) is { } value) return value;
        if (inheritedValues.TryGetValue(node,out var known) && known.TryGetValue(key,out var hit)) return hit;
        var path=new HashSet<Dict>();
        object? answer=null;
        for (Dict? d=node;d!=null && path.Add(d);d=FieldParent(d))
        {
            charge?.Invoke();
            if (path.Count>2_000_000) throw new InvalidDataException("PDF field relationship limit.");
            if (inheritedValues.TryGetValue(d,out known) && known.TryGetValue(key,out answer)) break;
            if ((answer=Resolve(d.Get(key)))!=null) break;
        }
        foreach (var d in path) inheritedValues.GetOrCreateValue(d)[key]=answer;
        return answer;
    }

    internal string QualifiedFieldName(Dict node)
    {
        var names=new Stack<string>();
        var seen=new HashSet<Dict>();
        int remaining=65_536;
        for (Dict? d=node;d!=null && seen.Add(d);d=FieldParent(d))
        {
            if (seen.Count>2_000_000) throw new InvalidDataException("PDF field relationship limit.");
            if (Resolve(d.Get("T")) is not byte[] key) continue;
            var part=Text(key);
            if ((remaining-=part.Length+(names.Count>0 ? 1 : 0))<0) throw new InvalidDataException("PDF field name limit.");
            names.Push(part);
        }
        return string.Join('.',names);
    }
}
