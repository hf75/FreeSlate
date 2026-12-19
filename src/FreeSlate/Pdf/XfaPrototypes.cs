using System.Xml.Linq;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

// XFA 3.3 chapter 6. Only the working template receives the effective
// properties. A saved revision retains the prototype declarations verbatim.
sealed class XfaPrototypes(XElement template)
{
    internal sealed class Unavailable { }
    readonly Dictionary<string,XElement?> ids = new(StringComparer.Ordinal);
    readonly HashSet<XElement> active = [];
    long bytes = 32_000_000;
    int count = 250000;
    int searches = 2_000_000;
    internal bool Incomplete { get; private set; }

    internal XElement Resolve()
    {
        bool needs = false;
        foreach (var e in template.DescendantsAndSelf())
        {
            if (Attr(e,"id") is { Length: >0 } id && !ids.TryAdd(id,e)) ids[id] = null;
            needs |= e.Attribute("use") != null || e.Attribute("usehref") != null || e.Name.LocalName == "proto";
        }
        return needs ? Expand(template,null,0) : template;
    }

    internal XElement? Decoration(XElement owner,string reference)
    {
        if (Lookup(owner,reference) is not { } target || target.Name.LocalName != "subform") return null;
        return Expand(target,null,0);
    }

    XElement? Lookup(XElement owner,string reference)
    {
        if (reference.Length > 4096) return null;
        if (reference.StartsWith("#som(",StringComparison.Ordinal) && reference.EndsWith(')'))
            reference = reference[5..^1];
        else if (reference.StartsWith('#')) return ids.GetValueOrDefault(reference[1..]);
        if (!XfaSom.Steps(reference,out var steps)) return null;
        int first = 0;
        XElement? start = owner.Parent;
        if (steps[0].Name is "$template" or "template") { first = 1; start = template; }
        else if (steps[0].Name == "xfa" && steps.Count > 1 && steps[1].Name == "template") { first = 2; start = template; }
        else if (steps[0].Name == "$") { first = 1; start = owner; }
        for (var origin = start; origin != null; origin = first == 0 ? origin.Parent : null)
        {
            XElement? current = origin;
            for (int i = first; i < steps.Count && current != null; i++)
            {
                var step = steps[i];
                if (step.Relative || step.Index == -1) return null;
                int index = step.Index ?? 0;
                var candidates = step.Deep ? current.Descendants() : current.Elements();
                current = null;
                foreach (var child in candidates)
                {
                    if (--searches < 0) throw Limit();
                    bool match = step.Name.StartsWith('#') ? step.Name[1..] == child.Name.LocalName :
                        step.Name == Attr(child,"name") || step.Name == child.Name.LocalName;
                    if (match && index-- == 0) { current = child; break; }
                }
            }
            if (current != null) return current;
        }
        return null;
    }

    static InvalidDataException Limit() => new("XFA prototype expansion limit.");

    void Charge(int units)
    {
        if (--count < 0 || (bytes -= units+32) < 0) throw Limit();
    }

    XElement Expand(XElement node,XElement? inherited,int depth)
    {
        if (depth > 64 || !active.Add(node)) throw Limit();
        Charge(node.Name.LocalName.Length);
        var result = new XElement(node.Name);
        var refUri = Attr(node,"usehref");
        string spec = refUri.Length == 0 ? Attr(node,"use") : refUri;
        if (spec.Length != 0)
        {
            var target = refUri.Length != 0 && !refUri.StartsWith('#') ? null : Lookup(node,spec);
            if (target == null || target.Name != node.Name)
            {
                result.AddAnnotation(new Unavailable());
                Incomplete = true;
            }
            else inherited = Expand(target,inherited,depth+1);
        }
        if (inherited?.Annotation<Unavailable>() != null) result.AddAnnotation(new Unavailable());
        if (inherited != null)
            foreach (var a in inherited.Attributes())
                if (a.Name.LocalName is not ("id" or "name" or "use" or "usehref") && node.Attribute(a.Name) == null)
                {
                    Charge(a.Value.Length);
                    result.Add(new XAttribute(a));
                }
        foreach (var a in node.Attributes())
            if (a.Name.LocalName is not ("use" or "usehref"))
            {
                Charge(a.Value.Length);
                result.Add(new XAttribute(a));
            }

        // Match overrides by element type and ordinal within that type.
        var prior = inherited?.Elements().GroupBy(e => e.Name)
            .ToDictionary(g => g.Key,g => new Queue<XElement>(g));
        bool hasText = false;
        foreach (var item in node.Nodes())
        {
            if (item is XElement sub)
            {
                if (sub.Name.LocalName == "proto") continue;
                XElement? fallback = null;
                prior?.GetValueOrDefault(sub.Name)?.TryDequeue(out fallback);
                result.Add(Expand(sub,fallback,depth+1));
            }
            else if (item is XText value)
            {
                if (node.HasElements && string.IsNullOrWhiteSpace(value.Value)) continue;
                hasText = true;
                Charge(value.Value.Length);
                result.Add(new XText(value.Value));
            }
        }
        if (!hasText && inherited != null && !node.HasElements)
            foreach (var content in inherited.Nodes().OfType<XText>())
            {
                Charge(content.Value.Length);
                result.Add(new XText(content.Value));
            }
        if (prior != null)
            foreach (var child in inherited!.Elements().ToArray())
            {
                var queue = prior[child.Name];
                if (queue.Count == 0 || child != queue.Peek()) continue;
                queue.Dequeue();
                child.Remove();
                foreach (var c in child.DescendantsAndSelf())
                {
                    if (--searches < 0 || depth+c.Ancestors().Take(65).Count() >= 64) throw Limit();
                    c.Attribute("id")?.Remove();
                }
                result.Add(child);
            }
        active.Remove(node);
        return result;
    }
}
