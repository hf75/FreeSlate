using System.Xml.Linq;

namespace FreeSlate.Pdf;

// Virtual data nodes preserve hierarchy, occurrence order and shared
// references without mutating the source packet or unrelated records.
// Materialise a path only if that edit is committed to a working copy.
sealed class XfaPending
{
    readonly Dictionary<(XElement,string),List<XObject>> additions = [];
    readonly Dictionary<XObject,(XElement Parent,List<XObject> Siblings,int Index)> pending = [];
    long bytes = 16_777_216;

    internal XObject? Reserve(XElement parent,string key,int index)
    {
        bool attribute = key.StartsWith('@');
        string name = attribute ? key[1..] : key;
        if (!XfaSom.Name(name) || attribute && (index > 0 || name == "xmlns") || index is < 0 or > 100000)
            return null;
        if (!additions.TryGetValue((parent,key),out var list)) additions.Add((parent,key),list = []);
        while (list.Count <= index)
        {
            if ((bytes -= name.Length+32) < 0 || pending.Count >= 100000)
                throw new InvalidDataException("XFA new data limit.");
            XObject next = attribute ? new XAttribute(name,"") : new XElement(name);
            pending.Add(next,(parent,list,list.Count));
            list.Add(next);
        }
        return list[index];
    }

    internal XElement? Parent(XElement node) => pending.TryGetValue(node,out var entry) ? entry.Parent : node.Parent;
    readonly HashSet<XObject> groups = [];
    internal void Group(XObject node) => groups.Add(node);
    internal bool Contains(XObject node) => pending.ContainsKey(node);

    internal XObject Write(Dictionary<XObject,XObject> map,XObject source,int depth = 0)
    {
        if (map.TryGetValue(source,out var destination)) return destination;
        if (depth >= 64 || !pending.TryGetValue(source,out var entry) || Write(map,entry.Parent,depth+1) is not XElement parent)
            throw new InvalidDataException("Incomplete XFA binding.");
        if (parent.Ancestors().Take(65).Count() >= 64) throw new InvalidDataException("XFA data nesting limit.");
        // When an edit addresses the second or later occurrence, preceding
        // empty instances still occupy their positions in the reopened form.
        int first = entry.Index;
        while (first > 0 && !map.ContainsKey(entry.Siblings[first-1])) first--;
        for (int i = first; i <= entry.Index; i++)
        {
            var key = entry.Siblings[i];
            if (key is XElement element)
            {
                if (!parent.HasElements && !string.IsNullOrWhiteSpace(parent.Value))
                    throw new InvalidDataException("Cannot add a group inside a scalar XFA value.");
                var copy = new XElement(element.Name);
                if (i < entry.Index && groups.Contains(key))
                    copy.SetAttributeValue(XName.Get("dataNode","http://www.xfa.org/schema/xfa-data/1.0/"),"dataGroup");
                parent.Add(copy);
                destination = copy;
            }
            else if (key is XAttribute attribute)
            {
                var copy = new XAttribute(attribute.Name,"");
                parent.Add(copy);
                destination = copy;
            }
            else throw new InvalidDataException("Invalid XFA node.");
            map.Add(key,destination);
        }
        return map[source];
    }
}
