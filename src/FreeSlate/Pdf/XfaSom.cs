using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Pdf;

// SOM references into the data DOM. Filtering predicates that would require
// script evaluation never fall back to a search by the field name.
sealed class XfaSom(XElement? data, XElement? record, Dictionary<XObject,string> values)
{
    internal readonly record struct Step(string Name,int? Index,bool Deep,bool Relative);
    internal readonly record struct Result(IReadOnlyList<XObject> Matches, bool Unsupported = false,
        XElement? MissingParent = null, string? MissingName = null);

    internal readonly XfaPending Pending = new();
    readonly Dictionary<XElement, Dictionary<string, XElement[]>> indices = [];
    readonly Dictionary<XElement, Dictionary<string, XAttribute>> attributes = [];
    readonly Dictionary<(XElement,string,bool),XObject?> global = [];
    int budget = 4_000_000;
    internal void Charge(int visits)
    {
        if ((budget -= visits) < 0) throw new InvalidDataException("XFA binding search limit.");
    }

    internal static string Escape(string name) =>
        name.Replace("\\","\\\\").Replace(".","\\.").Replace("[","\\[").Replace("]","\\]");

    internal static bool Steps(string path,out List<Step> result)
    {
        result = [];
        if (path.Length is 0 or > 4096) return false;
        int at = 0;
        while (at < path.Length)
        {
            if (result.Count >= 64) return false;
            var word = new StringBuilder();
            bool deep = false;
            if (path[at] == '.') { at++; deep = true; }
            while (at < path.Length && path[at] is not ('.' or '['))
            {
                if (path[at] == '\\')
                {
                    if (++at == path.Length || path[at] is not ('.' or '\\' or '[' or ']')) return false;
                }
                else if (path[at] is ']' or '(' or ')' or '{' or '}' or '/' or '\0') return false;
                word.Append(path[at++]);
            }
            if (word.Length == 0) return false;
            int? index = null;
            bool relative = false;
            if (at < path.Length && path[at] == '[')
            {
                int end = path.IndexOf(']',++at);
                if (end <= at) return false;
                var text = path.AsSpan(at,end-at);
                if (text.SequenceEqual("*")) index = -1;
                else
                {
                    relative = text[0] is '+' or '-';
                    if (!int.TryParse(text,NumberStyles.AllowLeadingSign,CultureInfo.InvariantCulture,out int n) ||
                        n is < -1000000 or > 1000000) return false;
                    index = n;
                }
                at = end+1;
            }
            result.Add(new(word.ToString(),index,deep,relative));
            if (at < path.Length && (path[at++] != '.' || at == path.Length)) return false;
        }
        return true;
    }

    internal static string Normalize(string name,bool skipUnnamed = false)
    {
        if (!Steps(name,out var steps)) return name;
        return string.Join('.',steps.Where(s => !skipUnnamed || s.Name is not ("#subform" or "#subformSet" or "#area"))
            .Select(s => Escape(s.Name)+(s.Index is null or 0 ? "" : "["+s.Index.Value.ToString(CultureInfo.InvariantCulture)+"]")));
    }

    internal static bool Name(string name)
    {
        try { return XmlConvert.VerifyNCName(name) == name; }
        catch (XmlException) { return false; }
    }

    internal XElement? RecordOf(XElement? scope)
    {
        if (scope == data || scope == null || record == data && !Pending.Contains(scope)) return record;
        while (Pending.Parent(scope) is { } parent && parent != data) scope = parent;
        return scope;
    }

    internal XObject[] Named(XElement? scope,string name,bool allowAttribute)
    {
        if (scope == null || name.Length == 0) return [];
        Charge(1);
        if (!name.StartsWith('@'))
        {
            if (!indices.TryGetValue(scope,out var children))
            {
                indices[scope] = children = scope.Elements().GroupBy(e => e.Name.LocalName)
                    .ToDictionary(g => g.Key,g => g.ToArray(),StringComparer.Ordinal);
            }
            if (children.TryGetValue(name,out var matches)) return matches;
        }
        if (!allowAttribute) return [];
        if (!attributes.TryGetValue(scope,out var fields))
            attributes[scope] = fields = scope.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.Namespace == XNamespace.None)
                .ToDictionary(a => a.Name.LocalName,StringComparer.Ordinal);
        return fields.TryGetValue(name.TrimStart('@'),out var field) ? [field] : [];
    }

    internal bool IsScalar(XObject item) => item is XAttribute || values.ContainsKey(item) ||
        item is XElement e && !e.HasElements && !e.Attributes().Any(a => a.Name.LocalName == "dataNode" && a.Value == "dataGroup");

    internal Result Global(XElement? scope,string name,bool group)
    {
        var root = RecordOf(scope);
        if (root == null) return new([]);
        if (!global.TryGetValue((root,name,group),out var found))
        {
            foreach (var node in root.DescendantsAndSelf())
            {
                Charge(1);
                var named = Named(node,name,!group);
                if (named.Length == 0) continue;
                Charge(named.Length);
                found = named.FirstOrDefault(e => IsScalar(e) != group);
                if (found != null) break;
            }
            global[(root,name,group)] = found;
        }
        return found == null ? new([],false,root,name) : new([found]);
    }

    internal Result Select(XElement? scope,string path,int occurrence)
    {
        if (!Steps(path,out var steps)) return new([],true);
        int start = 1;
        switch (steps[0].Name)
        {
            case "$record": scope = RecordOf(scope); break;
            case "$data": scope = data; break;
            case "!": case "$datasets":
                if (steps.Count >= 2 && steps[1].Name == "data") { scope = data; start = 2; }
                else scope = data?.Parent;
                break;
            case "xfa" when steps.Count >= 3 && steps[1].Name == "datasets" && steps[2].Name == "data":
                scope = data; start = 3; break;
            case "$": break;
            default:
                if (steps[0].Name.StartsWith('$') || steps[0].Name == "xfa") return new([],true);
                start = 0;
                break;
        }
        List<XObject> current = scope == null ? [] : [scope];
        XElement? parent = null;
        string? leaf = null;
        for (int i = start; i < steps.Count; i++)
        {
            var step = steps[i];
            bool last = i+1 == steps.Count;
            var key = step.Name;
            bool special = key is "*" or "#dataGroup" or "#dataValue";
            if (!special && !Name(key.TrimStart('@'))) return new([],true);
            var result = new List<XObject>();
            foreach (var item in current.OfType<XElement>())
            {
                Charge(1);
                IReadOnlyList<XObject> nodes;
                if (step.Deep || special)
                {
                    List<XObject> candidates = [];
                    foreach (var child in step.Deep ? item.Descendants() : item.Elements())
                    {
                        Charge(1);
                        if (key == "*" || key == child.Name.LocalName || key == "#dataGroup" && !IsScalar(child) ||
                            key == "#dataValue" && IsScalar(child)) candidates.Add(child);
                    }
                    nodes = candidates;
                }
                else nodes = Named(item,key,last);
                int? position = step.Index;
                if (step.Relative)
                {
                    position += occurrence;
                    if (position < 0) continue;
                }
                if (nodes.Count == 0 && current.Count == 1 && !step.Deep && !special && position is null or 0 or -1)
                {
                    if (last) (parent,leaf) = (item,key);
                    else if (!key.StartsWith('@') && Pending.Reserve(item,key,0) is XElement child) result.Add(child);
                }
                if (position is null && last || position == -1)
                {
                    Charge(nodes.Count);
                    result.AddRange(nodes);
                }
                else if (position.GetValueOrDefault() < nodes.Count)
                    result.Add(nodes[position.GetValueOrDefault()]);
            }
            if (result.Count > 100000) throw new InvalidDataException("XFA matching limit.");
            current = result;
        }
        return new(current,false,parent,leaf);
    }
}
