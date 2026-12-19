using System.Xml.Linq;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

sealed record XfaChoiceSet(string[] Labels,string[] Exports);

sealed partial class XfaMerge
{
    readonly Dictionary<XfaInstance,List<(XObject Label,XObject Value)>> boundLists = [];

    // XFA 3.3, 4.71. The item set is relative to the field's own data
    // binding. A connection is never opened, even when its URI is local.
    void ReadBoundLists()
    {
        int count = 0;
        foreach (var f in fields)
        {
            if (f.Kind != "choiceList" || f.Private || Child(f.Source,"bindItems") is not { } link) continue;
            string reference = Attr(link,"ref"), value = Attr(link,"valueRef"), label = Attr(link,"labelRef");
            if (Attr(link,"connection") != "" || value == "" || !XfaSom.Steps(reference,out var steps) || steps.Any(s => s.Deep))
            {
                f.Unresolved = true;
                continue;
            }
            var selection = som.Select(f.Target as XElement ?? f.Target?.Parent,reference,f.Index);
            if (selection.Unsupported) { f.Unresolved = true; continue; }
            var pairs = new List<(XObject,XObject)>();
            foreach (var node in selection.Matches.OfType<XElement>())
            {
                if (++count > 100000) throw Limit();
                XObject? Resolve(string key)
                {
                    if (key == "$") return node;
                    var found = som.Select(node,key,0);
                    if (found.Unsupported) f.Unresolved = true;
                    return found.Matches.Count == 1 ? found.Matches[0] : null;
                }
                var v = Resolve(value);
                var l = label == "" ? v : Resolve(label);
                if (v == null || l == null || !values.ContainsKey(v) || !values.ContainsKey(l) ||
                    Sensitive.Contains(v) || Sensitive.Contains(l)) continue;
                pairs.Add((l,v));
            }
            if (!f.Unresolved) boundLists.Add(f,pairs);
        }
        RefreshBoundLists([]);
    }

    internal void RefreshBoundLists(Dictionary<XfaInstance,string> edits)
    {
        if (boundLists.Count == 0) return;
        var latest = new Dictionary<XObject,string>();
        foreach (var change in edits)
            if (change.Key.Target != null && !change.Key.Private) latest[change.Key.Target] = change.Value;
        string Read(XObject item) => latest.TryGetValue(item,out var text) ? text : values[item];
        var updated = new List<(XfaInstance Target,XfaChoiceSet Set)>();
        long remaining = 16_777_216;
        foreach (var (f,items) in boundLists)
        {
            string[] labels = new string[items.Count],exports = new string[items.Count];
            for (int i = 0; i < items.Count; i++)
            {
                labels[i] = Read(items[i].Label);
                exports[i] = Read(items[i].Value);
                if ((remaining -= labels[i].Length+exports[i].Length) < 0) throw Limit();
            }
            updated.Add((f,new(labels,exports)));
        }
        foreach (var (f,set) in updated) f.Choices = set;
    }
}
