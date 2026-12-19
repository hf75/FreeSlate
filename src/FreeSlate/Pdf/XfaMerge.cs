using System.Globalization;
using System.Xml.Linq;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

// One instance per occurrence in the form DOM. Never attach the working
// values or the expanded template to the original packet bytes.
sealed class XfaInstance(XElement source,string path)
{
    internal XElement Source => source;
    internal string Path => path;
    internal readonly List<XfaInstance> Children = [];
    internal XfaInstance? Parent;
    internal XObject? Target;
    internal string? Bound;
    internal int Index;
    internal XfaChoiceSet? Choices;
    internal bool Unresolved, Private, Omitted, Locked;
    internal bool IsField => source.Name.LocalName == "field";
    internal bool IsExclusive => source.Name.LocalName == "exclGroup";
    internal XElement? Control => Child(source,"ui")?.Elements().FirstOrDefault(e => e.Name.LocalName is not ("picture" or "extras"));
    internal string Kind => IsExclusive ? "exclGroup" : Control?.Name.LocalName ?? "textEdit";
    // Opening scripts affect a single occurrence, never the source XML shared
    // by sibling instances or the bytes used by later dataset revisions.
    internal string? DisplayPresence;
    internal HashSet<XElement>? EnabledBreaks;
    internal string Presence => DisplayPresence ?? (Attr(Source,"presence") is { Length: >0 } value ? value : "visible");
    internal bool DisplayHidden => Presence is "hidden" or "inactive";
    internal bool DisplayVisible => !DisplayHidden && Presence != "invisible";
    internal bool Multi => Kind == "choiceList" && Attr(Control,"open") == "multiSelect";
    internal bool HasActions => source.Elements().Any(x => x.Name.LocalName is "event" or "calculate" or "validate" &&
        x.Descendants().Any(a => a.Name.LocalName is "script" or "submit" or "execute" or "signData"));
    internal string? Initial => Private ? null : Bound ?? Value(source)?.Value;
    internal bool Writable => !Private && !Locked && !Omitted && !Unresolved &&
        Kind is "textEdit" or "numericEdit" or "dateTimeEdit" or "checkButton" or "choiceList" or "exclGroup" or "barcode" &&
        Target != null;
}

// Materialise the bounded, non-scripted portion of the XFA merge. Layout,
// shadow PDF fields and data updates all use the same object identities.
sealed partial class XfaMerge
{
    internal XfaInstance Root { get; }
    internal XElement? Data { get; }
    internal IReadOnlyList<XfaInstance> Fields => fields;
    internal readonly Dictionary<XElement,XfaInstance> Masters = [];
    internal readonly Dictionary<XObject,List<XfaInstance>> Links = [];
    internal XfaPending Pending => som.Pending;
    internal readonly HashSet<XObject> Sensitive = [];
    readonly List<XfaInstance> fields = [];
    readonly List<XfaInstance> boundItems = [];
    readonly Dictionary<string,XfaInstance?> exact = new(StringComparer.Ordinal), shortNames = new(StringComparer.Ordinal);
    readonly Dictionary<XObject,string> values;
    readonly XfaSom som;
    readonly XElement? record;
    readonly HashSet<XObject> used = [];
    readonly Dictionary<(XElement,string,bool),int> cursors = [];
    readonly bool consume;
    long remaining = 32_000_000;
    int count;

    internal XfaMerge(XElement template,XElement? data,Dictionary<XObject,string> values)
    {
        Data = data;
        this.values = values;
        record = data?.Elements().FirstOrDefault();
        if (record == null || !record.HasElements && !record.HasAttributes && values.ContainsKey(record) &&
            record.Name.LocalName != Attr(Child(template,"subform"),"name")) record = data;
        som = new(data,record,values);
        consume = Attr(Child(template,"subform"),"mergeMode") != "matchTemplate";
        Root = new(template,"");
        Expand(Root,record);
        int page = 0;
        foreach (var master in template.Descendants().Where(e => e.Name.LocalName == "pageArea" && e.Parent?.Name.LocalName == "pageSet"))
        {
            var item = new XfaInstance(master,Segment(master,page++));
            Masters.Add(master,item);
            Expand(item,record);
        }
        foreach (var field in fields)
        {
            var key = XfaSom.Normalize(field.Path);
            if (!exact.TryAdd(key,field)) exact[key] = null;
            var alias = XfaSom.Normalize(field.Path,true);
            if (!shortNames.TryAdd(alias,field)) shortNames[alias] = null;
            if (field.Target is { } target)
            {
                if (!Links.TryGetValue(target,out var group)) Links.Add(target,group = []);
                group.Add(field);
            }
        }
        // Resolve privacy against node identity after SOM evaluation. A
        // wildcard, an alias or a draw may have no name in common with the
        // password field. A group can also be reused as a multi-value list.
        foreach (var field in boundItems)
            if (field.Private && field.Target is { } target && Sensitive.Add(target) && target is XElement folder)
                foreach (var child in folder.DescendantsAndSelf())
                {
                    som.Charge(1);
                    Sensitive.Add(child);
                    foreach (var a in child.Attributes()) Sensitive.Add(a);
                }
        foreach (var field in boundItems)
            if (field.Target is { } target && (Sensitive.Contains(target) ||
                field.Multi && target is XElement list && list.Elements().Any(Sensitive.Contains)))
            {
                field.Private = true;
                field.Bound = null;
            }
        ReadBoundLists();
    }

    internal XfaInstance? Find(string name)
    {
        var key = XfaSom.Normalize(name);
        return exact.TryGetValue(key,out var entry) ? entry : shortNames.GetValueOrDefault(XfaSom.Normalize(name,true));
    }

    static string Segment(XElement node,int index)
    {
        var key = Attr(node,"name");
        if (key.Length > 4096) throw Limit();
        return (key.Length == 0 ? "#"+node.Name.LocalName : XfaSom.Escape(key)) +
            "["+index.ToString(CultureInfo.InvariantCulture)+"]";
    }

    static InvalidDataException Limit() => new("XFA merge limit.");

    XfaSom.Result Named(XElement? scope,string key,bool group,int maximum,bool repeated,
        Dictionary<(XElement,string,bool),int> offsets)
    {
        var root = som.RecordOf(scope);
        var parent = scope;
        while (parent != null)
        {
            var matches = som.Named(parent,key,!group);
            var position = (parent,key,group);
            int i = offsets.GetValueOrDefault(position);
            List<XObject> chosen = [];
            while (i < matches.Length && chosen.Count < maximum)
            {
                som.Charge(1);
                var value = matches[i++];
                if (consume && used.Contains(value)) continue;
                if (group && value is not XElement || !group && !repeated && !som.IsScalar(value)) continue;
                if (consume) used.Add(value);
                chosen.Add(value);
            }
            offsets[position] = i;
            if (chosen.Count > 0) return new(chosen);
            if (!consume || parent == root || parent == Data) break;
            parent = Pending.Parent(parent);
        }
        return new([],false,scope,key);
    }

    static bool Item(XElement node) => node.Name.LocalName is "field" or "draw" or "subform" or "subformSet" or "exclGroup" or "area";

    void Expand(XfaInstance parent,XElement? scope)
    {
        var counters = new Dictionary<string,int>(StringComparer.Ordinal);
        Dictionary<(XElement,string,bool),int> offsets = consume ? cursors : [];
        foreach (var node in OrderedItems(parent,scope))
        {
            var bind = Child(node,"bind");
            var occur = Child(node,"occur");
            var key = Attr(node,"name");
            var kind = node.Name.LocalName;
            bool group = kind == "subform";
            bool multiple = Attr(Child(Child(node,"ui"),"choiceList"),"open") == "multiSelect";
            int min = Math.Max(0,Number(occur,"min",1));
            int max = Number(occur,"max",Math.Max(1,min));
            if (max == -1) max = 100000;
            if (min > 100000) throw Limit();
            if (max < 0 || max < min) throw new InvalidDataException("Inconsistent XFA occurrence bounds.");
            var path = Attr(bind,"ref");
            var match = Attr(bind,"match");
            bool once = match is "" or "once" && path == "";
            XfaSom.Result result;
            if (parent.IsExclusive || match == "none" || kind is "subformSet" or "area" || kind == "draw" && path.Length == 0)
                result = new([]);
            else if (match == "dataRef" || path.Length != 0)
                result = som.Select(scope,path,parent.Index);
            else if (key.Length == 0) result = new([]);
            else if (match == "global") result = som.Global(scope,key,group);
            else if (once) result = Named(parent == Root && group ? Data : scope,key,group,max,multiple,offsets);
            else result = new([],true);

            int available = result.Matches.Count;
            int total = Math.Min(max,Math.Max(min,available == 0 ? Number(occur,"initial",min) : available));
            string counter = key.Length == 0 ? "#"+kind : key;
            for (int i = 0; i < total; i++)
            {
                int index = counters.GetValueOrDefault(counter);
                counters[counter] = index+1;
                string prefix = parent.Path.Length == 0 ? "" : parent.Path+".";
                string name = prefix+Segment(node,index);
                var target = i < available ? result.Matches[i] : null;
                if (target == null && (kind is "field" or "subform" or "exclGroup") && !parent.IsExclusive &&
                    !(parent == Root && group && record != Data && record != null))
                {
                    if (result.MissingParent is { } folder && result.MissingName is { } leaf)
                        target = Pending.Reserve(folder,leaf,match == "global" ? 0 : once ? index : i);
                    else if (once && available > 0 && scope != null && key.Length != 0 && result.Matches[0] is XElement first)
                        target = Pending.Reserve(first.Parent ?? scope,key,i-available);
                }
                string? value = target == null ? null : values.GetValueOrDefault(target);
                bool secret = Child(Child(node,"ui"),"passwordEdit") != null;
                if (multiple && target is XElement list && list.HasElements && value == null)
                {
                    var children = list.Elements().ToArray();
                    som.Charge(children.Length);
                    if (children.All(values.ContainsKey)) value = string.Join('\n',children.Select(c => values[c]));
                    else secret = true;
                }
                else if (target != null && !Pending.Contains(target) && !group && som.IsScalar(target) && value == null) secret = true;
                if (name.Length > 4096 || ++count > 100000 ||
                    (remaining -= name.Length+(value?.Length ?? 0)+32) < 0) throw Limit();
                var item = new XfaInstance(node,name)
                {
                    Parent = parent, Target = target, Bound = secret ? null : value,
                    Index = index, Private = secret, Omitted = parent.Omitted || !Visible(node),
                    Locked = parent.Locked || Attr(node,"access") is "readOnly" or "protected" or "nonInteractive",
                    Unresolved = parent.Unresolved || result.Unsupported || node.Annotation<XfaPrototypes.Unavailable>() != null
                };
                if (target != null && group) Pending.Group(target);
                if (target != null) boundItems.Add(item);
                parent.Children.Add(item);
                if (item.IsExclusive || item.IsField && !parent.IsExclusive) fields.Add(item);
                if (kind is "subform" or "subformSet" or "area" or "exclGroup")
                    Expand(item,group ? target as XElement ?? scope : scope);
            }
        }
    }
}
