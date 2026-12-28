namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    /// <summary>12.7. The interactive form of a document while fields are added to it or taken away.</summary>
    internal sealed partial class FormEditor(PlannedObjects objects,Reference catalog)
    {
        internal sealed class Node(object? raw,Reference? id,Dict? values,Node? parent)
        {
            internal readonly object? Raw = raw;
            internal readonly Reference? Id = id;
            internal readonly Dict? Values = values;
            internal readonly Node? Parent = parent;
            internal readonly List<Node> Kids = [];
            internal bool Gone;
        }

        const int Radio = 1 << 15, PushButton = 1 << 16;

        internal Dict? Form => objects.Dictionary(objects.Dictionary(catalog)!.Get("AcroForm")) is { Stream:null } form ? form : null;

        // The fields and their widgets, each before the ones below it.
        internal List<Node> Load(out List<Node> roots) => Load(objects.Array(Form?.Get("Fields")),out roots);

        internal List<Node> Load(object?[] tops,out List<Node> roots)
        {
            var nodes = new List<Node>();
            roots = [];
            var seen = new HashSet<Dict>(ReferenceEqualityComparer.Instance);
            var pending = new Stack<(object? Raw,Node? Parent)>();
            void Push(object?[] items,Node? parent)
            {
                if (nodes.Count+pending.Count+items.Length > 2_000_000) throw new InvalidDataException("PDF field relationship limit.");
                for (int i = items.Length-1; i >= 0; i--) pending.Push((items[i],parent));
            }
            Push(tops,null);
            while (pending.TryPop(out var step))
            {
                var d = objects.Dictionary(step.Raw);
                var node = new Node(step.Raw,step.Raw is Reference r ? objects.Final(r) : null,d,step.Parent);
                nodes.Add(node);
                (step.Parent?.Kids ?? roots).Add(node);
                if (d != null && seen.Add(d)) Push(objects.Array(d.Get("Kids")),node);
            }
            return nodes;
        }

        internal object? Inherited(Node node,string key)
        {
            for (var at = node; at != null; at = at.Parent)
                if (objects.Resolve(at.Values?.Get(key)) is { } value) return value;
            return null;
        }

        /// <summary>Take widgets out of their fields. A field that loses its last widget goes with it, one that
        /// never had any stays. Returns everything that is gone.</summary>
        internal IReadOnlySet<Reference> RemoveWidgets(IReadOnlySet<Reference> gone)
        {
            if (gone.Count == 0 || Form == null) return gone;
            nodes = Load(out var roots);
            for (int i = nodes.Count-1; i >= 0; i--)
            {
                var node = nodes[i];
                if (node.Kids.Count == 0) node.Gone = node.Id is { } id && gone.Contains(id);
                else if (node.Kids.TrueForAll(k => k.Gone)) node.Gone = true;
                else if (node.Kids.Exists(k => k.Gone) && node.Id != null) Shrink(node);
            }
            var lost = nodes.Where(n => n.Gone && n.Id != null).Select(n => n.Id!.Value).ToHashSet();
            if (lost.Count == 0) return gone;
            var form = objects.Own(catalog,"AcroForm")!.Value;
            if (roots.Exists(r => r.Gone)) objects.Set(form,"Fields",Rest(roots));
            var order = objects.Array(objects.Dictionary(form)!.Get("CO"));
            var kept = order.Where(o => o is not Reference r || !lost.Contains(objects.Final(r))).ToArray();
            if (kept.Length != order.Length) objects.Set(form,"CO",kept.Length == 0 ? null : kept);
            foreach (var id in lost) objects.Erase(id);
            lost.UnionWith(gone);
            return lost;
        }

        List<Node> nodes = [];
        HashSet<string>? lostNames;

        /// <summary>12.7.4.2. Whether the field with this full name went with its widgets.</summary>
        internal bool HasLost(byte[] name)
        {
            if (lostNames == null)
            {
                var names = nodes.Where(n => n.Values?.Get("T") != null).ToLookup(n => n.Gone,n => objects.File.QualifiedFieldName(n.Values!));
                lostNames = names[true].ToHashSet(StringComparer.Ordinal);
                lostNames.ExceptWith(names[false]);
            }
            return lostNames.Contains(objects.File.Text(name));
        }

        static object?[] Rest(List<Node> nodes) => nodes.Where(n => !n.Gone).Select(n => n.Raw).ToArray();

        void Shrink(Node field)
        {
            var id = field.Id!.Value;
            objects.Set(id,"Kids",Rest(field.Kids));
            foreach (var (key,value) in WithoutGone(field)) objects.Set(id,key,value);
        }

        /// <summary>What a button field says otherwise once some of its widgets are gone.</summary>
        internal IEnumerable<(string Key,object? Value)> WithoutGone(Node field)
        {
            if (objects.Name(Inherited(field,"FT")) != "Btn") yield break;
            // 12.7.5.2.3. One export value for each widget, in the same order.
            var values = objects.Array(field.Values!.Get("Opt"));
            if (values.Length == field.Kids.Count) yield return ("Opt",values.Where((_,i) => !field.Kids[i].Gone).ToArray());
            if (((int)(objects.Number(Inherited(field,"Ff")) ?? 0) & PushButton) != 0) yield break;
            // The button that was chosen is gone, or the one that is chosen once the form is reset.
            foreach (string key in new[] { "V","DV" })
                if (objects.Resolve(field.Values.Get(key)) is string state && state != "Off" &&
                    !field.Kids.Exists(k => !k.Gone && objects.Dictionary(objects.Dictionary(k.Values?.Get("AP"))?.Get("N"))?.ContainsKey(state) == true))
                    yield return (key,key == "V" ? "Off" : null);
        }
    }
}
