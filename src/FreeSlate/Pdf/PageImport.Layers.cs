using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    sealed partial class PageImport
    {
        // 8.11. The layers that content of the pages belongs to.
        readonly Dictionary<Dict,Reference> layers = new(ReferenceEqualityComparer.Instance);
        LayerVisibility? initial;

        Reference? Layer(Dict group)
        {
            // Without a list of layers the source shows everything.
            if (origin.Dictionary(from.Catalog.Get("OCProperties")) is not { Stream:null }) return null;
            var id = objects.Add(new Dict());
            layers.Add(group,id);
            var copy = (Dict)Convert(group)!;
            initial ??= source.InitialLayers();
            // A group whose intent nobody asks for in the new place would always be seen.
            if (!initial.IgnoreAll && !initial.Ignored.Contains(group) && !source.LayerIntents(group).Contains("View")) copy["Intent"] = "View";
            objects.Fill(id,copy);
            return id;
        }

        void FillLayers()
        {
            if (within || layers.Count == 0) return;
            var from = origin.Dictionary(origin.Dictionary(this.from.Catalog.Get("OCProperties"))!.Get("D")) ?? new();
            var properties = objects.Own(catalog,"OCProperties",create:true)!.Value;
            // In the order of the source.
            var order = source.layerObjects.Where(layers.ContainsKey).Concat(layers.Keys.Except(source.layerObjects)).Select(g => (Group:g,Id:layers[g])).ToArray();
            Append(properties,"OCGs",order.Select(g => (object?)g.Id));
            var config = objects.Own(properties,"D",create:true)!.Value;
            string start = objects.Name(objects.Dictionary(config)!.Get("BaseState"));
            Append(config,start == "OFF" ? "ON" : "OFF",order.Where(g => initial!.Contains(g.Group) != (start == "OFF")).Select(g => (object?)g.Id));
            var shown = Ordered(origin.Array(from.Get("Order")),0);
            // A heading belongs to a list inside of the list.
            Append(config,"Order",shown is [byte[],_,..] ? [shown.ToArray()] : shown.Where(s => s is not byte[]));
            Append(config,"Locked",Members(from.Get("Locked")));
            Append(config,"RBGroups",origin.Array(from.Get("RBGroups")).Select(g => Members(g).ToArray()).Where(g => g.Length > 1));
            foreach (var raw in origin.Array(from.Get("AS")))
                if (origin.Dictionary(raw) is { Stream:null } rule && Members(rule.Get("OCGs")).ToArray() is { Length:>0 } groups)
                {
                    var copy = (Dict)Convert(ObjectPlan.Copy(rule,"OCGs"))!;
                    copy["OCGs"] = groups;
                    Append(config,"AS",[copy]);
                }
            Drain();

            void Append(Reference owner,string key,IEnumerable<object?> items)
            {
                var more = items.ToArray();
                if (more.Length != 0 || key == "OCGs") objects.Set(owner,key,objects.Array(objects.Dictionary(owner)!.Get(key)).Concat(more).ToArray());
            }
            IEnumerable<object?> Members(object? raw) => origin.Array(raw).Select(Member).Where(r => r != null).Distinct().Select(r => (object?)r!.Value);
        }

        Reference? Member(object? raw) => origin.Dictionary(raw) is { } group && layers.TryGetValue(group,out var id) ? id : null;

        // Table 99. The list a reader shows: layers, and lists of layers that stand below the one before them or have a heading.
        List<object?> Ordered(object?[] items,int depth)
        {
            var result = new List<object?>();
            if (depth > 32) return result;
            Dict? missing = null;
            for (int i = 0; i < items.Length; i++)
            {
                Charge();
                if (origin.Resolve(items[i]) is object?[] below)
                {
                    var rest = Ordered(below,depth+1);
                    if (!rest.Exists(r => r is not byte[])) continue;
                    // The layer above them stays behind. Its name remains as their heading.
                    if (missing != null && rest[0] is not byte[] && origin.Resolve(missing.Get("Name")) is byte[] name) rest.Insert(0,name);
                    result.Add(rest.ToArray());
                    missing = null;
                }
                else if (i == 0 && origin.Resolve(items[i]) is byte[] heading) result.Add(heading);
                else if (Member(items[i]) is { } id)
                {
                    result.Add(id);
                    missing = null;
                }
                else missing = origin.Dictionary(items[i]);
            }
            return result;
        }
    }
}
