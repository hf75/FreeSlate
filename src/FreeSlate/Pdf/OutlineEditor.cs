namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    /// <summary>12.3.3. The bookmarks of a document as a tree that can be changed. Writing it changes only the items
    /// whose place, title or target is another one than before.</summary>
    internal sealed class OutlineEditor
    {
        internal sealed class Item
        {
            // Null for a new bookmark.
            internal Reference? Id;
            // Title, target, colour and style. The links between the items are not part of it.
            internal Dict Values = new();
            internal Item? Parent;
            internal readonly List<Item> Kids = [];
            internal bool Open, Changed;
            // Where it stands in the file, and whether what is below it is shown there.
            internal (Item Parent,int At,bool Open)? Before;
        }

        static readonly string[] Links = ["Parent","First","Last","Prev","Next","Count"];

        readonly PlannedObjects objects;
        readonly Reference catalog;
        readonly List<Reference> removed = [];
        readonly bool existed;
        internal readonly Item Root = new() { Open = true };

        internal OutlineEditor(PlannedObjects objects,Reference catalog,CancellationToken token = default)
        {
            (this.objects,this.catalog) = (objects,catalog);
            if (objects.Dictionary(objects.Dictionary(catalog)!.Get("Outlines")) is not { Stream:null } top) return;
            existed = true;
            if (objects.Dictionary(catalog)!.Get("Outlines") is Reference r) Root.Id = objects.Final(r);
            Root.Values = ObjectPlan.Copy(top,Links);
            var seen = new HashSet<Dict>(ReferenceEqualityComparer.Instance) { top };
            var pending = new Stack<(object? Raw,Item Parent)>();
            pending.Push((top.Get("First"),Root));
            int count = 0;
            while (pending.TryPop(out var step))
            {
                token.ThrowIfCancellationRequested();
                if (objects.Dictionary(step.Raw) is not { Stream:null } d || !seen.Add(d)) continue;
                if (++count > 250_000) throw new NotSupportedException("PDF outline count limit.");
                var item = new Item
                {
                    Id = step.Raw is Reference at ? objects.Final(at) : null, Parent = step.Parent,
                    Values = ObjectPlan.Copy(d,Links), Open = objects.Number(d.Get("Count")) > 0
                };
                item.Before = (step.Parent,step.Parent.Kids.Count,item.Open);
                step.Parent.Kids.Add(item);
                if (d.Get("Next") is { } next) pending.Push((next,step.Parent));
                if (d.Get("First") is { } first) pending.Push((first,item));
            }
        }

        /// <summary>All bookmarks, each before the ones below it.</summary>
        internal IEnumerable<Item> Items
        {
            get
            {
                var pending = new Stack<Item>();
                pending.Push(Root);
                while (pending.TryPop(out var item))
                {
                    if (item != Root) yield return item;
                    for (int i = item.Kids.Count-1; i >= 0; i--) pending.Push(item.Kids[i]);
                }
            }
        }

        internal void Set(Item item,string key,object? value)
        {
            if (value == null) item.Values.Remove(key);
            else item.Values[key] = value;
            item.Changed = true;
        }

        internal void Insert(Item parent,int at,Item item)
        {
            item.Parent = parent;
            parent.Kids.Insert(Math.Clamp(at,0,parent.Kids.Count),item);
        }

        /// <summary>Take a bookmark out with everything below it.</summary>
        internal void Remove(Item item)
        {
            item.Parent!.Kids.Remove(item);
            var pending = new Stack<Item>([item]);
            while (pending.TryPop(out var next))
            {
                if (next.Id is { } id) removed.Add(id);
                foreach (var kid in next.Kids) pending.Push(kid);
            }
        }

        /// <summary>Give the bookmarks another order. The level says below which one an item stands: the last one before it
        /// with a smaller level. All that are not in the list are taken out.</summary>
        internal void Arrange(IReadOnlyList<(Item Item,int Level)> order)
        {
            var all = Items.ToList();
            foreach (var item in all.Prepend(Root)) item.Kids.Clear();
            var path = new Stack<(Item Item,int Level)>([(Root,-1)]);
            var kept = new HashSet<Item>();
            foreach (var (item,level) in order)
            {
                while (path.Peek().Level >= level) path.Pop();
                Insert(path.Peek().Item,int.MaxValue,item);
                path.Push((item,level));
                if (!kept.Add(item)) throw new InvalidOperationException("Expected every bookmark once.");
            }
            foreach (var item in all)
                if (!kept.Contains(item) && item.Id is { } id) removed.Add(id);
        }

        internal void Write()
        {
            var items = Items.ToList();
            if (removed.Count == 0 && items.TrueForAll(i => !i.Changed && i.Before?.Open == i.Open) &&
                items.Prepend(Root).All(i => !i.Kids.Where((kid,at) => kid.Before is not { } before || before.Parent != i || before.At != at).Any())) return;
            foreach (var id in removed) objects.Erase(id);
            if (items.Count == 0)
            {
                if (!existed) return;
                objects.Set(catalog,"Outlines",null);
                // Nobody has to see an empty list on opening the file.
                if (objects.Name(objects.Dictionary(catalog)!.Get("PageMode")) == "UseOutlines") objects.Set(catalog,"PageMode",null);
                return;
            }
            if (Root.Id == null)
            {
                if (!existed) Root.Values["Type"] = "Outlines";
                Root.Id = objects.Add(Root.Values);
                objects.Set(catalog,"Outlines",Root.Id);
            }
            foreach (var item in items) item.Id ??= objects.Add(ObjectPlan.Copy(item.Values));
            // How many bookmarks can be seen below one if it is open.
            var visible = new Dictionary<Item,int>();
            for (int i = items.Count-1; i >= -1; i--)
            {
                var item = i < 0 ? Root : items[i];
                visible[item] = item.Kids.Sum(k => 1+(k.Open ? visible[k] : 0));
            }
            Link(Root,null,null);
            foreach (var item in items.Prepend(Root))
                for (int i = 0; i < item.Kids.Count; i++)
                    Link(item.Kids[i],i == 0 ? null : item.Kids[i-1],i+1 == item.Kids.Count ? null : item.Kids[i+1]);

            void Link(Item item,Item? previous,Item? next)
            {
                var id = item.Id!.Value;
                var d = objects.Dictionary(id)!;
                void Set(string key,object? value)
                {
                    var old = d.Get(key);
                    if (value is Reference r ? old is Reference o && objects.Final(o) == r : value == null ? old == null : objects.Number(old) == (int)value) return;
                    objects.Set(id,key,value);
                }
                if (item.Changed)
                    foreach (var key in d.Keys.Concat(item.Values.Keys).Distinct().Except(Links).ToArray()) objects.Set(id,key,item.Values.Get(key));
                if (item != Root) Set("Parent",item.Parent!.Id);
                Set("First",item.Kids.Count == 0 ? null : item.Kids[0].Id);
                Set("Last",item.Kids.Count == 0 ? null : item.Kids[^1].Id);
                Set("Prev",previous?.Id);
                Set("Next",next?.Id);
                // Table 151. Negative where the bookmarks below are hidden at first. The list as a whole has a count only
                // if some of them are shown (Table 150).
                int count = item == Root && !items.Exists(i => i.Open && i.Kids.Count != 0) ? 0 : visible[item];
                Set("Count",count == 0 ? null : item.Open ? count : -count);
            }
        }
    }
}
