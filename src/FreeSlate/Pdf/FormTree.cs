namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    /// <summary>12.7.4. The fields of a document as a tree that can be changed: fields and groups of them, which have
    /// names, and below a field its boxes on the pages. A field with a single box is usually one object with it. Writing
    /// the tree changes only the lists that have other members than before.</summary>
    internal sealed class FormTree
    {
        internal sealed class Item
        {
            internal Reference Id;
            internal Item? Parent;
            internal readonly List<Item> Kids = [];
            // The full name of a field or a group. A box has none.
            internal string? Name;
            internal bool Changed, Moved;
        }

        // What a field says itself and not its box, once they are two objects.
        static readonly string[] Entries = ["FT","T","TU","TM","Ff","V","DV","RV","DS","Opt","MaxLen","I","TI","Lock","SV"];
        // Table 220, 226 and 228. What a field takes from the groups above it.
        static readonly string[] Passed = ["FT","Ff","V","DV","DA","Q","DR","Opt","MaxLen"];
        internal static readonly string[] Events = ["K","F","V","C"];

        readonly PlannedObjects objects;
        readonly Reference catalog;
        readonly Item root = new();
        readonly Dictionary<Reference,Item> items = [];
        readonly Dictionary<string,List<Item>> names = new(StringComparer.Ordinal);

        /// <summary>The form of the document as it is now.</summary>
        internal Dict Form => objects.Dictionary(objects.Dictionary(catalog)!.Get("AcroForm")) is { Stream:null } form ? form : new();

        /// <summary>Change an entry of the form. A document without one gets it.</summary>
        internal void Set(string key,object? value)
        {
            if (missing)
            {
                missing = false;
                // 12.7.3. What programs write with where a field does not say it. The form is made for the font.
                Set("DA",DefaultFonts.Appearance(DefaultFonts.Ensure(objects,catalog,"Helv","Helvetica"),0,0));
            }
            objects.Set(objects.Own(catalog,"AcroForm")!.Value,key,value);
        }

        bool missing;

        internal FormTree(PlannedObjects objects,Reference catalog)
        {
            (this.objects,this.catalog) = (objects,catalog);
            missing = objects.Dictionary(objects.Dictionary(catalog)!.Get("AcroForm")) is not { Stream:null };
            var known = new Dictionary<FormEditor.Node,Item>();
            foreach (var node in new FormEditor(objects,catalog).Load(out _))
            {
                if (node.Values is not { Stream:null } d) continue;
                var parent = node.Parent == null ? root : known.GetValueOrDefault(node.Parent);
                if (parent == null) continue;
                var item = new Item { Id = node.Id ?? objects.Add(ObjectPlan.Copy(d)),Parent = parent };
                parent.Changed |= node.Id == null;
                item.Moved = node.Id == null;
                known[node] = item;
                parent.Kids.Add(item);
                items.TryAdd(item.Id,item);
                // What has neither a name nor a type is a box of the field above it.
                bool box = parent != root && objects.Resolve(d.Get("T")) == null && objects.Resolve(d.Get("FT")) == null && node.Kids.Count == 0;
                if (!box) Call(item,Joined(parent.Name,objects.Resolve(d.Get("T")) is byte[] part ? objects.File.Text(part) : null));
            }
        }

        static string Joined(string? group,string? part) => string.IsNullOrEmpty(group) ? part ?? "" : part == null ? group : group+"."+part;

        void Call(Item item,string name)
        {
            item.Name = name;
            if (!names.TryGetValue(name,out var list)) names[name] = list = [];
            list.Add(item);
        }

        void Forget(Item item)
        {
            if (item.Name == null || !names.TryGetValue(item.Name,out var list)) return;
            list.Remove(item);
            if (list.Count == 0) names.Remove(item.Name);
        }

        static bool Group(Item item) => item.Kids.Exists(k => k.Name != null);

        internal bool Has(string name) => names.ContainsKey(name);

        /// <summary>All fields with this name. There can be several objects for one field.</summary>
        internal IReadOnlyList<Item> Fields(string name)
        {
            if (!names.TryGetValue(name,out var found)) return [];
            var fields = found.Where(i => !Group(i)).ToArray();
            return fields.Length != 0 ? fields : throw new ArgumentException("There is a group of fields with the name "+name+".");
        }

        /// <summary>The boxes of a field or of all fields of a group, and the fields that have none.</summary>
        internal IEnumerable<Reference> Leaves(string name) => names[name].SelectMany(All).Where(i => i.Kids.Count == 0).Select(i => i.Id);

        /// <summary>The boxes of a field.</summary>
        internal static IReadOnlyList<Item> Boxes(Item field) => field.Kids.Count == 0 ? [field] : field.Kids;

        internal Item? Find(Reference id) => items.GetValueOrDefault(objects.Final(id));

        /// <summary>What a field or a group above it says.</summary>
        internal object? Inherited(Item item,string key)
        {
            for (var at = item; at != null && at != root; at = at.Parent!)
                if (objects.Resolve(objects.Dictionary(at.Id)!.Get(key)) is { } value) return value;
            return null;
        }

        /// <summary>Let a field say something else than before, or nothing. What the groups above it say is given to their
        /// other fields first.</summary>
        internal void Say(Item field,string key,object? value)
        {
            var above = new Stack<Item>();
            for (var at = field.Parent!; at != root; at = at.Parent!) above.Push(at);
            foreach (var group in above)
            {
                if (value != null || objects.Dictionary(group.Id)!.Get(key) is not { } common) continue;
                foreach (var kid in group.Kids)
                    if (kid.Name != null && objects.Dictionary(kid.Id)!.Get(key) == null) objects.Set(kid.Id,key,common);
                objects.Set(group.Id,key,null);
            }
            if (value != null || objects.Dictionary(field.Id)!.ContainsKey(key)) objects.Set(field.Id,key,value);
        }

        /// <summary>Put a field where its name says. Groups that do not exist yet are made.</summary>
        internal Item Add(string name,Reference id)
        {
            var item = new Item { Id = id };
            items[id] = item;
            Put(item,name);
            return item;
        }

        internal Item AddBox(Item field,Reference id)
        {
            var box = new Item { Id = id };
            items[id] = box;
            Hang(field,box);
            return box;
        }

        void Hang(Item parent,Item item)
        {
            parent.Kids.Add(item);
            item.Parent = parent;
            parent.Changed = item.Moved = true;
        }

        void Put(Item item,string name)
        {
            if (names.ContainsKey(name)) throw Taken(name);
            var parts = name.Split('.');
            var parent = root;
            for (int i = 1; i < parts.Length; i++)
            {
                string above = string.Join('.',parts[..i]);
                if (names.TryGetValue(above,out var known))
                {
                    parent = known.Find(k => Group(k) || k.Kids.Count == 0 && Inherited(k,"FT") == null) ??
                        throw new ArgumentException("The field "+above+" cannot contain other fields.");
                    continue;
                }
                var group = new Item { Id = objects.Add(new Dict { ["T"] = TextBytes(parts[i-1]) }) };
                items[group.Id] = group;
                Hang(parent,group);
                Call(group,above);
                parent = group;
            }
            objects.Set(item.Id,"T",TextBytes(parts[^1]));
            Hang(parent,item);
            Call(item,name);
        }

        void Take(Item item)
        {
            var parent = item.Parent!;
            parent.Kids.Remove(item);
            parent.Changed = true;
            // A group without fields has no use.
            if (parent == root || parent.Kids.Count != 0) return;
            Take(parent);
            Forget(parent);
            items.Remove(parent.Id);
            objects.Erase(parent.Id);
        }

        /// <summary>Give a field or a group, with everything in it, another name.</summary>
        internal void Rename(string name,string other)
        {
            if (!names.TryGetValue(name,out var found)) throw new ArgumentException("The form has no field or group with the name "+name+".");
            var moving = found.ToArray();
            int dot = name.LastIndexOf('.')+1;
            bool stays = other.LastIndexOf('.')+1 == dot && other.StartsWith(name[..dot],StringComparison.Ordinal);
            if (stays && names.ContainsKey(other)) throw Taken(other);
            foreach (var item in moving)
            {
                if (!stays)
                {
                    // What the groups above a field say for it goes along.
                    foreach (string key in Passed)
                        if (objects.Dictionary(item.Id)!.Get(key) == null && item.Parent != root && Inherited(item.Parent!,key) is { } value) objects.Set(item.Id,key,value);
                    Take(item);
                }
                foreach (var below in All(item)) Forget(below);
            }
            foreach (var item in moving)
            {
                if (item == moving[0] && !stays) Put(item,other);
                else
                {
                    objects.Set(item.Id,"T",TextBytes(other[(other.LastIndexOf('.')+1)..]));
                    if (!stays) Hang(moving[0].Parent!,item);
                    Call(item,other);
                }
                foreach (var below in All(item).Skip(1))
                    if (below.Name != null) Call(below,other+below.Name[name.Length..]);
            }
        }

        static ArgumentException Taken(string name) => new("There is a field or a group with the name "+name+" already.");

        static IEnumerable<Item> All(Item item)
        {
            var pending = new Stack<Item>([item]);
            while (pending.TryPop(out var next))
            {
                yield return next;
                foreach (var kid in next.Kids) pending.Push(kid);
            }
        }

        /// <summary>Make two objects of a field that is one with its box. The box keeps the object: the page and the tags
        /// refer to it.</summary>
        internal Item Split(Item field)
        {
            var d = objects.Dictionary(field.Id)!;
            if (field.Kids.Count != 0 || objects.Name(d.Get("Subtype")) != "Widget") return field;
            var own = new Dict();
            foreach (string key in Entries.Concat(["DA","Q"]))
            {
                if (d.Get(key) is not { } value) continue;
                own[key] = value;
                if (key is not ("DA" or "Q")) objects.Set(field.Id,key,null);
            }
            if (objects.Dictionary(d.Get("AA")) is { Stream:null } actions && Events.Any(actions.ContainsKey))
            {
                var above = new Dict();
                foreach (string key in Events)
                    if (actions.Get(key) is { } action) above[key] = action;
                own["AA"] = above;
                var rest = ObjectPlan.Copy(actions,Events);
                objects.Set(field.Id,"AA",rest.Count == 0 ? null : rest);
            }
            var parent = new Item { Id = objects.Add(own),Parent = field.Parent,Moved = true };
            items[parent.Id] = parent;
            int at = field.Parent!.Kids.IndexOf(field);
            field.Parent.Kids[at] = parent;
            field.Parent.Changed = true;
            Forget(field);
            Call(parent,field.Name!);
            field.Name = null;
            Hang(parent,field);
            Order(o => o == field.Id ? parent.Id : o);
            return parent;
        }

        /// <summary>Take a box out of its field. A field that has lost its last box is gone.</summary>
        internal void Detach(Item box)
        {
            var field = box.Name == null ? box.Parent! : Split(box);
            // 12.7.5.2.3. One export value for each box, in the same order.
            if (objects.Name(Inherited(field,"FT")) == "Btn" && objects.Array(objects.Dictionary(field.Id)!.Get("Opt")) is var exports && exports.Length == field.Kids.Count)
                objects.Set(field.Id,"Opt",exports.Length == 1 ? null : exports.Where((_,i) => field.Kids[i] != box).ToArray());
            field.Kids.Remove(box);
            field.Changed = true;
            if (field.Kids.Count != 0) return;
            Take(field);
            Forget(field);
            items.Remove(field.Id);
            Order(o => o == field.Id ? null : o);
            objects.Erase(field.Id);
        }

        /// <summary>12.7.3. The fields that are calculated, in the order in which this is done.</summary>
        internal void Order(Func<Reference,Reference?> change)
        {
            var before = objects.Array(Form.Get("CO"));
            var after = before.Select(o => o is Reference r ? (object?)change(objects.Final(r)) : null).Where(o => o != null).ToArray();
            if (!after.SequenceEqual(before)) Set("CO",after.Length == 0 ? null : after);
        }

        internal void Calculate(Reference field,bool calculated)
        {
            var order = objects.Array(Form.Get("CO"));
            bool known = order.Any(o => o is Reference r && objects.Final(r) == field);
            if (known == calculated) return;
            if (calculated) Set("CO",order.Append(field).ToArray());
            else Order(o => o == field ? null : o);
        }

        internal void Write()
        {
            foreach (var item in All(root))
            {
                if (item == root)
                {
                    if (item.Changed) Set("Fields",item.Kids.Select(k => (object?)k.Id).ToArray());
                    continue;
                }
                if (item.Changed) objects.Set(item.Id,"Kids",item.Kids.Count == 0 ? null : item.Kids.Select(k => (object?)k.Id).ToArray());
                if (item.Moved) objects.Set(item.Id,"Parent",item.Parent == root ? null : item.Parent!.Id);
            }
        }
    }
}
