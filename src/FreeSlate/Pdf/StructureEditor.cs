using System.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    /// <summary>14.7. The structure tree of a file while annotations and pages are added to it or taken away. Who
    /// reads the document by its tags, for example aloud, has to find every annotation where it belongs and must not
    /// be sent to content that is gone.</summary>
    internal sealed partial class StructureEditor
    {
        const string Modern = "http://iso.org/pdf2/ssn";

        readonly PlannedObjects objects;
        readonly Reference root;
        readonly LookupTree<int> parents;
        int next;
        int remaining = 10_000_000;

        StructureEditor(PlannedObjects objects,Reference root)
        {
            (this.objects,this.root) = (objects,root);
            var top = objects.Dictionary(root)!;
            parents = LookupTree<int>.Numbers(objects,root,"ParentTree");
            next = parents.Empty ? 0 : parents.Last+1;
            if (objects.Natural(top.Get("ParentTreeNextKey")) is int declared && declared > next) next = declared;
        }

        // Null without a structure tree. Its elements refer to the root, so it is always an object of its own.
        internal static StructureEditor? Open(PlannedObjects objects,Reference catalog) =>
            objects.Dictionary(catalog)?.Get("StructTreeRoot") is Reference r && objects.Dictionary(r) is { Stream:null }
                ? new(objects,objects.Final(r)) : null;

        // A document without tags gets a tree for those of the pages that come to it.
        internal static StructureEditor Create(PlannedObjects objects,Reference catalog)
        {
            var root = objects.Add(new Dict { ["Type"] = "StructTreeRoot" });
            objects.Set(catalog,"StructTreeRoot",root);
            return new(objects,root);
        }

        internal Reference Root => root;

        void Charge(int units = 1)
        {
            if ((remaining -= units) < 0) throw new InvalidDataException("PDF structure edit limit.");
        }

        internal int NewKey() => next < int.MaxValue ? next++ : throw new InvalidDataException("Structure parent index limit.");

        // What the content of a page, or an annotation, with such a key belongs to.
        internal int Enter(Reference elements)
        {
            int key = NewKey();
            parents.Set(key,elements);
            return key;
        }

        string Role(Dict element) => Role(objects,root,objects.Name(element.Get("S")),objects.Dictionary(element.Get("NS")));

        // The standard role behind the name an element has.
        internal static string Role(PlannedObjects objects,Reference root,string role,Dict? space)
        {
            var roleMap = objects.Dictionary(objects.Dictionary(root)!.Get("RoleMap"));
            for (int i = 0; i < 64; i++)
            {
                var target = objects.Resolve((space == null ? roleMap : objects.Dictionary(space.Get("RoleMapNS")))?.Get(role));
                if (target is string name) (role,space) = (name,null);
                else if (space != null && target is object?[] { Length:2 } pair) (role,space) = (objects.Name(pair[0]),objects.Dictionary(pair[1]));
                else break;
            }
            return role;
        }

        // The elements that hold others one after the other.
        static bool Container(string role) => role is "Document" or "DocumentFragment" or "Part" or "Art" or "Sect" or "Div";

        object?[] Kids(Reference owner)
        {
            var kids = objects.Dictionary(owner)!.Get("K");
            var value = objects.Resolve(kids);
            var list = value == null ? [] : value as object?[] ?? [kids];
            Charge(list.Length+1);
            return list;
        }

        internal void SetKids(Reference owner,IReadOnlyList<object?> kids) =>
            objects.Set(owner,"K",kids.Count switch { 0 => null, 1 => kids[0], _ => kids.ToArray() });

        // The element a page's content or an annotation belongs to, as the parent tree has it.
        Reference? ElementOf(object? entry) => entry is Reference r && objects.Dictionary(r) is { Stream:null } d && d.Get("S") != null
            ? objects.Final(r) : null;

        Reference? Annotated(Reference annotation) =>
            objects.Natural(objects.Dictionary(annotation)?.Get("StructParent")) is int key ? ElementOf(parents.Find(key)) : null;

        // Where an element stands among the kids of its parent.
        (Reference Parent,int At)? Place(Reference element)
        {
            if (objects.Dictionary(element)?.Get("P") is not Reference p || objects.Dictionary(p) is not { Stream:null }) return null;
            if (places != null) return Siblings(objects.Final(p)).Places.TryGetValue(element,out int known) ? (objects.Final(p),known) : null;
            int at = System.Array.FindIndex(Kids(p),k => k is Reference r && objects.Final(r) == element);
            return at < 0 ? null : (objects.Final(p),at);
        }

        // The kids of elements with the place of each, while many are looked up and none is changed.
        Dictionary<Reference,(object?[] Kids,Dictionary<Reference,int> Places)>? places;

        (object?[] Kids,Dictionary<Reference,int> Places) Siblings(Reference parent)
        {
            if (places!.TryGetValue(parent,out var known)) return known;
            var kids = Kids(parent);
            var order = new Dictionary<Reference,int>();
            for (int i = 0; i < kids.Length; i++)
                if (kids[i] is Reference r) order.TryAdd(objects.Final(r),i);
            return places[parent] = (kids,order);
        }

        // The place behind everything that stands on a page or, if the page has no tags, on the last one before it that has.
        (Reference Parent,int At) Behind(IReadOnlyList<Reference> pages,int page)
        {
            for (int i = page; i >= 0 && page-i < 1000; i--)
            {
                if (objects.Natural(objects.Dictionary(pages[i])?.Get("StructParents")) is not int key) continue;
                var elements = objects.Array(parents.Find(key));
                Charge(elements.Length+1);
                if (System.Array.FindLast(elements,e => ElementOf(e) != null) is not { } last) continue;
                var element = ElementOf(last)!.Value;
                var path = new HashSet<Reference>();
                while (path.Add(element) && Place(element) is var (parent,at))
                {
                    if (parent != root && !Container(Role(objects.Dictionary(parent)!)))
                    {
                        element = parent;
                        continue;
                    }
                    if (!Hangs(parent)) break;
                    // Beside the only element at the top there is no place for another one.
                    if (parent == root && Container(Role(objects.Dictionary(element)!))) return (element,Siblings(element).Kids.Length);
                    // The annotations that have come before this one stay before it.
                    var kids = Siblings(parent).Kids;
                    var here = pages.Skip(i).Take(page-i+1).Select(objects.Final).ToHashSet();
                    for (at++; at < kids.Length && Noted(kids[at],here);) at++;
                    return (parent,at);
                }
            }
            return Top() is { } top ? (top,0) : (root,0);
        }

        // Whether an element can be reached from the root. The parent tree of a damaged file also knows others.
        bool Hangs(Reference element)
        {
            var seen = new HashSet<Reference>();
            while (element != root)
            {
                if (!seen.Add(element) || Place(element) is not var (parent,_)) return false;
                element = parent;
            }
            return true;
        }

        // Whether an element is there only for an annotation of some pages.
        bool Noted(object? kid,HashSet<Reference> pages) => kid is Reference r && objects.Dictionary(r) is { Stream:null } d && d.Get("S") != null &&
            objects.Dictionary(d.Get("K")) is { Stream:null } own && objects.Name(own.Get("Type")) == "OBJR" && d.Get("Pg") is Reference p && pages.Contains(objects.Final(p));

        // The element at the top that holds all others.
        Reference? Top() => Kids(root) is [Reference only] && objects.Dictionary(only) is { Stream:null } d && Container(Role(d))
            ? objects.Final(only) : null;

        internal void Insert(Reference parent,int at,IReadOnlyList<Reference> elements)
        {
            var kids = Kids(parent).ToList();
            kids.InsertRange(Math.Min(at,kids.Count),elements.Select(e => (object?)e));
            SetKids(parent,kids);
        }

        /// <summary>Put an element for several pages between what stands on the pages before them and what follows, as
        /// high in the tree as this is possible.</summary>
        /// <param name="before">How many of the pages stand before the element.</param>
        /// <param name="after">The index of the first page behind it.</param>
        /// <param name="notes">Annotations that follow the element, on pages it is for itself.</param>
        internal void InsertPart(Reference part,IReadOnlyList<Reference> pages,int before,int after,IEnumerable<Reference> notes)
        {
            Gather();
            var next = notes.Select(Annotated).FirstOrDefault(e => e != null) ?? Nearest(pages,after,1);
            var (parent,at) = Between(Nearest(pages,before-1,-1),next);
            Insert(parent,at,[part]);
            objects.Set(part,"P",parent);
            Adopt(part,parent);
        }

        // The last or the first element of a page or, if it has none, of the next one in this direction.
        Reference? Nearest(IReadOnlyList<Reference> pages,int page,int step)
        {
            for (int i = page; i >= 0 && i < pages.Count; i += step)
            {
                if (objects.Natural(objects.Dictionary(pages[i])?.Get("StructParents")) is not int key) continue;
                var elements = objects.Array(parents.Find(key));
                Charge(elements.Length+1);
                if ((step < 0 ? System.Array.FindLast(elements,e => ElementOf(e) != null) : System.Array.Find(elements,e => ElementOf(e) != null)) is { } found)
                    return ElementOf(found);
            }
            return null;
        }

        (Reference Parent,int At) Between(Reference? left,Reference? right)
        {
            var top = Top() ?? root;
            // Damaged trees have elements that hang on nothing. They say nothing about the place.
            List<Reference>? Placed(Reference? element) => element is { } e && Path(e) is var path && (top == root || path.Count > 1 && path[1] == top) ? path : null;
            var (first,second) = (Placed(left),Placed(right));
            if (first == null || second == null) return (top,first == null ? 0 : Kids(top).Length);
            int shared = 0;
            while (shared < first.Count && shared < second.Count && first[shared] == second[shared]) shared++;
            // What a paragraph says on two pages stays together.
            while (shared > 1 && (shared == first.Count || shared == second.Count || !Container(Role(objects.Dictionary(first[shared-1])!)))) shared--;
            if (shared == 0 || shared == first.Count) return (top,Kids(top).Length);
            var kids = Kids(first[shared-1]);
            int At(IReadOnlyList<Reference> path) => shared == path.Count ? -1 : System.Array.FindIndex(kids,k => k is Reference r && objects.Final(r) == path[shared]);
            var (after,ahead) = (At(first),At(second));
            return (first[shared-1],ahead > after ? ahead : after+1);
        }

        // An element with everything above it, from the top.
        List<Reference> Path(Reference element)
        {
            var path = new List<Reference>();
            var seen = new HashSet<Reference>();
            while (element != root && seen.Add(element))
            {
                Charge();
                path.Add(element);
                if (objects.Dictionary(element)!.Get("P") is not Reference up || objects.Dictionary(up) is not { Stream:null }) break;
                element = objects.Final(up);
            }
            path.Add(root);
            path.Reverse();
            return path;
        }

        // 14.8.4.2. A document as a whole is one element at the top. A single one that cannot hold others comes below it.
        void Gather()
        {
            var kids = Kids(root);
            if (kids.Length > 1 || Top() != null) return;
            var top = objects.Add(new Dict { ["Type"] = "StructElem", ["S"] = "Document", ["P"] = root });
            SetKids(root,[top]);
            if (kids is not [Reference only] || objects.Dictionary(only) is not { Stream:null }) return;
            SetKids(top,kids);
            objects.Set(only,"P",top);
            Adopt(top,only);
        }

        // The names of the standard elements belong to the namespace that the document uses for them.
        void Adopt(Reference element,Reference parent)
        {
            if (objects.Dictionary(element)!.Get("NS") == null && objects.Dictionary(parent)!.Get("NS") is Reference space &&
                objects.Resolve(objects.Dictionary(space)?.Get("NS")) is byte[] name && objects.File.Text(name) == Modern) objects.Set(element,"NS",space);
        }

        /// <summary>14.8.4.4.3 and 14.8.4.4.2. Give annotations elements of their own, behind the content of their page or
        /// behind another annotation, for example the comment they answer. Pages are those of the document in order.</summary>
        internal void AddAnnotations(IEnumerable<(IReadOnlyList<Reference> Annotations,int Page,Reference? Beside)> groups,IReadOnlyList<Reference> pages)
        {
            Gather();
            // First all the places, then everything that comes there at once: a book can have all its paragraphs side by side.
            places = [];
            var coming = new Dictionary<Reference,List<(int At,Reference Element)>>();
            var made = new Dictionary<Reference,Reference>();
            foreach (var (annotations,page,beside) in groups)
            {
                var original = beside is { } note ? Annotated(note) : null;
                if (original is { } added && made.TryGetValue(added,out var home))
                {
                    int behind = coming[home].FindIndex(c => c.Element == added);
                    coming[home].InsertRange(behind+1,annotations.Select(a => (coming[home][behind].At,Element(a,home,page))).ToArray());
                    continue;
                }
                var (parent,at) = original is { } element && Place(element) is { } place ? (place.Parent,place.At+1) : Behind(pages,page);
                if (!coming.TryGetValue(parent,out var list)) coming[parent] = list = [];
                foreach (var annotation in annotations) list.Add((at,Element(annotation,parent,page)));
            }
            foreach (var (parent,list) in coming)
            {
                var kids = Siblings(parent).Kids;
                var all = new List<object?>(kids.Length+list.Count);
                int taken = 0;
                foreach (var (at,element) in list.OrderBy(c => c.At))
                {
                    for (; taken < at; taken++) all.Add(kids[taken]);
                    all.Add(element);
                }
                for (; taken < kids.Length; taken++) all.Add(kids[taken]);
                SetKids(parent,all);
            }
            places = null;

            Reference Element(Reference annotation,Reference parent,int page)
            {
                Charge();
                var node = objects.Add(new Dict
                {
                    ["Type"] = "StructElem", ["P"] = parent, ["Pg"] = pages[page],
                    ["S"] = objects.Name(objects.Dictionary(annotation)?.Get("Subtype")) switch { "Link" => "Link", "Widget" => "Form", _ => "Annot" },
                    ["K"] = new Dict { ["Type"] = "OBJR", ["Obj"] = annotation }
                });
                Adopt(node,parent);
                objects.Set(annotation,"StructParent",Enter(node));
                made[node] = parent;
                return node;
            }
        }

        /// <summary>Take annotations out that are being deleted, or pictures and forms that nothing draws any more, with the elements
        /// that held nothing else.</summary>
        internal void RemoveAnnotations(IReadOnlyCollection<Reference> annotations)
        {
            var gone = annotations.Select(objects.Final).ToHashSet();
            var emptied = new List<Reference>();
            foreach (var annotation in gone)
            {
                if (objects.Natural(objects.Dictionary(annotation)?.Get("StructParent")) is not int key) continue;
                if (ElementOf(parents.Find(key)) is { } element)
                {
                    var kids = Kids(element);
                    var rest = kids.Where(k => !(objects.Dictionary(k) is { } d && objects.Name(d.Get("Type")) == "OBJR" &&
                        d.Get("Obj") is Reference r && gone.Contains(objects.Final(r)))).ToArray();
                    if (rest.Length != kids.Length)
                    {
                        SetKids(element,rest);
                        if (rest.Length == 0) emptied.Add(element);
                        else Unlink(element);
                    }
                }
                parents.Set(key,null);
            }
            Detach(emptied);
        }

        /// <summary>14.9. Take back what elements say in place of their content, because some of it is gone. The ones above them can
        /// say it as well, and in a title.</summary>
        /// <param name="contents">The entries of the parent tree, and which marked content of them it is.</param>
        /// <param name="entries">What they are not to say any more, everything without a list.</param>
        internal void Forget(IEnumerable<(int Key,int? Content)> contents,params string[] entries)
        {
            if (entries.Length == 0) entries = ["ActualText","Alt","E","T"];
            var seen = new HashSet<Reference>();
            foreach (var (key,content) in contents.Distinct())
            {
                Charge();
                var entry = parents.Find(key);
                if (content is int number) entry = objects.Array(entry).ElementAtOrDefault(number);
                for (var element = ElementOf(entry); element is { } at && at != root && seen.Add(at);)
                {
                    var d = objects.Dictionary(at)!;
                    foreach (string said in entries)
                        if (d.ContainsKey(said)) objects.Set(at,said,null);
                    element = objects.Dictionary(at)!.Get("P") is Reference above && objects.Dictionary(above) is { Stream:null } ? objects.Final(above) : null;
                }
            }
        }

        /// <summary>Take marked content out that the pages do not have any more, with the elements that held nothing else.</summary>
        /// <param name="owner">The page, or the form that has content of its own.</param>
        /// <param name="contents">The numbers of the content, or all of it.</param>
        internal void RemoveContents(IEnumerable<(Reference Owner,int Key,IReadOnlySet<int>? Contents)> several)
        {
            var emptied = new List<Reference>();
            foreach (var (owner,key,contents) in several)
            {
                var raw = parents.Find(key);
                if (objects.Resolve(raw) is not object?[] entries) continue;
                Charge(entries.Length+1);
                var rest = (object?[])entries.Clone();
                foreach (var group in Enumerable.Range(0,entries.Length).Where(n => contents?.Contains(n) != false && ElementOf(entries[n]) != null).GroupBy(n => ElementOf(entries[n])!.Value).ToArray())
                {
                    var gone = group.ToHashSet();
                    foreach (int n in gone) rest[n] = null;
                    var page = objects.Dictionary(group.Key)!.Get("Pg");
                    var kids = Kids(group.Key);
                    var left = kids.Where(Stays).ToArray();
                    if (left.Length == kids.Length) continue;
                    SetKids(group.Key,left);
                    if (left.Length == 0) emptied.Add(group.Key);
                    else Unlink(group.Key);

                    bool Here(object? place) => place is Reference r && objects.Final(r) == owner;
                    bool Stays(object? kid)
                    {
                        if (objects.Natural(kid) is int own) return !gone.Contains(own) || !Here(page);
                        if (objects.Dictionary(kid) is not { Stream:null } item || item.Get("S") != null || objects.Natural(item.Get("MCID")) is not int number || !gone.Contains(number)) return true;
                        return !Here(item.Get("Stm") ?? item.Get("Pg") ?? page);
                    }
                }
                parents.Set(key,contents == null ? null : raw is Reference ? objects.Add(rest) : rest);
            }
            Detach(emptied);
        }

        // 14.8.4.4.2. The words of a link or a note without its annotation are words like others.
        internal void Unlink(Reference element)
        {
            for (int i = 0; i < 8 && element != root && objects.Dictionary(element) is { Stream:null } d; i++)
            {
                if (Role(d) is "Link" or "Annot")
                {
                    if (Annotates(element)) return;
                    objects.Set(element,"S","Span");
                    if (objects.Dictionary(d.Get("NS")) is { } space && !(objects.Resolve(space.Get("NS")) is byte[] name && objects.File.Text(name) == Modern))
                        objects.Set(element,"NS",null);
                }
                if (d.Get("P") is not Reference parent) return;
                element = objects.Final(parent);
            }
        }

        bool Annotates(Reference top)
        {
            var pending = new Stack<Reference>([top]);
            var seen = new HashSet<Reference>();
            while (pending.TryPop(out var element))
            {
                if (!seen.Add(element)) continue;
                foreach (var kid in Kids(element))
                    if (objects.Dictionary(kid) is not { Stream:null } d) continue;
                    else if (objects.Name(d.Get("Type")) == "OBJR") return true;
                    else if (d.Get("S") != null && kid is Reference r) pending.Push(objects.Final(r));
            }
            return false;
        }

        // What an element still holds while others leave it: elements and, next to them, content.
        sealed class Holder(HashSet<Reference> elements,int content)
        {
            internal readonly HashSet<Reference> Elements = elements;
            internal readonly int Content = content;
        }

        // Elements without content go, and what held only them as well. A cell stays as long as another one of its
        // row says something, because the row would lose a column with it.
        void Detach(IReadOnlyCollection<Reference> emptied)
        {
            var gone = new HashSet<Reference>();
            var holders = new Dictionary<Reference,Holder>();
            var rows = new Dictionary<Reference,HashSet<Reference>>();
            var empty = emptied.ToHashSet();
            var pending = new Stack<Reference>(emptied);
            while (pending.TryPop(out var element))
            {
                Charge();
                if (element == root || gone.Contains(element) || objects.Dictionary(element) is not { } d ||
                    d.Get("P") is not Reference p || objects.Dictionary(p) is not { Stream:null } above) continue;
                var parent = objects.Final(p);
                if (parent != root && Role(d) is "TD" or "TH" && Role(above) == "TR")
                {
                    if (!rows.TryGetValue(parent,out var cells))
                        rows.Add(parent,cells = Kids(parent).OfType<Reference>().Select(objects.Final).Where(c => !empty.Contains(c) &&
                            objects.Resolve(objects.Dictionary(c)?.Get("K")) is not (null or object?[] { Length:0 })).ToHashSet());
                    empty.Add(element);
                    cells.Remove(element);
                    if (cells.Count == 0) pending.Push(parent);
                    continue;
                }
                if (!holders.TryGetValue(parent,out var holder))
                {
                    var kids = Kids(parent);
                    var elements = kids.OfType<Reference>().Where(k => objects.Dictionary(k)?.Get("S") != null).Select(objects.Final).ToHashSet();
                    holders.Add(parent,holder = new(elements,kids.Count(k => k is not Reference r || !elements.Contains(objects.Final(r)) && objects.Resolve(k) != null)));
                }
                if (!holder.Elements.Contains(element)) continue;
                // The element for the whole document stays, also without anything in it.
                if (parent == root && holder.Elements.Count == 1 && Container(Role(d))) continue;
                holder.Elements.Remove(element);
                gone.Add(element);
                if (holder.Elements.Count == 0 && holder.Content == 0)
                {
                    empty.Add(parent);
                    pending.Push(parent);
                }
            }
            foreach (var parent in holders.Keys.Where(p => !gone.Contains(p)))
                SetKids(parent,Kids(parent).Where(k => k is not Reference r || !gone.Contains(objects.Final(r))).ToArray());
            foreach (var element in gone) Discard(element);
        }

        LookupTree<byte[]>? identifiers;
        internal LookupTree<byte[]> Identifiers => identifiers ??= LookupTree<byte[]>.Names(objects,root,"IDTree");
        readonly HashSet<string> lostHeaders = new(StringComparer.Ordinal);
        readonly HashSet<Reference> shortened = [];
        bool discarded;

        // Nothing else may lead to an element that has left the tree, neither by its name nor by a reference.
        void Discard(Reference element)
        {
            if (objects.Dictionary(element) is not { Stream:null } top || top.Get("P") is not Reference holder) return;
            var parent = objects.Final(holder);
            var pending = new Stack<Reference>([element]);
            bool headers = false;
            discarded = true;
            while (pending.TryPop(out var next))
            {
                Charge();
                if (objects.Dictionary(next) is not { Stream:null } d) continue;
                if (objects.Resolve(d.Get("ID")) is byte[] id)
                {
                    if (Identifiers.Find(id) is Reference r && objects.Final(r) == next) Identifiers.Set(id,null);
                    headers |= Role(d) == "TH" && lostHeaders.Add(Encoding.Latin1.GetString(id));
                }
                foreach (var kid in Kids(next))
                    if (kid is Reference k && objects.Dictionary(k)?.Get("S") != null && objects.Dictionary(k)!.Get("P") is Reference p &&
                        objects.Final(p) == next) pending.Push(objects.Final(k));
                objects.Erase(next);
            }
            if (!headers) return;
            for (int i = 0; i < 64 && parent != root; i++)
            {
                // Everything above it is gone as well.
                if (objects.Dictionary(parent) is not { Stream:null } above) return;
                if (Role(above) == "Table")
                {
                    shortened.Add(parent);
                    return;
                }
                if (above.Get("P") is not Reference up || objects.Dictionary(up) == null) return;
                parent = objects.Final(up);
            }
        }

        // 14.8.5.7. The cells of a table name the ones that are their headers.
        void SettleHeaders()
        {
            foreach (var table in shortened)
            {
                var pending = new Stack<Reference>([table]);
                while (pending.TryPop(out var element))
                {
                    if (objects.Dictionary(element) is not { Stream:null } d || d.Get("S") == null) continue;
                    foreach (var kid in Kids(element))
                        if (kid is Reference r) pending.Push(objects.Final(r));
                    if (Role(d) is not ("TD" or "TH") || d.Get("A") is not { } attributes) continue;
                    var next = WithoutHeaders(attributes);
                    if (!ReferenceEquals(next,attributes)) objects.Set(element,"A",next);
                }
            }
        }

        object? WithoutHeaders(object? raw)
        {
            switch (objects.Resolve(raw))
            {
                case object?[] several:
                    var all = several.Select(WithoutHeaders).ToArray();
                    return several.Where((a,i) => !ReferenceEquals(a,all[i])).Any() ? all : raw;
                case Dict { Stream:null } d when objects.Resolve(d.Get("Headers")) is object?[] names:
                    var rest = names.Where(n => objects.Resolve(n) is not byte[] id || !lostHeaders.Contains(Encoding.Latin1.GetString(id))).ToArray();
                    if (rest.Length == names.Length) return raw;
                    if (raw is Reference r)
                    {
                        objects.Set(r,"Headers",rest.Length == 0 ? null : rest);
                        return raw;
                    }
                    var copy = ObjectPlan.Copy(d,"Headers");
                    if (rest.Length != 0) copy["Headers"] = rest;
                    return copy;
                default: return raw;
            }
        }

        /// <summary>Take pages out, with everything the tree says about them and the annotations on them. Each page
        /// comes with the resources it draws from, which it can have from the page tree. Without annotations only
        /// the content of the pages goes, and the annotations on them keep their elements.</summary>
        internal void RemovePages(IReadOnlyDictionary<Reference,Dict> pages,IReadOnlySet<Reference>? annotations)
        {
            var elements = new HashSet<Reference>();
            void Note(object? entry)
            {
                if (ElementOf(entry) is { } element) elements.Add(element);
            }
            var streams = new List<(int Key,Reference Stream)>();
            foreach (var (page,resources) in pages)
            {
                if (objects.Natural(objects.Dictionary(page)!.Get("StructParents")) is int key)
                {
                    var entries = objects.Array(parents.Find(key));
                    Charge(entries.Length+1);
                    foreach (var entry in entries) Note(entry);
                    parents.Set(key,null);
                }
                streams.AddRange(Tagged(resources));
            }
            foreach (var annotation in annotations ?? new HashSet<Reference>())
                if (objects.Natural(objects.Dictionary(annotation)?.Get("StructParent")) is int key)
                {
                    Note(parents.Find(key));
                    parents.Set(key,null);
                }
            foreach (var (key,_) in streams)
                if (objects.Resolve(parents.Find(key)) is object?[] entries) foreach (var entry in entries) Note(entry);
                else Note(parents.Find(key));

            // What is drawn on several pages keeps its entry as long as one of them is left.
            var used = new HashSet<Reference>();
            var emptied = new List<Reference>();
            foreach (var element in elements)
            {
                if (objects.Dictionary(element) is not { Stream:null } d) continue;
                bool here = Lost(d.Get("Pg"));
                bool Lost(object? raw) => raw is Reference r && pages.ContainsKey(objects.Final(r));
                bool Stays(object? kid)
                {
                    if (objects.Resolve(kid) is double or int) return !here;
                    if (objects.Dictionary(kid) is not { Stream:null } item || item.Get("S") != null) return true;
                    var (page,shown) = (item.Get("Pg"),item.Get("Obj") as Reference?);
                    if (annotations == null && objects.Dictionary(shown) is { Stream:null }) return true;
                    if (page == null ? here : Lost(page)) return false;
                    return shown is not { } note || annotations?.Contains(objects.Final(note)) != true;
                }
                var kids = Kids(element);
                var rest = kids.Where(Stays).ToArray();
                foreach (var kid in rest)
                    if (objects.Dictionary(kid) is { } item && (item.Get("Stm") ?? item.Get("Obj")) is Reference stream) used.Add(objects.Final(stream));
                if (here && annotations != null) objects.Set(element,"Pg",null);
                if (rest.Length == kids.Length) continue;
                SetKids(element,rest);
                if (rest.Length == 0) emptied.Add(element);
                else Unlink(element);
            }
            Detach(emptied);
            foreach (var (key,stream) in streams)
                if (!used.Contains(stream)) parents.Set(key,null);
        }

        // 14.7.5.2 and 14.7.5.3. Forms and pictures that belong to the tree themselves or have content of it.
        List<(int Key,Reference Stream)> Tagged(Dict top)
        {
            var result = new List<(int,Reference)>();
            var pending = new Stack<object?>([top]);
            while (pending.TryPop(out var resources))
                foreach (var raw in objects.Dictionary(objects.Dictionary(resources)?.Get("XObject"))?.Values ?? Enumerable.Empty<object?>())
                {
                    Charge();
                    if (raw is not Reference r || !examined.Add(objects.Final(r)) || objects.Dictionary(r) is not { Stream:not null } stream) continue;
                    if (objects.Natural(stream.Get("StructParents") ?? stream.Get("StructParent")) is int key) result.Add((key,objects.Final(r)));
                    if (objects.Name(stream.Get("Subtype")) == "Form" && stream.Get("Resources") is { } own) pending.Push(own);
                }
            return result;
        }
        readonly HashSet<Reference> examined = [];

        // Table 355. Elements that refer to others, for example a footnote mark to its note.
        void SettleReferences()
        {
            var pending = new Stack<Reference>([root]);
            while (pending.TryPop(out var element))
            {
                var d = objects.Dictionary(element);
                if (d == null) continue;
                foreach (var kid in Kids(element))
                    if (kid is Reference r && objects.Dictionary(r)?.Get("S") != null) pending.Push(objects.Final(r));
                if (objects.Resolve(d.Get("Ref")) is not object?[] others) continue;
                var rest = others.Where(o => objects.Resolve(o) != null).ToArray();
                if (rest.Length != others.Length) objects.Set(element,"Ref",rest.Length == 0 ? null : rest);
            }
        }

        /// <summary>Whether anything has a tag.</summary>
        internal bool Empty => Kids(root).Length == 0;

        internal void Write()
        {
            SettleHeaders();
            if (discarded && objects.File.Version == "2.0") SettleReferences();
            parents.Write(keep:true);
            identifiers?.Write();
            if (objects.Natural(objects.Dictionary(root)!.Get("ParentTreeNextKey")) is not int declared || declared != next)
                objects.Set(root,"ParentTreeNextKey",next);
        }
    }
}
