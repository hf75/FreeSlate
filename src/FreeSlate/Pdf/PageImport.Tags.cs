using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // 14.7. The elements that content of the pages belongs to come along, with all that stand above them. In a
    // document that has tags they become a part of their own behind what stands before the pages.
    sealed partial class PageImport
    {
        PdfFile.StructureEditor? tags;
        PdfFile.LookupTree<int>? sourceParents;
        Reference sourceTree;
        readonly Dictionary<int,int> pageKeys = [];
        readonly Dictionary<Reference,int> annotationKeys = [];
        // In the order of the tree, each with the one above it.
        readonly List<Reference> chosen = [];
        readonly Dictionary<Reference,(Reference To,Reference Above)> elements = [];
        // Forms and pictures that belong to elements themselves, with what leads to them. Another page cannot share them.
        readonly HashSet<Reference> renewed = [];
        readonly Dictionary<Dict,bool> examined = new(ReferenceEqualityComparer.Instance);
        readonly HashSet<Reference> wanted = [];

        Reference? SourceElement(object? raw) => raw is Reference r && origin.Dictionary(r) is { Stream:null } d && d.Get("S") != null ? origin.Final(r) : null;

        object?[] SourceKids(Dict owner)
        {
            var raw = owner.Get("K");
            var kids = origin.Resolve(raw) switch { null => [], object?[] items => items, _ => [raw] };
            foreach (var _ in kids) Charge();
            return kids;
        }

        string SourceRole(Dict element) => PdfFile.StructureEditor.Role(origin,sourceTree,origin.Name(element.Get("S")),origin.Dictionary(element.Get("NS")));

        void Want(int key)
        {
            var entry = sourceParents!.Find(key);
            foreach (var raw in origin.Resolve(entry) as object?[] ?? [entry])
                for (var at = SourceElement(raw); at is { } element && element != sourceTree && wanted.Add(element); at = SourceElement(origin.Dictionary(element)!.Get("P")))
                    Charge();
        }

        bool Drawn(object? raw,int depth)
        {
            if (depth > 64 || origin.Dictionary(raw) is not { Stream:null } resources) return false;
            if (examined.TryGetValue(resources,out bool known)) return known;
            examined[resources] = false;
            var drawn = resources.Get("XObject");
            bool any = false;
            foreach (var item in origin.Dictionary(drawn)?.Values.ToArray() ?? [])
            {
                Charge();
                if (item is not Reference r || origin.Dictionary(r) is not { Stream:not null } stream) continue;
                if (!examined.TryGetValue(stream,out bool tagged))
                {
                    examined[stream] = false;
                    if (origin.Natural(stream.Get("StructParents") ?? stream.Get("StructParent")) is int key)
                    {
                        Want(key);
                        tagged = true;
                    }
                    if (origin.Name(stream.Get("Subtype")) == "Form") tagged |= Drawn(stream.Get("Resources"),depth+1);
                    examined[stream] = tagged;
                }
                if (!tagged) continue;
                renewed.Add(origin.Final(r));
                any = true;
            }
            if (any && raw is Reference own) renewed.Add(origin.Final(own));
            if (any && drawn is Reference list) renewed.Add(origin.Final(list));
            return examined[resources] = any;
        }

        void SelectTags()
        {
            if (from.Catalog.Get("StructTreeRoot") is not Reference tree || origin.Dictionary(tree) is not { Stream:null } top) return;
            sourceTree = origin.Final(tree);
            sourceParents = PdfFile.LookupTree<int>.Numbers(origin,sourceTree,"ParentTree");
            foreach (int n in numbers)
            {
                if (origin.Natural(source.pages[n-1].Page.Get("StructParents")) is int key) Want(key);
                foreach (var (r,_) in annotations[n])
                    if (origin.Natural(origin.Dictionary(r)!.Get("StructParent")) is int own) Want(own);
                var page = source.pages[n-1];
                Drawn(page.Resources.Number == null ? page.Resources : from.ReferenceTo(page.Resources),0);
            }
            if (wanted.Count == 0) return;
            var pending = new Stack<(Reference Element,Reference Above)>();
            void Push(Dict owner,Reference id,bool row)
            {
                foreach (var raw in SourceKids(owner).Reverse())
                    // A row keeps all of its cells, so that every column stays where it is.
                    if (SourceElement(raw) is { } kid && (Whole || wanted.Contains(kid) || row && SourceRole(origin.Dictionary(kid)!) is "TD" or "TH")) pending.Push((kid,id));
            }
            Push(top,sourceTree,row:false);
            while (pending.TryPop(out var next))
            {
                if (elements.ContainsKey(next.Element)) continue;
                var d = origin.Dictionary(next.Element)!;
                chosen.Add(next.Element);
                elements.Add(next.Element,(objects.Add(new Dict()),next.Above));
                if (!within) copies[next.Element] = elements[next.Element].To;
                Push(d,next.Element,SourceRole(d) == "TR");
            }
            if (chosen.Count == 0) return;
            tags = PdfFile.StructureEditor.Open(objects,catalog) ?? PdfFile.StructureEditor.Create(objects,catalog);
            if (!within) MatchNamespaces(top);
            NameElements();
            foreach (int n in numbers)
            {
                if (origin.Natural(source.pages[n-1].Page.Get("StructParents")) is int key && Entries(key) is { } entries) pageKeys[n] = tags.Enter(entries);
                foreach (var (r,_) in annotations[n])
                    if (origin.Natural(origin.Dictionary(r)!.Get("StructParent")) is int own && SourceElement(sourceParents.Find(own)) is { } element &&
                        elements.TryGetValue(element,out var there)) annotationKeys[r] = tags.Enter(there.To);
            }
        }

        // 14.7.5.4. The elements of marked content by its numbers.
        Reference? Entries(int key)
        {
            var items = origin.Array(sourceParents!.Find(key)).Select(e => SourceElement(e) is { } element && elements.TryGetValue(element,out var there) ? (object?)there.To : null).ToArray();
            return items.All(i => i == null) ? null : objects.Add(items);
        }

        void NumberTags(Dict stream,Dict copy)
        {
            if (tags == null) return;
            if (origin.Natural(stream.Get("StructParents")) is int key && Entries(key) is { } entries) copy["StructParents"] = tags.Enter(entries);
            else if (origin.Natural(stream.Get("StructParent")) is int own && SourceElement(sourceParents!.Find(own)) is { } element && elements.TryGetValue(element,out var there))
                copy["StructParent"] = tags.Enter(there.To);
        }

        // 14.7.4. Namespaces are the same if they have the same name.
        void MatchNamespaces(Dict top)
        {
            var own = objects.Array(objects.Dictionary(tags!.Root)!.Get("Namespaces")).ToList();
            int before = own.Count;
            var shared = new List<(Dict From,Reference To)>();
            foreach (var raw in origin.Array(top.Get("Namespaces")))
            {
                if (raw is not Reference r || origin.Dictionary(r) is not { Stream:null } space || origin.Resolve(space.Get("NS")) is not byte[] name) continue;
                if (own.Find(o => objects.Resolve(objects.Dictionary(o)?.Get("NS")) is byte[] other && other.AsSpan().SequenceEqual(name)) is Reference same)
                {
                    copies[origin.Final(r)] = objects.Final(same);
                    shared.Add((space,objects.Final(same)));
                }
                else own.Add(Mapped(r));
            }
            if (own.Count != before) objects.Set(tags.Root,"Namespaces",own.ToArray());
            foreach (var (space,there) in shared)
                foreach (var (role,meaning) in origin.Dictionary(space.Get("RoleMapNS")) ?? [])
                    if (objects.Dictionary(objects.Dictionary(there)!.Get("RoleMapNS"))?.ContainsKey(role) != true)
                        objects.Set(objects.Own(there,"RoleMapNS",create:true)!.Value,role,Convert(meaning));
        }

        // Table 355. The names of single elements, for example of the headers of a table.
        readonly Dictionary<string,byte[]> identifiers = new(StringComparer.Ordinal);

        void NameElements()
        {
            foreach (var element in chosen)
            {
                if (origin.Resolve(origin.Dictionary(element)!.Get("ID")) is not byte[] id) continue;
                var own = id;
                for (int i = 2; tags!.Identifiers.Find(own) != null; i++) own = [..id,..Encoding.ASCII.GetBytes("_"+i.ToString(CultureInfo.InvariantCulture))];
                tags.Identifiers.Set(own,elements[element].To);
                identifiers.TryAdd(Encoding.Latin1.GetString(id),own);
            }
        }

        void FillTags(IReadOnlyList<Reference> pages,int at)
        {
            if (tags == null) return;
            foreach (var element in chosen) objects.Fill(elements[element].To,Element(element));
            Attach(pages,at);
            foreach (var element in unlinked) tags.Unlink(element);
            tags.Write();
        }

        int? PageOf(object? raw) => origin.Dictionary(raw) is { } page && source.numbers.TryGetValue(page,out int n) && taken.ContainsKey(n) ? n : null;

        Dict Element(Reference element)
        {
            var d = origin.Dictionary(element)!;
            var copy = new Dict { ["Type"] = "StructElem" };
            foreach (var (key,value) in d)
            {
                object? next = key switch
                {
                    "Type" or "P" or "K" or "Pg" => null,
                    "S" => LocalRole(origin.Name(value),d.Get("NS")),
                    "ID" => origin.Resolve(value) is byte[] id && identifiers.TryGetValue(Encoding.Latin1.GetString(id),out var own) ? own : null,
                    "A" => Attributes(value),
                    "C" => Classes(value),
                    "Ref" => origin.Array(value).Select(r => SourceElement(r) is { } other ? elements.TryGetValue(other,out var there) ? there.To : within ? other : (object?)null : null)
                        .Where(r => r != null).ToArray() is { Length:>0 } others ? others : null,
                    _ => Convert(value)
                };
                if (next != null) copy[key] = next;
            }
            if (elements[element].Above != sourceTree) copy["P"] = elements[elements[element].Above].To;
            int? here = PageOf(d.Get("Pg"));
            if (here is int number) copy["Pg"] = taken[number];
            var kids = new List<object?>();
            foreach (var raw in SourceKids(d))
                if (origin.Resolve(raw) is double or int)
                {
                    if (here != null) kids.Add(origin.Resolve(raw));
                }
                else if (SourceElement(raw) is { } kid)
                {
                    if (elements.TryGetValue(kid,out var there) && there.Above == element && !kids.Contains(there.To)) kids.Add(there.To);
                }
                else if (origin.Dictionary(raw) is { Stream:null } item)
                    if (Item(item,d.Get("Pg")) is { } content) kids.Add(content);
                    else if (item.Get("Obj") != null) unlinked.Add(elements[element].To);
            if (kids.Count != 0) copy["K"] = kids.Count == 1 ? kids[0] : kids.ToArray();
            return copy;
        }

        // Elements whose annotation stays behind.
        readonly List<Reference> unlinked = [];

        // 14.7.5.2 and 14.7.5.3. Marked content or an object that belongs to an element.
        Dict? Item(Dict item,object? fallback)
        {
            int? page = PageOf(item.Get("Pg") ?? fallback);
            object? shown = null;
            if (item.Get("Obj") is Reference r)
            {
                r = origin.Final(r);
                bool note = origin.Dictionary(r) is { Stream:null };
                if (note ? !copies.TryGetValue(r,out var there) || there == null : page == null) return null;
                shown = Mapped(r);
            }
            else if (page == null) return null;
            var copy = (Dict)Convert(ObjectPlan.Copy(item,"Pg","Obj"))!;
            if (shown != null) copy["Obj"] = shown;
            if (page is int number && item.Get("Pg") != null) copy["Pg"] = taken[number];
            return copy;
        }

        readonly Dictionary<string,string> roles = new(StringComparer.Ordinal), classes = new(StringComparer.Ordinal);

        // 14.7.3. The name of an element that means the same in the new place.
        string LocalRole(string name,object? space)
        {
            if (within || origin.Dictionary(space) != null) return name;
            if (roles.TryGetValue(name,out var known)) return known;
            string meaning = PdfFile.StructureEditor.Role(origin,sourceTree,name,null), own = name;
            for (int i = 2; PdfFile.StructureEditor.Role(objects,tags!.Root,own,null) != meaning; i++)
            {
                var map = objects.Dictionary(objects.Dictionary(tags.Root)!.Get("RoleMap"));
                if (map?.ContainsKey(own) != true && !StructureReader.LegacyType(own))
                {
                    objects.Set(objects.Own(tags.Root,"RoleMap",create:true)!.Value,own,meaning);
                    break;
                }
                own = name+"_"+i.ToString(CultureInfo.InvariantCulture);
            }
            return roles[name] = own;
        }

        // 14.7.6. Attributes that several elements share by a name.
        object? Classes(object? raw) => within ? Convert(raw) : origin.Resolve(raw) switch
        {
            string name => LocalClass(name),
            object?[] items => items.Select(i => origin.Resolve(i) is string name ? LocalClass(name) : Convert(i)).Where(i => i != null).ToArray(),
            _ => null
        };

        string? LocalClass(string name)
        {
            if (classes.TryGetValue(name,out var known)) return known;
            if (origin.Dictionary(origin.Dictionary(sourceTree)!.Get("ClassMap"))?.Get(name) is not { } attributes) return null;
            var map = objects.Own(tags!.Root,"ClassMap",create:true)!.Value;
            string own = name;
            for (int i = 2; objects.Dictionary(map)!.Get(own) is { } other && !Alike(attributes,other); i++) own = name+"_"+i.ToString(CultureInfo.InvariantCulture);
            if (objects.Dictionary(map)!.Get(own) == null) objects.Set(map,own,Attributes(attributes));
            return classes[name] = own;
        }

        object? Attributes(object? raw)
        {
            switch (origin.Resolve(raw))
            {
                case object?[] several: return several.Select(Attributes).ToArray();
                case Dict { Stream:null } d when origin.Resolve(d.Get("Headers")) is object?[] headers:
                    var copy = (Dict)Convert(ObjectPlan.Copy(d,"Headers"))!;
                    var rest = headers.Select(h => origin.Resolve(h) is byte[] id ? identifiers.GetValueOrDefault(Encoding.Latin1.GetString(id)) : null).Where(h => h != null).ToArray();
                    if (rest.Length != 0) copy["Headers"] = rest.Cast<object?>().ToArray();
                    return copy;
                default: return Convert(raw);
            }
        }

        void Attach(IReadOnlyList<Reference> pages,int at)
        {
            var tops = chosen.Where(e => elements[e].Above == sourceTree).ToArray();
            var there = tops.Select(e => (object?)elements[e].To).ToArray();
            if (Alone)
            {
                foreach (var top in there.OfType<Reference>()) objects.Set(top,"P",tags!.Root);
                tags!.SetKids(tags.Root,there);
                return;
            }
            Reference part;
            if (tops is [var only] && SourceRole(origin.Dictionary(only)!) is "Document" or "DocumentFragment" or "Part")
            {
                part = elements[only].To;
                objects.Set(part,"S","Part");
                objects.Set(part,"NS",null);
            }
            else
            {
                part = objects.Add(new Dict { ["Type"] = "StructElem", ["S"] = "Part" });
                foreach (var top in there.OfType<Reference>()) objects.Set(top,"P",part);
                tags!.SetKids(part,there);
            }
            if (!within && objects.Dictionary(part)!.Get("Lang") == null && origin.Resolve(from.Catalog.Get("Lang")) is byte[] language &&
                !(objects.Resolve(objects.Dictionary(catalog)!.Get("Lang")) is byte[] other && objects.File.Text(other).Equals(from.Text(language),StringComparison.OrdinalIgnoreCase)))
                objects.Set(part,"Lang",language);
            // The annotations that a page keeps while it shows something else are read behind that.
            var left = (Onto ?? []).SelectMany(p => objects.File.Array(objects.File.Dictionary(p)?.Get("Annots"))).OfType<Reference>();
            tags!.InsertPart(part,pages,at,at+(Onto?.Count ?? 0),left);
        }
    }
}
