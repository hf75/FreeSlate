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
        readonly Dict? roleMap;
        int next;
        int remaining = 10_000_000;

        StructureEditor(PlannedObjects objects,Reference root)
        {
            (this.objects,this.root) = (objects,root);
            var top = objects.Dictionary(root)!;
            roleMap = objects.Dictionary(top.Get("RoleMap"));
            parents = LookupTree<int>.Numbers(objects,root,"ParentTree");
            next = parents.Empty ? 0 : parents.Last+1;
            if (objects.Natural(top.Get("ParentTreeNextKey")) is int declared && declared > next) next = declared;
        }

        // Null without a structure tree. Its elements refer to the root, so it is always an object of its own.
        internal static StructureEditor? Open(PlannedObjects objects,Reference catalog) =>
            objects.Dictionary(catalog)?.Get("StructTreeRoot") is Reference r && objects.Dictionary(r) is { Stream:null }
                ? new(objects,objects.Final(r)) : null;

        void Charge(int units = 1)
        {
            if ((remaining -= units) < 0) throw new InvalidDataException("PDF structure edit limit.");
        }

        internal int NewKey() => next < int.MaxValue ? next++ : throw new InvalidDataException("Structure parent index limit.");

        // The standard role behind the name an element has.
        string Role(Dict element)
        {
            string role = objects.Name(element.Get("S"));
            var space = objects.Dictionary(element.Get("NS"));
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

        void SetKids(Reference owner,IReadOnlyList<object?> kids) =>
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
            int at = System.Array.FindIndex(Kids(p),k => k is Reference r && objects.Final(r) == element);
            return at < 0 ? null : (objects.Final(p),at);
        }

        // The place behind everything that stands on a page or, if the page has no tags, on the last one before it that has.
        internal (Reference Parent,int At) Behind(IReadOnlyList<Reference> pages,int page)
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
                    // Beside the only element at the top there is no place for another one.
                    return parent == root && Container(Role(objects.Dictionary(element)!)) ? (element,Kids(element).Length) : (parent,at+1);
                }
            }
            return Top() is { } top ? (top,0) : (root,0);
        }

        // The element at the top that holds all others.
        Reference? Top() => Kids(root) is [Reference only] && objects.Dictionary(only) is { Stream:null } d && Container(Role(d))
            ? objects.Final(only) : null;

        internal void Insert(Reference parent,int at,IReadOnlyList<Reference> elements)
        {
            var kids = Kids(parent).ToList();
            kids.InsertRange(Math.Min(at,kids.Count),elements.Select(e => (object?)e));
            SetKids(parent,kids);
        }

        /// <summary>14.8.4.4.3 and 14.8.4.4.2. Give an annotation an element of its own, behind the content of its page or
        /// behind another annotation, for example the comment it answers. Pages are those of the document in order.</summary>
        internal void AddAnnotation(Reference annotation,IReadOnlyList<Reference> pages,int page,Reference? beside = null,string role = "Annot")
        {
            var (parent,at) = beside is { } original && Annotated(original) is { } element && Place(element) is { } place
                ? (place.Parent,place.At+1) : Behind(pages,page);
            var node = new Dict
            {
                ["Type"] = "StructElem", ["S"] = role, ["P"] = parent, ["Pg"] = pages[page],
                ["K"] = new Dict { ["Type"] = "OBJR", ["Obj"] = annotation }
            };
            // The names of the standard elements belong to the namespace that the document uses for them.
            if (objects.Dictionary(parent)!.Get("NS") is Reference space && objects.Resolve(objects.Dictionary(space)?.Get("NS")) is byte[] name &&
                objects.File.Text(name) == Modern) node["NS"] = space;
            var added = objects.Add(node);
            Insert(parent,at,[added]);
            int key = NewKey();
            objects.Set(annotation,"StructParent",key);
            parents.Set(key,added);
        }

        /// <summary>Take annotations out that are being deleted, with the elements that held nothing else.</summary>
        internal void RemoveAnnotations(IReadOnlyCollection<Reference> annotations)
        {
            var gone = annotations.Select(objects.Final).ToHashSet();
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
                        if (rest.Length == 0) Detach(element);
                    }
                }
                parents.Set(key,null);
            }
        }

        // An element without content goes, and what held only this element as well. A cell stays, because
        // the row would lose a column with it.
        void Detach(Reference element)
        {
            var path = new HashSet<Reference>();
            while (element != root && path.Add(element) && Role(objects.Dictionary(element)!) is not ("TD" or "TH") && Place(element) is var (parent,at))
            {
                var kids = Kids(parent).ToList();
                kids.RemoveAt(at);
                SetKids(parent,kids);
                Forget(element);
                if (kids.Count != 0) return;
                element = parent;
            }
        }

        LookupTree<byte[]>? identifiers;

        void Forget(Reference element)
        {
            if (objects.Resolve(objects.Dictionary(element)?.Get("ID")) is not byte[] id) return;
            identifiers ??= LookupTree<byte[]>.Names(objects,root,"IDTree");
            if (identifiers.Find(id) is Reference r && objects.Final(r) == element) identifiers.Set(id,null);
        }

        internal void Write()
        {
            parents.Write(keep:true);
            identifiers?.Write();
            if (objects.Natural(objects.Dictionary(root)!.Get("ParentTreeNextKey")) is not int declared || declared != next)
                objects.Set(root,"ParentTreeNextKey",next);
        }
    }
}
