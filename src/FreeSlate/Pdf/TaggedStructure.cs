using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Namespace identifiers and optional schemas are descriptive, never fetched.</summary>
public sealed record PdfStructureNamespace(int? ObjectNumber, string Name, string Schema);
public sealed record PdfStructureParent(int Key, int? MarkedContentId, int? ParentObjectNumber, string Role);
public sealed record PdfStructureObject(int ObjectNumber, int Generation, string Type, string Subtype, string Description);
public sealed record PdfStructureAttribute(string Owner, string? Namespace, string Name, object? Value,
    string? ClassName, int Revision)
{
    /// <summary>Original O and NS values before resolving an equivalent standard owner.</summary>
    public string SourceOwner { get; init; } = Owner;
    public string? SourceNamespace { get; init; } = Namespace;
    internal bool NameValue { get; init; }
    /// <summary>Whether the recorded attribute revision matches that of its structure element.</summary>
    public bool Current { get; init; }
}

public sealed partial record PdfStructureElement
{
    /// <summary>SourceRole and SourceNamespace preserve the authored type before role mapping.</summary>
    public string SourceRole { get; init; } = Role;
    public string SourceRoleLabel => PdfNameText.Display(SourceRole);
    public string RoleLabel => PdfNameText.Display(Role);
    public string? SourceNamespace { get; init; }
    public string? Namespace { get; init; }
    public int? ObjectNumber { get; init; }
    /// <summary>Hexadecimal form of the ID byte string, including embedded zero bytes.</summary>
    public string? IdHex { get; init; }
    public string? Expansion { get; init; }
    public string? Phoneme { get; init; }
    public string? PhoneticAlphabet { get; init; }
    public int? ParentTreeKey { get; init; }
    public int? StreamObjectNumber { get; init; }
    public int? StreamOwnerNumber { get; init; }
    public PdfStructureObject? ObjectReference { get; init; }
    internal byte[]? DescriptionBytes { get; init; }
    /// <summary>Object numbers from Ref, separate from the K hierarchy to avoid cycles.</summary>
    public IReadOnlyList<int> References { get; init; } = [];
    public IReadOnlyList<string> Classes { get; init; } = [];
    /// <summary>Effective local attributes after resolving classes, owners and array order.</summary>
    public IReadOnlyList<PdfStructureAttribute> Attributes { get; init; } = [];

    internal Dict? Target { get; init; }
    internal Dict? Source { get; init; }
    // A container's own Pg can disagree with its first real descendant.
    internal int? FirstContentPage { get; init; }
    internal const string DefaultNamespace = "http://iso.org/pdf/ssn";
    internal const string Pdf2Namespace = "http://iso.org/pdf2/ssn";
    internal bool IsStandard => Namespace is DefaultNamespace or Pdf2Namespace;
    internal bool IsNumberedHeading => Role.Length >= 2 && Role[0] == 'H' && Role[1] is >= '1' and <= '9'
        && Role.AsSpan(1).IndexOfAnyExceptInRange('0', '9') < 0;
    // Reading boundaries need not be layout blocks. In particular a PDF 2.0
    // Sub marks a subdivision such as one line of a verse, even though its
    // layout category is inline. TOCI belongs to the default namespace.
    internal bool EndsReadingLine => Namespace == Pdf2Namespace && Role == "Sub" ||
        Namespace == DefaultNamespace && Role == "TOCI" ||
        IsStandard && (IsNumberedHeading || Role is "P" or "H" or "LI" or "TR" or
        "Figure" or "Caption" or "BlockQuote" or "Title" or "FENote" or "Aside" or "Formula");
}

public sealed partial class PdfDocument
{
    StructureIndex? tagged;
    StructureIndex Tagged => tagged ??= new StructureReader(this).Read();
    StructureIndex ExportedStructure
    {
        get
        {
            CheckExtraction();
            return Tagged;
        }
    }
    public IReadOnlyList<PdfStructureNamespace> StructureNamespaces => ExportedStructure.Namespaces;
    public IReadOnlyList<PdfStructureParent> StructureParents => ExportedStructure.Parents;
    public PdfStructureElement? StructureElementById(ReadOnlySpan<byte> id) => ExportedStructure.Ids.GetValueOrDefault(Convert.ToHexString(id));
    public PdfStructureElement? StructureElementAtObject(int objectNumber) => ExportedStructure.Objects.GetValueOrDefault(objectNumber);
    /// <summary>Use StructParents plus MCID for content streams, or StructParent alone for OBJR.</summary>
    public PdfStructureElement? StructureParent(int key, int? markedContentId = null) =>
        ExportedStructure.Bindings.GetValueOrDefault((key, markedContentId));

    sealed class StructureIndex
    {
        public readonly List<PdfStructureElement> Roots = [];
        public readonly HashSet<int> PrintFields = [];
        public readonly List<PdfStructureNamespace> Namespaces = [];
        public readonly List<PdfStructureParent> Parents = [];
        public readonly Dictionary<(int, int?), PdfStructureElement> Bindings = [];
        public readonly Dictionary<string, PdfStructureElement> Ids = new(StringComparer.Ordinal);
        public readonly Dictionary<int, PdfStructureElement> Objects = [];
    }

    // ISO 32000-2, 14.7. Traverse only K in hierarchy order. Follow all reverse or lateral
    // references by identity after the tree is built, including forward references.
    sealed partial class StructureReader(PdfDocument doc)
    {
        readonly PdfFile file = doc.file;
        readonly StructureIndex result = new();
        readonly HashSet<object> seen = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<Dict, PdfStructureElement> elements = [];
        readonly Dictionary<(int Key, int? Id), Dict> parents = [];
        readonly Dictionary<int, Dict> owners = [];
        readonly HashSet<(int Key,int? Id)> claimed = [];
        readonly HashSet<(int Key,int? Page)> objectPages = [];
        readonly Dictionary<int,object?[]> parentSlots = [];
        readonly Dictionary<Dict,HashSet<Dict>> pageContents = [];
        readonly HashSet<Dict> namespaces = [];
        readonly List<(int? Source, Dict Target)> references = [];
        Dict? roleMap, classMap;
        int? diagnosticObject;
        // A single tagged paragraph may cost three visits (element, K array
        // and MCID). Allow large sources more visits while keeping short
        // inputs with repeated references on the lower expansion budget.
        int budget = 2_000_000;
        int nodes = Math.Clamp(doc.file.Source.Length / 48, 250_000, 750_000);
        long textBudget = 32_000_000;

        void Charge(int units = 1)
        {
            if ((budget -= units) < 0) throw new InvalidDataException("PDF structure metadata limit.");
        }

        void Error(string code, string message, string clause = "14.7.2")
        {
            if (file.Validating) file.ContentViolation(clause, code, message, diagnosticObject);
        }

        string Decode(object? raw)
        {
            var value = file.Resolve(raw);
            if (value is byte[] bytes && (textBudget -= bytes.Length) < 0)
                throw new InvalidDataException("PDF structure text limit.");
            return file.Text(value);
        }

        string Identifier(byte[] bytes)
        {
            if ((textBudget -= 2L * bytes.Length) < 0) throw new InvalidDataException("PDF structure identifier limit.");
            return Convert.ToHexString(bytes);
        }

        static int? Number(object? raw) => raw is Reference r ? r.Id : null;
        int? Natural(object? value) => file.IntegerValue(value) ? (int)(double)value! : null;

        public StructureIndex Read()
        {
            diagnosticObject = file.Catalog.Number;
            if (file.Validating) CheckMarkInfo();
            if (file.Dictionary(file.Catalog.Get("StructTreeRoot")) is not { } root)
            {
                if (file.Validating && (doc.IsTagged || file.Resolve(file.Catalog.Get("StructTreeRoot")) != null)) Error("structure.root", "Marked document lacks a structure tree root.", "14.8");
                return result;
            }
            diagnosticObject = root.Number ?? diagnosticObject;
            if (root.Stream != null || file.Name(root.Get("Type")) != "StructTreeRoot")
                Error("structure.root", "Expected a dictionary of type StructTreeRoot.");
            roleMap = file.Dictionary(root.Get("RoleMap"));
            classMap = file.Dictionary(root.Get("ClassMap"));
            foreach (var raw in file.Array(root.Get("Namespaces")))
            {
                Charge();
                if (file.Dictionary(raw) is not { } ns || file.Resolve(ns.Get("NS")) is not byte[])
                {
                    Error("structure.namespace", "Invalid namespace dictionary.", "14.7.4.2");
                    continue;
                }
                if (!namespaces.Add(ns)) continue;
                var schema = file.Resolve(ns.Get("Schema"));
                result.Namespaces.Add(new(Number(raw), Decode(ns.Get("NS")),
                    schema is Dict spec ? Decode(spec.Get("UF") ?? spec.Get("F")) : Decode(schema)));
            }
            if (file.Validating) { CheckRoot(root); CheckClassMap(); }
            ReadParents(root);
            seen.Add(root);
            if (file.Resolve(root.Get("K")) != null) ReadChildren(root);
            foreach (var (source, target) in references)
            {
                diagnosticObject = source;
                if (!elements.ContainsKey(target)) Error("structure.ref", "Ref target is outside the structure hierarchy.");
            }
            diagnosticObject = root.Number;
            foreach (var ((key, id), parent) in parents)
            {
                if (!elements.TryGetValue(parent, out var element))
                {
                    Error("structure.parentTarget", "ParentTree entry points outside the structure hierarchy.");
                    continue;
                }
                if (file.Validating && !claimed.Contains((key,id)))
                    Error("structure.parentOrphan","ParentTree entry has no matching content item.",
                        modern ? "14.7.5.5" : "14.7.4.4");
                result.Bindings.Add((key, id), element);
                result.Parents.Add(new(key, id, element.ObjectNumber, element.Role));
            }
            var identifiers = new HashSet<string>(StringComparer.Ordinal);
            foreach (var (key, raw) in doc.Pairs(root.Get("IDTree"), "Names", rawValues:true))
            {
                Charge();
                if (key is not byte[] id || raw is not Reference || file.Resolve(raw) is not Dict element || !elements.TryGetValue(element, out var match)
                    || Identifier(id) != match.IdHex || !identifiers.Add(match.IdHex))
                    Error("structure.idTree", "IDTree entry does not uniquely identify its structure element.");
            }
            if (identifiers.Count != result.Ids.Count)
                Error("structure.idTree", "Element identifier missing from the IDTree.");
            if (file.Validating)
            {
                CheckRelationships();
                CheckSemanticRoles();
                CheckTableAttributes();
                CheckListLinks();
                RegisterItems();
            }
            return result;
        }

        void ReadParents(Dict root)
        {
            var keys = new HashSet<int>();
            foreach (var (raw, entry) in doc.Pairs(root.Get("ParentTree"), "Nums", rawValues:true))
            {
                Charge();
                if (Natural(raw) is not int key || !keys.Add(key))
                {
                    Error("structure.parentKey", "ParentTree key must be a unique nonnegative integer.");
                    continue;
                }
                var value = file.Resolve(entry);
                if (value is Dict d && entry is Reference) parents.Add((key, null), d);
                else if (value is object?[] a)
                {
                    Charge(a.Length);
                    if (file.Validating && modern) parentSlots[key] = a;
                    for (int i = 0; i < a.Length; i++)
                    {
                        if (file.Resolve(a[i]) is not { } owner) continue; // An unused MCID is represented by null.
                        if (owner is Dict item && a[i] is Reference) parents.Add((key, i), item);
                        else Error("structure.parentEntry", "ParentTree arrays require indirect structure references or null.");
                    }
                }
                else Error("structure.parentEntry", "Invalid ParentTree value.");
            }
            if (file.Resolve(root.Get("ParentTreeNextKey")) != null &&
                (Natural(file.Resolve(root.Get("ParentTreeNextKey"))) is not int next || keys.Any(k => k >= next)))
                Error("structure.parentNext", "ParentTreeNextKey must exceed all allocated keys.");
        }

        bool IsPageContent(Dict page,Dict stream)
        {
            if (!pageContents.TryGetValue(page,out var streams))
            {
                pageContents[page] = streams = [];
                if (file.Resolve(page.Get("Contents")) is object?[] items)
                {
                    Charge(items.Length);
                    foreach (var item in items)
                        if (file.Dictionary(item) is { } member) streams.Add(member);
                }
                else if (file.Dictionary(page.Get("Contents")) is { } single) streams.Add(single);
            }
            return streams.Contains(stream);
        }

        int? Bind(Dict? owner, int? id, Dict parent, int? page = null)
        {
            if (owner == null) return null;
            if (file.Resolve(owner.Get("StructParent")) != null && file.Resolve(owner.Get("StructParents")) != null)
                Error("structure.parentConflict", "StructParent and StructParents cannot occur together.");
            int? key = Natural(file.Resolve(owner.Get(id.HasValue ? "StructParents" : "StructParent")));
            if (key == null) Error("structure.parentMissing", "Content item has no valid structural parent key.");
            else
            {
                if (!owners.TryAdd(key.Value, owner) && owners[key.Value] != owner)
                    Error("structure.parentKey", "Different objects share a parent tree key.");
                if (file.Validating)
                {
                    // One whole-object association may have a separate OBJR
                    // for each page on which the object is painted.
                    bool first = claimed.Add((key.Value,id));
                    if (id.HasValue ? !first : !objectPages.Add((key.Value,page)))
                        Error("structure.duplicateItem","A content item occurs more than once for the same page.",
                            modern ? "14.7.5.2" : "14.7.4.1");
                }
                if (parents.GetValueOrDefault((key.Value, id)) != parent)
                    Error("structure.parentMismatch", "Content item and ParentTree disagree about the parent.");
            }
            return key;
        }

        readonly record struct Child(object? Raw, Dict Parent, int? InheritedPage, string Language,
            string? Alphabet, List<PdfStructureElement> Target, int? Owner);

        void ReadChildren(Dict root)
        {
            // Suspend a parent while resolving its descendants. Count all
            // objects, arrays and references against the same visit budget,
            // independent of how many indirect containers are open at once.
            int? saved = diagnosticObject;
            var path = new Stack<IEnumerator<Child>>();
            path.Push(AddChild(new(root.Get("K"),root,null,doc.CatalogLanguage,null,result.Roots,saved)).GetEnumerator());
            while (path.TryPeek(out var cursor))
            {
                if (cursor.MoveNext()) path.Push(AddChild(cursor.Current).GetEnumerator());
                else path.Pop().Dispose();
            }
            diagnosticObject = saved;
        }

        IEnumerable<Child> AddChild(Child request)
        {
            var (raw,parent,inheritedPage,language,alphabet,children,owner) = request;
            diagnosticObject = owner = Number(raw) ?? owner;
            if (--nodes < 0) throw new InvalidDataException("PDF structure tree limit.");
            var value = file.Resolve(raw);
            if (value is object?[] array)
            {
                // Only an active array is cyclic. Different parents may use
                // the same array of local MCIDs. Empty arrays are interned.
                if (!seen.Add(array)) { Error("structure.cycle", "Cyclic structure children."); yield break; }
                if (array.Length == 0) Error("structure.empty", "K array must contain a child.");
                foreach (var item in array)
                {
                    diagnosticObject = owner;
                    if (file.Resolve(item) is object?[] nested)
                    {
                        Error("structure.kid","Nested K arrays cannot represent structure elements or content items.");
                        if (seen.Contains(nested)) Error("structure.cycle","Cyclic structure children.");
                        continue;
                    }
                    yield return new(item,parent,inheritedPage,language,alphabet,children,owner);
                }
                seen.Remove(array);
                yield break;
            }
            var d = value as Dict;
            if (d != null && !seen.Add(d)) { Error("structure.cycle", "Cyclic or repeated structure node."); yield break; }
            int? page = inheritedPage;
            if (d?.Get("Pg") is { } pg && file.Resolve(pg) != null)
            {
                if (file.Dictionary(pg) is { } pd && doc.numbers.TryGetValue(pd, out var n)) page = n;
                else Error("structure.page", "Pg does not identify a document page.");
                if (pg is not Reference) Error("structure.page", "Pg must be an indirect reference.");
            }
            if (d?.Stream != null)
            {
                Error("structure.kid","K requires a structure element or content reference. A stream is not a dictionary.");
                yield break;
            }
            string type = file.Name(d?.Get("Type"));
            if (value is double || type is "MCR" or "OBJR")
            {
                if (file.Name(parent.Get("Type")) == "StructTreeRoot")
                    Error("structure.rootItem", "Only structure elements may occur directly under the root.");
                if (file.Resolve(parent.Get("Pg")) == null && file.Resolve(d?.Get("Pg")) == null)
                    Error("structure.page", "Content item is missing its page reference.");
                if (type == "OBJR")
                {
                    if (d!.Get("Obj") is not Reference target || file.Resolve(target) is not { } resolved)
                    {
                        Error("structure.objr", "OBJR needs an indirect Obj reference.");
                        yield break;
                    }
                    var obj = resolved as Dict;
                    string kind = file.Name(obj?.Get("Subtype"));
                    var description=file.Resolve(obj?.Get("Contents")) as byte[];
                    if (kind=="Widget" && obj!=null)
                    {
                        // A widget can be a separate child of its terminal
                        // field. TU belongs to the field, not the widget's
                        // inherited form attributes. Never expose V here.
                        var widgetField=file.Resolve(obj.Get("T"))!=null || file.Resolve(obj.Get("FT"))!=null
                            ? obj : file.FieldParent(obj) ?? obj;
                        var name=file.Resolve(widgetField.Get("TU")) ?? file.Resolve(obj.Get("TU"));
                        if (name is byte[] { Length:>0 } title) description=title;
                    }
                    children.Add(new("OBJR", "", language, "", null, page, null, [])
                    {
                        FirstContentPage = page, ObjectNumber = Number(raw), Target = obj, ParentTreeKey = Bind(obj, null, parent, page),
                        DescriptionBytes=description,
                        ObjectReference = new(target.Id,target.Generation,file.Name(obj?.Get("Type")),kind,Decode(description))
                    });
                    yield break;
                }
                if (Natural(d == null ? value : file.Resolve(d.Get("MCID"))) is not int mcid)
                {
                    Error("structure.mcid", "MCID must be a nonnegative integer.");
                    yield break;
                }
                var stream = file.Dictionary(d?.Get("Stm"));
                if (file.Resolve(d?.Get("Stm")) != null && (d!.Get("Stm") is not Reference || stream?.Stream == null))
                    Error("structure.stream", "Stm must reference a content stream.");
                if (file.Validating && d?.Get("StmOwn") is { } streamOwner && file.Resolve(streamOwner) != null &&
                    (streamOwner is not Reference || stream == null || !ReferencesStream(file.Resolve(streamOwner),stream)))
                    Error("structure.streamOwner","StmOwn must identify an object that references Stm.",
                        modern ? "14.7.5.3" : "14.7.4.2");
                var pageOwner = page is int p ? doc.pages[p-1].Page : null;
                int? streamNumber = stream == null ? null : Number(d?.Get("Stm"));
                if (stream != null && pageOwner != null && IsPageContent(pageOwner,stream))
                {
                    file.Diagnostics?.Advise("RedundantStructureStream","A page-content reference can omit Stm.",
                        diagnosticObject,modern ? "14.7.5.3" : "14.7.4.2");
                    stream = null;
                }
                var container = stream ?? pageOwner;
                children.Add(new("MCR", "", language, "", null, page, mcid, [])
                {
                    FirstContentPage = page, Stream = stream, StreamObjectNumber = streamNumber,
                    StreamOwnerNumber = file.Resolve(d?.Get("StmOwn")) == null ? null : Number(d?.Get("StmOwn")),
                    ObjectNumber = Number(raw), ParentTreeKey = Bind(container, mcid, parent)
                });
                yield break;
            }
            if (d == null) { Error("structure.kid", "Invalid structure child."); yield break; }
            if (file.Resolve(d.Get("Type")) is not (null or "StructElem")) Error("structure.kid", "Invalid structure element Type.");
            if (file.Validating && (d.Get("P") is not Reference || file.Dictionary(d.Get("P")) != parent))
                Error("structure.parent", "P must reference the immediate parent in the structure hierarchy.");
            string source = file.Name(d.Get("S"));
            if (source.Length == 0)
            {
                Error("structure.role", "Missing structure element type S.");
                if (file.Resolve(d.Get("MCID")) != null)
                    Error("structure.mcr","A marked-content reference needs the MCR type.",modern ? "14.7.5.3" : "14.7.4.2");
            }
            var ns = file.Dictionary(d.Get("NS"));
            if (file.Resolve(d.Get("NS")) != null && (d.Get("NS") is not Reference || ns == null || !namespaces.Contains(ns)))
                Error("structure.namespace", "NS must reference a namespace in the root Namespaces array.");
            var (role, mappedNamespace) = MapRole(source, ns);
            if (file.Validating) CheckElement(d,role,mappedNamespace);
            if (file.Resolve(d.Get("Lang")) is { } lang)
                language = lang is byte[] ? PdfLanguage.Known(Decode(lang)) : "";
            if (file.Resolve(d.Get("PhoneticAlphabet")) != null) alphabet = file.Name(d.Get("PhoneticAlphabet"));
            List<PdfStructureElement> kids = [];
            if (file.Resolve(d.Get("K")) != null)
            {
                yield return new(d.Get("K"),d,page,language,alphabet,kids,owner);
                diagnosticObject = owner;
            }
            if (file.Resolve(d.Get("Pg")) == null) page = kids.FirstOrDefault(child => child.Page.HasValue)?.Page ?? page;
            var links = new List<int>();
            foreach (var edge in file.Array(d.Get("Ref")))
            {
                Charge();
                if (edge is Reference link && file.Dictionary(edge) is { } target)
                {
                    references.Add((diagnosticObject, target));
                    links.Add(link.Id);
                }
                else Error("structure.ref", "Ref must contain only references to structure elements.");
            }
            bool form = role == "Form" && mappedNamespace is PdfStructureElement.DefaultNamespace or PdfStructureElement.Pdf2Namespace;
            int revision=Natural(file.Resolve(d.Get("R"))) ?? 0;
            var (classRefs, attributes, explicitOwner, properties) = Attributes(d,form,revision);
            var field = form ? PrintField(attributes,explicitOwner) : null;
            if (field != null && kids.Any(k => k.ObjectReference?.Subtype == "Widget"))
            {
                if (file.Version == "2.0") Error("structure.printField.widget",
                    "A printed field consists of page content without a widget.","12.7.9");
                field = null;
            }
            if (field != null && page is int fieldPage) result.PrintFields.Add(fieldPage);
            string? Text(string key)
            {
                if (file.Resolve(d.Get(key)) is not { } value) return null;
                if (!file.Validating) return Decode(value);
                if (value is byte[] bytes)
                {
                    if ((textBudget -= bytes.Length) < 0) throw new InvalidDataException("PDF structure text limit.");
                    return file.CheckedText(bytes, owner: Number(d.Get(key)) ?? diagnosticObject);
                }
                Error("structure.text", $"Expected a text string in /{key}.");
                return null;
            }
            string? phoneme = Text("Phoneme");
            var element = new PdfStructureElement(role, Text("T") ?? "", language, Text("Alt") ?? "",
                Text("ActualText"), page, null, kids)
            {
                FirstContentPage = kids.FirstOrDefault(child => child.FirstContentPage.HasValue)?.FirstContentPage,
                Source = d, ObjectNumber = Number(raw), SourceRole = source, SourceNamespace = ns == null ? null : Decode(ns.Get("NS")),
                Namespace = mappedNamespace, Expansion = Text("E"), Phoneme = phoneme,
                PhoneticAlphabet = alphabet ?? (phoneme == null ? null : "ipa"),
                IdHex = file.Resolve(d.Get("ID")) is byte[] id ? Identifier(id) : null,
                References = links, Classes = classRefs.Select(item=>item.Name).ToArray(), Attributes = attributes, PrintField = field,
                Revision = revision, AttributeClasses = classRefs, UserProperties = properties
            };
            elements[d] = element;
            if (element.ObjectNumber is int objectNumber) result.Objects[objectNumber] = element;
            if (element.IdHex != null && !result.Ids.TryAdd(element.IdHex, element))
                Error("structure.duplicateId", "Structure element ID byte strings must be unique.");
            children.Add(element);
        }
    }
}
