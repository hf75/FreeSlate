namespace FreeSlate.Pdf;

/// <summary>14.7. Which elements of the structure tree the content of the pages belongs to, for reading them.</summary>
sealed class ContentTags
{
    readonly PdfFile file;
    readonly PdfFile.PlannedObjects objects;
    readonly Reference root;
    readonly Dictionary<int,object?> parents;
    readonly Dictionary<Dict,string> roles = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<Dict,Dict> blocks = new(ReferenceEqualityComparer.Instance);

    ContentTags(PdfFile file,Reference root,Dictionary<int,object?> parents) =>
        (this.file,this.root,this.parents,objects) = (file,root,parents,new(file,file.CreateWholePlan()));

    /// <summary>Null for a document without tags.</summary>
    internal static ContentTags? Of(PdfFile file,IEnumerable<(object? Key,object? Value)> pairs)
    {
        if (file.Catalog.Get("StructTreeRoot") is not Reference root || file.Dictionary(root) is not { Stream:null }) return null;
        var parents = new Dictionary<int,object?>();
        foreach (var (key,value) in pairs)
            if (file.Resolve(key) is double number && number is >= 0 and <= int.MaxValue && number == Math.Floor(number)) parents.TryAdd((int)number,value);
        return new(file,root,parents);
    }

    /// <summary>The element that a piece of content is a part of.</summary>
    /// <param name="page">The dictionary of the page that is read.</param>
    internal Dict? Element(ContentTrace.Part? part,Dict page)
    {
        for (; part != null; part = part.Outer)
        {
            // 14.8.2.2. What is only there for the look of the page belongs to nothing.
            if (part.Tag == "Artifact") return null;
            if (part.Content is not int number) continue;
            var owner = part.Run.Caller == null ? page : part.Run.Owner!;
            if (objects.Natural(owner.Get("StructParents")) is not int key || !parents.TryGetValue(key,out var list)) return null;
            var entries = file.Array(list);
            return (uint)number < entries.Length ? Known(entries[number]) : null;
        }
        return null;
    }

    Dict? Known(object? raw) => file.Dictionary(raw) is { Stream:null } d && d.Get("S") != null ? d : null;

    internal string Role(Dict element)
    {
        if (roles.TryGetValue(element,out var known)) return known;
        return roles[element] = PdfFile.StructureEditor.Role(objects,root,file.Name(element.Get("S")),file.Dictionary(element.Get("NS")));
    }

    internal Dict? Parent(Dict element) => Known(element.Get("P"));

    /// <summary>The element with a name of its own that something is a part of, whatever role stands behind the name.</summary>
    internal object? Within(Dict element,string name)
    {
        var at = element;
        for (int i = 0; i < 64 && Parent(at) is { } parent; i++)
        {
            if (file.Name(parent.Get("S")) == name) return at.Get("P") is Reference own ? own : parent;
            at = parent;
        }
        return null;
    }

    static bool Inline(string role) => role is "Span" or "Quote" or "Reference" or "BibEntry" or "Code" or "Link" or "Annot" or "Em" or "Strong" or "Sub" or "Formula" or
        "Ruby" or "RB" or "RT" or "RP" or "Warichu" or "WT" or "WP" or "NonStruct" or "Private";

    static bool Container(string role) => role is "Document" or "DocumentFragment" or "Part" or "Art" or "Sect" or "Div" or "Aside";

    /// <summary>The paragraph, the heading or the cell that an element is a part of.</summary>
    internal Dict Block(Dict element)
    {
        if (blocks.TryGetValue(element,out var known)) return known;
        var at = element;
        for (int i = 0; i < 64 && Inline(Role(at)) && Parent(at) is { } parent && !Container(Role(parent)); i++) at = parent;
        return blocks[element] = at;
    }

    readonly Dictionary<Dict,(Dict? First,Dictionary<Dict,Dict> Next)> orders = new(ReferenceEqualityComparer.Instance);

    // The first element that one holds, and which of them follows which.
    (Dict? First,Dictionary<Dict,Dict> Next) Order(Dict parent)
    {
        if (orders.TryGetValue(parent,out var known)) return known;
        Dict[] kids = [.. file.Array(parent.Get("K")).Select(Known).OfType<Dict>()];
        var next = new Dictionary<Dict,Dict>(ReferenceEqualityComparer.Instance);
        for (int i = 1; i < kids.Length; i++) next.TryAdd(kids[i-1],kids[i]);
        return orders[parent] = (kids.FirstOrDefault(),next);
    }

    /// <summary>14.8.4.8.3. The row of a table right behind another one, also if a part of the table ends between them.</summary>
    internal Dict? Next(Dict row)
    {
        if (Parent(row) is not { } parent) return null;
        if (Order(parent).Next.TryGetValue(row,out var next)) return next;
        return Role(parent) is "THead" or "TBody" or "TFoot" && Parent(parent) is { } table && Order(table).Next.TryGetValue(parent,out var part) ? Order(part).First : null;
    }

    /// <summary>The nearest element with one of some roles that holds this one.</summary>
    internal Dict? Around(Dict element,params ReadOnlySpan<string> wanted)
    {
        var at = element;
        for (int i = 0; i < 64 && at != null; i++,at = Parent(at))
            if (wanted.Contains(Role(at))) return at;
        return null;
    }
}
