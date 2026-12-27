using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.XmlData;

/// <summary>XML from outside the workbook. Nothing is fetched for it: a document type is refused, and so is nesting without an end.</summary>
static class XmlText
{
    /// <summary>The deepest elements may lie within each other, and the most characters a document has.</summary>
    const int MaxDepth = 200;
    const long MaxCharacters = 1L << 28;

    static readonly XmlReaderSettings Safe = new()
    {
        DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreProcessingInstructions = true, MaxCharactersInDocument = MaxCharacters,
    };

    /// <exception cref="FormatException">The text is no XML, or XML that is not read: with a document type, or nested too deep.</exception>
    public static XElement Read(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        text = text.TrimStart('\uFEFF');
        return Read(() => XmlReader.Create(new StringReader(text), Safe));
    }

    /// <summary>A document as a file or a page has it: it says itself what letters it is written in.</summary>
    /// <exception cref="FormatException">As for a text.</exception>
    public static XElement Read(byte[] document) => Read(() => XmlReader.Create(new MemoryStream(document, false), Safe));

    static XElement Read(Func<XmlReader> open)
    {
        try
        {
            using (var reader = open())
            {
                while (reader.Read())
                {
                    if (reader.Depth > MaxDepth)
                        throw new FormatException("The XML is nested too deep.");
                }
            }
            using var again = open();
            return XDocument.Load(again).Root ?? throw new FormatException("The XML has no element.");
        }
        catch (XmlException e)
        {
            throw new FormatException("This is no XML that can be read: " + e.Message, e);
        }
    }
}

/// <summary>An element or attribute a schema describes: what a cell or a table's column can be bound to.</summary>
/// <param name="Declaration">Where the schema says what it holds; null for what is known by its name alone.</param>
/// <param name="Schema">The schema the declaration stands in.</param>
/// <param name="Repeats">Whether it may come more than once in the element around it.</param>
/// <param name="Required">Whether the schema asks for it where it stands, whatever it says of the sequence around it.</param>
/// <param name="Unplaced">Whether a value alone does not say where it belongs: the element is one of a choice, or of a sequence that comes several times with more than it.</param>
sealed record SchemaNode(XName Name, bool IsAttribute, XElement? Declaration, XElement? Schema, bool Repeats, bool Required, bool Unplaced = false)
{
    /// <summary>Whether an element without a value may say so (xsi:nil).</summary>
    public bool Nillable => (string?)Declaration?.Attribute("nillable") is "true" or "1";
}

/// <summary>What a piece of what an element may hold is.</summary>
enum PieceKind { Element, Any, Sequence, Choice, All }

/// <summary>A piece of what an element may hold, and how often it comes: an element, whatever comes, or several pieces one behind the other, one of them, or all in any order.</summary>
/// <param name="Most"><see cref="int.MaxValue"/> for as often as a document likes.</param>
sealed record Piece(PieceKind Kind, int Least, int Most, SchemaNode? Node, IReadOnlyList<Piece> Parts)
{
    /// <summary>Whether these are the names of all there is, in an order and number the piece allows.</summary>
    public bool IsMet(IReadOnlyList<XName> names)
    {
        var at = 0;
        return Takes(names, ref at) && at == names.Count;
    }

    /// <summary>
    /// Whether names stand in the order and number the piece asks for from a place on, which moves behind those it takes. A schema must not leave open which
    /// piece an element belongs to, so that none is tried twice.
    /// </summary>
    public bool Takes(IReadOnlyList<XName> names, ref int at)
    {
        for (var times = 0; times < Most; times++)
        {
            var before = at;
            if (!Once(names, ref at))
                return at == before && times >= Least;
            if (at == before)
                return true;
        }
        return true;
    }

    bool Once(IReadOnlyList<XName> names, ref int at)
    {
        switch (Kind)
        {
            case PieceKind.Element or PieceKind.Any:
                if (at >= names.Count || Kind == PieceKind.Element && names[at] != Node!.Name)
                    return false;
                at++;
                return true;
            case PieceKind.Sequence:
                foreach (var part in Parts)
                {
                    if (!part.Takes(names, ref at))
                        return false;
                }
                return true;
        }
        var open = Parts.ToList();
        for (var i = 0; i < open.Count;)
        {
            var before = at;
            if (!open[i].Takes(names, ref at) && at > before)
                return false;
            if (at == before)
            {
                i++;
                continue;
            }
            if (Kind == PieceKind.Choice)
                return true;
            open.RemoveAt(i);
            i = 0;
        }
        // What is left may be missing: all of it, or of a choice any.
        var end = at;
        return Kind == PieceKind.All ? open.TrueForAll(p => p.Takes([], ref end)) : open.Count == 0 || open.Exists(p => p.Takes([], ref end));
    }
}

/// <summary>
/// The schemas of an XML map as far as binding and reading need them (XML Schema Part 1 and 2: which elements and
/// attributes an element holds, how often, and of which type they are). What a schema names is looked up in the schemas
/// at hand; one it would have to fetch is not there.
/// </summary>
sealed partial class SchemaSet
{
    public const string Xsd = "http://www.w3.org/2001/XMLSchema";

    /// <summary>How far types, groups and references lead on from each other before a schema is taken to run in a circle.</summary>
    const int MaxSteps = 64;

    readonly List<XElement> schemas;
    readonly Dictionary<(string Kind, XName Name), (XElement Declaration, XElement Schema)> named = [];

    /// <param name="schemas">The schema elements, the map's own first.</param>
    public SchemaSet(IEnumerable<XElement> schemas)
    {
        this.schemas = [.. schemas.Where(s => s.Name == XName.Get("schema", Xsd))];
        foreach (var schema in this.schemas)
        {
            foreach (var element in schema.Elements().Where(e => e.Name.NamespaceName == Xsd && (string?)e.Attribute("name") is { Length: > 0 }))
            {
                if (Named((string)element.Attribute("name")!, Target(schema)) is { } name)
                    named.TryAdd((element.Name.LocalName, name), (element, schema));
            }
        }
    }

    static string Target(XElement schema) => (string?)schema.Attribute("targetNamespace") ?? "";

    static XName? Named(string name, string space)
    {
        try { return XName.Get(name.Trim(), space); }
        catch (XmlException) { return null; }
        catch (ArgumentException) { return null; }
    }

    /// <summary>The elements a document can begin with: those that stand by themselves, in the order they are written.</summary>
    public IEnumerable<SchemaNode> Roots =>
        schemas.SelectMany(s => s.Elements(XName.Get("element", Xsd)).Select(e => (Element: e, Schema: s)))
            .Select(p => Named((string?)p.Element.Attribute("name") ?? "", Target(p.Schema)) is { } name ? new SchemaNode(name, false, p.Element, p.Schema, false, true) : null).OfType<SchemaNode>();

    /// <summary>A name as an attribute of a schema gives it (type="xs:date"): with the namespace its prefix stands for.</summary>
    static XName? Resolved(XElement at, string? text)
    {
        if (string.IsNullOrWhiteSpace(text))
            return null;
        text = text.Trim();
        var colon = text.IndexOf(':');
        var space = colon < 0 ? at.GetDefaultNamespace() : at.GetNamespaceOfPrefix(text[..colon]);
        return space == null ? null : Named(text[(colon + 1)..], space.NamespaceName);
    }

    (XElement Declaration, XElement Schema)? Find(string kind, XName? name) => name != null && named.TryGetValue((kind, name), out var found) ? found : null;

    // ---------------------------------------------------------------- what an element holds

    /// <summary>What the schemas say of the inside of an element.</summary>
    /// <param name="Whole">The order and number of its elements; null for none.</param>
    /// <param name="Nodes">Its attributes and then its elements, each once.</param>
    /// <param name="TakesAttributes">Whether it may have attributes the schema does not name.</param>
    /// <param name="IsOpen">Whether the schema says nothing of it: it may hold whatever a document likes.</param>
    public sealed record Inside(Piece? Whole, List<SchemaNode> Nodes, bool TakesAttributes = false, bool IsOpen = false);

    static readonly Inside Nothing = new(null, []);

    readonly Dictionary<XElement, Inside> insides = [];

    /// <summary>Pieces read for one element, so that groups that name each other come to an end.</summary>
    int pieces;

    const int MostPieces = 10_000;

    /// <summary>The attributes and then the elements that an element holds, each once.</summary>
    public List<SchemaNode> Content(SchemaNode node) => Of(node).Nodes;

    public Inside Of(SchemaNode node)
    {
        if (node is not { IsAttribute: false, Declaration: { } declaration, Schema: { } schema })
            return Nothing;
        if (insides.TryGetValue(declaration, out var known))
            return known;
        var (attributes, elements) = (new List<SchemaNode>(), new List<SchemaNode>());
        var named = Find("complexType", Resolved(declaration, (string?)declaration.Attribute("type")));
        var (type, home) = declaration.Element(XName.Get("complexType", Xsd)) is { } own ? (own, schema) : (named?.Declaration, named?.Schema);
        pieces = 0;
        var whole = type == null ? null : Held(type, home!, 0, attributes);
        if (whole != null)
            List(whole, false, false, elements);
        var isOpen = pieces >= MostPieces || type == null && declaration.Element(XName.Get("simpleType", Xsd)) == null && TypeOf(node) == "anyType";
        // What a restriction says of an attribute counts, and not what its base does.
        var inside = new Inside(whole, [.. attributes.GroupBy(a => a.Name).Select(g => g.Last()),
            // An element that several places of a type name comes more than once.
            .. elements.GroupBy(n => n.Name).Select(g => g.Skip(1).Any() ? g.First() with { Repeats = true, Unplaced = true } : g.First())],
            type?.Descendants(XName.Get("anyAttribute", Xsd)).Any() == true, isOpen);
        insides.Add(declaration, inside);
        return inside;
    }

    static int Times(XElement piece, string name) => (string?)piece.Attribute(name) is not { } text ? 1
        : text.Trim() == "unbounded" ? int.MaxValue : int.TryParse(text, NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite, CultureInfo.InvariantCulture, out var times) ? times
        : text.AsSpan().Trim().IndexOfAnyExceptInRange('0', '9') < 0 ? int.MaxValue : 1;

    /// <summary>What a type, or what adds to one, holds; its attributes are put into the list.</summary>
    Piece? Held(XElement part, XElement schema, int depth, List<SchemaNode> attributes)
    {
        Piece? held = null;
        if (depth > MaxSteps)
            return null;
        foreach (var child in part.Elements().Where(e => e.Name.NamespaceName == Xsd))
        {
            switch (child.Name.LocalName)
            {
                case "sequence" or "all" or "choice" or "group":
                    held = Read(child, schema, depth + 1);
                    break;
                case "attribute" when (string?)child.Attribute("use") != "prohibited" && attributes.Count < MostPieces:
                    if (Declared(child, schema, "attributeFormDefault") is { } attribute)
                        attributes.Add(attribute with { Required = (string?)child.Attribute("use") == "required" });
                    break;
                case "attributeGroup" when attributes.Count < MostPieces && Find("attributeGroup", Resolved(child, (string?)child.Attribute("ref"))) is { } more:
                    Held(more.Declaration, more.Schema, depth + 1, attributes);
                    break;
                case "complexContent" or "simpleContent":
                    held = Held(child, schema, depth + 1, attributes);
                    break;
                case "extension" or "restriction":
                    // An extension adds to what its base holds; a restriction writes all it holds anew, but for the attributes.
                    var under = Find("complexType", Resolved(child, (string?)child.Attribute("base"))) is { } from ? Held(from.Declaration, from.Schema, depth + 1, attributes) : null;
                    var own = Held(child, schema, depth + 1, attributes);
                    held = under == null || child.Name.LocalName == "restriction" ? own : own == null ? under : new Piece(PieceKind.Sequence, 1, 1, null, [under, own]);
                    break;
            }
        }
        return held;
    }

    Piece? Read(XElement at, XElement schema, int depth)
    {
        if (depth > MaxSteps || ++pieces >= MostPieces)
            return null;
        var (least, most) = (Times(at, "minOccurs"), Times(at, "maxOccurs"));
        switch (at.Name.LocalName)
        {
            case "element":
                return Declared(at, schema, "elementFormDefault") is { } element ? new Piece(PieceKind.Element, least, most, element, []) : null;
            case "any":
                return new Piece(PieceKind.Any, least, most, null, []);
            case "group":
                var held = Find("group", Resolved(at, (string?)at.Attribute("ref"))) is { } group
                    && group.Declaration.Elements().FirstOrDefault(e => e.Name.NamespaceName == Xsd && e.Name.LocalName is "sequence" or "all" or "choice") is { } body ? Read(body, group.Schema, depth + 1) : null;
                return held == null ? null : held with { Least = least, Most = most };
            case var name and ("sequence" or "all" or "choice"):
                return new Piece(name == "choice" ? PieceKind.Choice : name == "all" ? PieceKind.All : PieceKind.Sequence, least, most, null,
                    [.. at.Elements().Where(e => e.Name.NamespaceName == Xsd).Select(e => Read(e, schema, depth + 1)).OfType<Piece>()]);
        }
        return null;
    }

    static void List(Piece piece, bool repeats, bool unplaced, List<SchemaNode> elements)
    {
        repeats |= piece.Most > 1;
        if (piece.Node is { } node)
            elements.Add(node with { Repeats = repeats, Required = piece.Least > 0, Unplaced = unplaced });
        // Of several elements that come again and again together no cell tells which belong to each other.
        unplaced |= piece.Kind == PieceKind.Choice || piece.Most > 1 && piece.Parts is not [{ Kind: PieceKind.Element }];
        foreach (var part in piece.Parts)
            List(part, repeats, unplaced, elements);
    }

    /// <summary>What an element or attribute within a type is called, and where it is declared.</summary>
    SchemaNode? Declared(XElement declaration, XElement schema, string forms)
    {
        var kind = declaration.Name.LocalName;
        if ((string?)declaration.Attribute("ref") is { } reference)
        {
            var name = Resolved(declaration, reference);
            return name == null ? null : Find(kind, name) is { } found ? new SchemaNode(name, kind == "attribute", found.Declaration, found.Schema, false, false) : new SchemaNode(name, kind == "attribute", null, null, false, false);
        }
        var qualified = ((string?)declaration.Attribute("form") ?? (string?)schema.Attribute(forms)) == "qualified";
        return Named((string?)declaration.Attribute("name") ?? "", qualified ? Target(schema) : "") is { } own ? new SchemaNode(own, kind == "attribute", declaration, schema, false, false) : null;
    }

    // ---------------------------------------------------------------- types

    /// <summary>
    /// The type of what an element or attribute holds itself, by its name in the schema language ("date", "unsignedInt"):
    /// a type of the schema's own is traced to the one it is made of, a list to that of its items, a choice of several to the first of
    /// them (measured). Null for an element that holds none but others.
    /// </summary>
    public string? TypeOf(SchemaNode node)
    {
        if (node.Declaration is not { } declaration || node.Schema == null)
            return "string";
        if (declaration.Element(XName.Get("simpleType", Xsd)) is { } simple)
            return Simple(simple, 0);
        if (declaration.Element(XName.Get("complexType", Xsd)) is { } complex)
            return Complex(complex, 0);
        return (string?)declaration.Attribute("type") is { } type ? Type(Resolved(declaration, type), 0) : "anyType";
    }

    string? Type(XName? name, int depth)
    {
        if (name == null || depth > MaxSteps)
            return "string";
        if (name.NamespaceName == Xsd)
            return name.LocalName == "anySimpleType" ? "anyType" : name.LocalName;
        return Find("simpleType", name) is { } simple ? Simple(simple.Declaration, depth + 1) : Find("complexType", name) is { } complex ? Complex(complex.Declaration, depth + 1) : "string";
    }

    string? Simple(XElement type, int depth)
    {
        if (depth > MaxSteps)
            return "string";
        if (type.Element(XName.Get("list", Xsd)) is { } list)
            return (string?)list.Attribute("itemType") is { } item ? Type(Resolved(list, item), depth + 1) : list.Element(XName.Get("simpleType", Xsd)) is { } one ? Simple(one, depth + 1) : "string";
        if (type.Element(XName.Get("union", Xsd)) is { } union)
            return ((string?)union.Attribute("memberTypes"))?.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries) is [var first, ..] ? Type(Resolved(union, first), depth + 1)
                : union.Element(XName.Get("simpleType", Xsd)) is { } either ? Simple(either, depth + 1) : "string";
        if (type.Element(XName.Get("restriction", Xsd)) is not { } restriction)
            return "string";
        return (string?)restriction.Attribute("base") is { } made ? Type(Resolved(restriction, made), depth + 1)
            : restriction.Element(XName.Get("simpleType", Xsd)) is { } inner && depth < MaxSteps ? Simple(inner, depth + 1) : "string";
    }

    string? Complex(XElement type, int depth)
    {
        if (type.Element(XName.Get("simpleContent", Xsd))?.Elements().FirstOrDefault(e => e.Name.LocalName is "extension" or "restriction") is { } content)
            return Type(Resolved(content, (string?)content.Attribute("base")), depth + 1);
        // An element with others among its text is bound to no cell (measured).
        return null;
    }

    // ---------------------------------------------------------------- a schema from a document

    /// <summary>What a document shows of an element: the values it had, and what it held, in the order it came.</summary>
    sealed class Seen
    {
        public string? Type;
        public bool Repeats, Mixed, HasText;
        public readonly List<(XName Name, Seen Seen)> Attributes = [], Elements = [];
    }

    /// <summary>
    /// A schema a document fits, as Excel makes one where it gets a document without a schema: an element that comes
    /// more than once within another repeats, and what all its values are is its type (measured: 1 and 01 are integer, 1.0
    /// and 1e5 double, true boolean, 2026-01-31 date, 10:30:00 time, 2026-01-31T10:30:00 dateTime, all others, .5 among them, and
    /// what is empty somewhere string). None has to be there. Where elements come in turns (x y x), the whole sequence repeats,
    /// and so does all in it.
    /// </summary>
    public static List<XElement> Of(XElement document)
    {
        var root = new Seen();
        Look(document, root);
        // Each namespace has a schema of its own; an element of another namespace is referred to there.
        var schemas = new Dictionary<string, XElement>(StringComparer.Ordinal);
        XNamespace xsd = Xsd;
        XElement Schema(string space)
        {
            if (schemas.TryGetValue(space, out var known))
                return known;
            var made = new XElement(xsd + "schema", new XAttribute(XNamespace.Xmlns + "xsd", Xsd), space.Length > 0 ? new XAttribute("targetNamespace", space) : null);
            schemas.Add(space, made);
            return made;
        }
        var main = document.Name.NamespaceName;
        Schema(main).Add(Written(document.Name, root, main));
        // A schema names the others it refers to, and at last itself, by prefixes of its own (ns0, ns1).
        foreach (var (space, schema) in schemas)
        {
            var (used, number) = (schema.Descendants().Select(e => e.Annotation<XName>()?.NamespaceName).ToHashSet(), 0);
            var others = schemas.Keys.Where(s => s != space && used.Contains(s)).ToList();
            foreach (var named in others.Append(space).Where(s => s.Length > 0))
                schema.Add(new XAttribute(XNamespace.Xmlns + $"ns{(number++).ToString(CultureInfo.InvariantCulture)}", named));
            schema.ReplaceNodes(others.Select(o => new XElement(xsd + "import", o.Length > 0 ? new XAttribute("namespace", o) : null)), schema.Elements(xsd + "element"), schema.Elements(xsd + "attribute"));
        }
        // References are written with the prefixes their schema has now.
        foreach (var (at, name) in schemas.Values.SelectMany(s => s.Descendants()).Select(e => (e, e.Annotation<XName>())).Where(p => p.Item2 != null).ToList())
            at.SetAttributeValue("ref", (at.GetPrefixOfNamespace(name!.Namespace) is { } prefix ? prefix + ":" : "") + name.LocalName);
        // Elements that hold nothing have an end of their own there.
        foreach (var bare in schemas.Values.SelectMany(s => s.Descendants()).Where(e => e.IsEmpty))
            bare.Value = "";
        return [.. schemas.Values];

        // The declaration of an element: one of the schema's own, or one within another element, which has an order of its attributes as well (measured).
        XElement Written(XName name, Seen seen, string within, XAttribute?[]? times = null)
        {
            var isPlain = seen.Elements.Count == 0 && seen.Attributes.Count == 0;
            var element = new XElement(xsd + "element", times, new XAttribute("nillable", "true"), isPlain ? new XAttribute("type", "xsd:" + (seen.Type ?? "string")) : null, new XAttribute("name", name.LocalName),
                times == null ? null : new XAttribute("form", within.Length > 0 ? "qualified" : "unqualified"));
            if (isPlain)
                return element;
            var type = new XElement(xsd + "complexType");
            element.Add(type);
            var attributes = seen.Attributes.Select(a => Attribute(a.Name, a.Seen)).ToList();
            if (seen.Elements.Count == 0)
            {
                type.Add(seen.HasText ? new XElement(xsd + "simpleContent", new XElement(xsd + "extension", new XAttribute("base", "xsd:" + (seen.Type ?? "string")), attributes)) : attributes);
                return element;
            }
            var list = new XElement(xsd + "sequence", new XAttribute("minOccurs", "0"), seen.Mixed ? new XAttribute("maxOccurs", "unbounded") : null);
            foreach (var (child, inner) in seen.Elements)
            {
                XAttribute?[] often = [new("minOccurs", "0"), inner.Repeats ? new("maxOccurs", "unbounded") : null];
                if (child.NamespaceName == within)
                {
                    list.Add(Written(child, inner, within, often));
                    continue;
                }
                // What an element of another namespace holds is written first, and so are the schemas of what is in it.
                var (whole, made) = (Written(child, inner, child.NamespaceName), new XElement(xsd + "element", often));
                var other = Schema(child.NamespaceName);
                if (!other.Elements(xsd + "element").Any(e => (string?)e.Attribute("name") == child.LocalName))
                    other.Add(whole);
                made.AddAnnotation(child);
                list.Add(made);
            }
            type.Add(list, attributes);
            return element;
        }

        XElement Attribute(XName name, Seen seen)
        {
            if (name.NamespaceName.Length == 0)
                return new XElement(xsd + "attribute", new XAttribute("name", name.LocalName), new XAttribute("form", "unqualified"), new XAttribute("type", "xsd:" + (seen.Type ?? "string")));
            var other = Schema(name.NamespaceName);
            if (!other.Elements(xsd + "attribute").Any(e => (string?)e.Attribute("name") == name.LocalName))
                other.Add(new XElement(xsd + "attribute", new XAttribute("name", name.LocalName), new XAttribute("type", "xsd:" + (seen.Type ?? "string"))));
            var made = new XElement(xsd + "attribute");
            made.AddAnnotation(name);
            return made;
        }
    }

    static void Look(XElement element, Seen seen)
    {
        foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.Namespace != XNamespace.Xml && a.Name.NamespaceName != "http://www.w3.org/2001/XMLSchema-instance"))
            Add(seen.Attributes, attribute.Name).Type = Common(Known(seen.Attributes, attribute.Name), attribute.Value);
        if (!element.HasElements)
        {
            seen.Type = Common(seen.Type, element.Value);
            seen.HasText |= element.Value.Length > 0;
        }
        var here = new HashSet<XName>();
        XName? before = null;
        foreach (var child in element.Elements())
        {
            var inner = Add(seen.Elements, child.Name);
            if (!here.Add(child.Name))
            {
                inner.Repeats = true;
                seen.Mixed |= before != child.Name;
            }
            before = child.Name;
            Look(child, inner);
        }

        static Seen Add(List<(XName Name, Seen Seen)> list, XName name)
        {
            if (list.Find(l => l.Name == name).Seen is { } known)
                return known;
            var made = new Seen();
            list.Add((name, made));
            return made;
        }

        static string? Known(List<(XName Name, Seen Seen)> list, XName name) => list.Find(l => l.Name == name).Seen?.Type;
    }

    /// <summary>The type that holds a value beside those that came before it; a whole number among others is one of them.</summary>
    static string Common(string? before, string value)
    {
        var type = XmlValue.TypeOf(value);
        return before == null || before == type ? type : (before, type) is ("integer", "double") or ("double", "integer") ? "double"
            : (before, type) is ("boolean", "integer") or ("integer", "boolean") && value.Trim() is "0" or "1" or "true" or "false" ? "boolean" : "string";
    }
}
