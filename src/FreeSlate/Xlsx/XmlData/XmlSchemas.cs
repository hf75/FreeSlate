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
/// <param name="Required">Whether the element around it has to have it.</param>
/// <param name="Loose">Whether it may stand anywhere among the others, and not only where the schema lists it.</param>
sealed record SchemaNode(XName Name, bool IsAttribute, XElement? Declaration, XElement? Schema, bool Repeats, bool Required, bool Loose = false);

/// <summary>
/// The schemas of an XML map as far as binding and reading need them (XML Schema Part 1 and 2: which elements and
/// attributes an element holds, how often, and of which type they are). What a schema names is looked up in the schemas
/// at hand; one it would have to fetch is not there.
/// </summary>
sealed class SchemaSet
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

    /// <summary>The attributes and then the elements that an element holds, each once.</summary>
    public List<SchemaNode> Content(SchemaNode node)
    {
        var (attributes, elements) = (new List<SchemaNode>(), new List<SchemaNode>());
        if (node is { IsAttribute: false, Declaration: { } declaration, Schema: { } schema })
        {
            if (declaration.Element(XName.Get("complexType", Xsd)) is { } type)
                Walk(type, schema, false, true, false, 0, attributes, elements);
            else if (Find("complexType", Resolved(declaration, (string?)declaration.Attribute("type"))) is { } known)
                Walk(known.Declaration, known.Schema, false, true, false, 0, attributes, elements);
        }
        return [.. Once(attributes), .. Once(elements)];
    }

    /// <summary>An element that several places of a type name comes more than once.</summary>
    static IEnumerable<SchemaNode> Once(List<SchemaNode> nodes) =>
        nodes.GroupBy(n => n.Name).Select(g => g.Skip(1).Any() && !g.First().IsAttribute ? g.First() with { Repeats = true, Loose = true } : g.First());

    static bool Many(XElement particle) => (string?)particle.Attribute("maxOccurs") is { } most && most.Trim() is not ("0" or "1");

    static bool Never(XElement particle) => (string?)particle.Attribute("maxOccurs") is { } most && most.Trim() == "0";

    static bool Optional(XElement particle) => (string?)particle.Attribute("minOccurs") is { } least && least.Trim() == "0";

    void Walk(XElement part, XElement schema, bool repeats, bool required, bool loose, int depth, List<SchemaNode> attributes, List<SchemaNode> elements)
    {
        if (depth > MaxSteps || elements.Count > 10_000 || attributes.Count > 10_000)
            return;
        foreach (var child in part.Elements().Where(e => e.Name.NamespaceName == Xsd))
        {
            switch (child.Name.LocalName)
            {
                case "element" when !Never(child):
                    if (Declared(child, schema, "elementFormDefault") is { } element)
                        elements.Add(element with { Repeats = repeats || Many(child), Required = required && !Optional(child), Loose = loose });
                    break;
                case "sequence" or "all" or "choice" when !Never(child):
                    // Of a choice none has to be there.
                    Walk(child, schema, repeats || Many(child), required && !Optional(child) && child.Name.LocalName != "choice", loose || Many(child) || child.Name.LocalName != "sequence", depth + 1, attributes, elements);
                    break;
                case "group" when Find("group", Resolved(child, (string?)child.Attribute("ref"))) is { } group:
                    Walk(group.Declaration, group.Schema, repeats || Many(child), required && !Optional(child), loose || Many(child), depth + 1, attributes, elements);
                    break;
                case "attribute" when (string?)child.Attribute("use") != "prohibited":
                    if (Declared(child, schema, "attributeFormDefault") is { } attribute)
                        attributes.Add(attribute with { Required = (string?)child.Attribute("use") == "required" });
                    break;
                case "attributeGroup" when Find("attributeGroup", Resolved(child, (string?)child.Attribute("ref"))) is { } more:
                    Walk(more.Declaration, more.Schema, repeats, required, loose, depth + 1, attributes, elements);
                    break;
                case "complexContent" or "simpleContent":
                    Walk(child, schema, repeats, required, loose, depth + 1, attributes, elements);
                    break;
                case "extension" or "restriction":
                    // An extension adds to what its base holds; a restriction writes all it holds anew, but for the attributes.
                    if (Find("complexType", Resolved(child, (string?)child.Attribute("base"))) is { } from)
                        Walk(from.Declaration, from.Schema, repeats, required, loose, depth + 1, attributes, child.Name.LocalName == "extension" ? elements : []);
                    Walk(child, schema, repeats, required, loose, depth + 1, attributes, elements);
                    break;
            }
        }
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
        return (string?)type.Attribute("mixed") is "true" or "1" ? "string" : null;
    }

    /// <summary>Whether an element may hold others the schema does not name (any), or is of no type at all.</summary>
    public bool IsOpen(SchemaNode node)
    {
        if (node.Declaration is not { } declaration)
            return true;
        var type = declaration.Element(XName.Get("complexType", Xsd));
        if (type == null && Resolved(declaration, (string?)declaration.Attribute("type")) is { } name)
            type = Find("complexType", name)?.Declaration;
        return type?.Descendants().Any(e => e.Name.NamespaceName == Xsd && e.Name.LocalName is "any" or "anyAttribute") == true
            || type == null && declaration.Element(XName.Get("simpleType", Xsd)) == null && TypeOf(node) == "anyType";
    }

    /// <summary>Whether what it holds is a list, or one of several types: a value that is none of <see cref="TypeOf"/> may be right then.</summary>
    public bool IsMany(SchemaNode node) => SimpleOf(node) is { } type && type.Elements().Any(e => e.Name.NamespaceName == Xsd && e.Name.LocalName is "list" or "union");

    XElement? SimpleOf(SchemaNode node) => node.Declaration?.Element(XName.Get("simpleType", Xsd))
        ?? (node.Declaration is { } declaration && Find("simpleType", Resolved(declaration, (string?)declaration.Attribute("type"))) is { } known ? known.Declaration : null);

    /// <summary>The values a type lists; none where it lists none.</summary>
    public List<string> Choices(SchemaNode node) =>
        SimpleOf(node)?.Element(XName.Get("restriction", Xsd))?.Elements(XName.Get("enumeration", Xsd)).Select(e => (string?)e.Attribute("value") ?? "").ToList() ?? [];

    // ---------------------------------------------------------------- a schema from a document

    /// <summary>What a document shows of an element: the values it had, and what it held, in the order it came.</summary>
    sealed class Seen
    {
        public string? Type;
        public bool Repeats, Mixed;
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
            var made = new XElement(xsd + "schema", new XAttribute(XNamespace.Xmlns + "xsd", Xsd), space.Length > 0 ? new XAttribute("targetNamespace", space) : null,
                space.Length > 0 ? new XAttribute(XNamespace.Xmlns + "ns0", space) : null, new XAttribute("xmlns", ""));
            schemas.Add(space, made);
            return made;
        }
        var main = document.Name.NamespaceName;
        Schema(main).Add(Written(document.Name, root, main));
        foreach (var (space, schema) in schemas)
        {
            var number = 0;
            foreach (var other in schemas.Keys.Where(s => s != space && s.Length > 0))
            {
                schema.Add(new XAttribute(XNamespace.Xmlns + $"ns{(++number).ToString(CultureInfo.InvariantCulture)}", other));
                schema.AddFirst(new XElement(xsd + "import", new XAttribute("namespace", other)));
            }
        }
        // References are written with the prefixes their schema has now.
        foreach (var (at, name) in schemas.Values.SelectMany(s => s.Descendants()).Select(e => (e, e.Annotation<XName>())).Where(p => p.Item2 != null).ToList())
            at.SetAttributeValue("ref", (at.GetPrefixOfNamespace(name!.Namespace) is { } prefix ? prefix + ":" : "") + name.LocalName);
        return [.. schemas.Values];

        XElement Written(XName name, Seen seen, string within)
        {
            var element = new XElement(xsd + "element", new XAttribute("nillable", "true"), new XAttribute("name", name.LocalName));
            if (seen.Elements.Count == 0 && seen.Attributes.Count == 0)
            {
                element.Add(new XAttribute("type", "xsd:" + (seen.Type ?? "string")));
                return element;
            }
            var type = new XElement(xsd + "complexType");
            element.Add(type);
            var attributes = seen.Attributes.Select(a => Attribute(a.Name, a.Seen, within)).ToList();
            if (seen.Elements.Count == 0)
            {
                type.Add(new XElement(xsd + "simpleContent", new XElement(xsd + "extension", new XAttribute("base", "xsd:" + (seen.Type ?? "string")), attributes)));
                return element;
            }
            var list = new XElement(xsd + "sequence", new XAttribute("minOccurs", "0"), seen.Mixed ? new XAttribute("maxOccurs", "unbounded") : null);
            foreach (var (child, inner) in seen.Elements)
            {
                XElement made;
                if (child.NamespaceName == within)
                {
                    made = Written(child, inner, within);
                    made.Add(new XAttribute("form", within.Length > 0 ? "qualified" : "unqualified"));
                }
                else
                {
                    var other = Schema(child.NamespaceName);
                    if (!other.Elements(xsd + "element").Any(e => (string?)e.Attribute("name") == child.LocalName))
                        other.Add(Written(child, inner, child.NamespaceName));
                    made = new XElement(xsd + "element");
                    made.AddAnnotation(child);
                }
                made.Add(new XAttribute("minOccurs", "0"), inner.Repeats ? new XAttribute("maxOccurs", "unbounded") : null);
                list.Add(made);
            }
            type.Add(list, attributes);
            return element;
        }

        XElement Attribute(XName name, Seen seen, string within)
        {
            if (name.NamespaceName.Length == 0)
                return new XElement(xsd + "attribute", new XAttribute("name", name.LocalName), new XAttribute("form", "unqualified"), new XAttribute("type", "xsd:" + (seen.Type ?? "string")));
            if (name.NamespaceName == within)
                return new XElement(xsd + "attribute", new XAttribute("name", name.LocalName), new XAttribute("form", "qualified"), new XAttribute("type", "xsd:" + (seen.Type ?? "string")));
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
            seen.Type = Common(seen.Type, element.Value);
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
