using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Mashup;

/// <summary>A property of a type a service describes.</summary>
/// <param name="Name">Its name.</param>
/// <param name="Type">The type of the value, or of one of its values.</param>
/// <param name="IsCollection">Whether it holds several.</param>
/// <param name="IsNullable">Whether it may hold nothing.</param>
/// <param name="IsLink">Whether it leads to other entities, which have an address of their own.</param>
sealed record ODataProperty(string Name, string Type, bool IsCollection, bool IsNullable, bool IsLink);

/// <summary>A function a service offers.</summary>
sealed record ODataFunction(string Name, IReadOnlyList<ODataProperty> Parameters, ODataProperty? Result);

/// <summary>
/// What a service of the protocol OData says of its data ($metadata, the Common Schema Definition Language in XML, of versions
/// 3 and 4): types with their properties and keys, sets of entities, single ones, and functions. Names of types are whole:
/// the namespace, a point, the name.
/// </summary>
sealed class ODataModel
{
    readonly Dictionary<string, XElement> types = new(StringComparer.Ordinal);
    readonly Dictionary<string, string> namespaces = new(StringComparer.Ordinal);
    readonly Dictionary<string, (string Type, bool IsSet)> sources = new(StringComparer.Ordinal);
    readonly List<XElement> associations = [];
    readonly List<(XElement Element, string Name)> functions = [];
    readonly List<XElement> imports = [];

    /// <summary>A service that says nothing.</summary>
    public static ODataModel Empty { get; } = new();

    ODataModel() { }

    /// <exception cref="XmlException">The bytes are no XML.</exception>
    public static ODataModel Read(byte[] bytes)
    {
        using var reader = XmlReader.Create(new MemoryStream(bytes), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreWhitespace = true, IgnoreProcessingInstructions = true });
        var model = new ODataModel();
        var schemas = (XDocument.Load(reader).Root ?? throw new XmlException("The document is empty.")).Descendants().Where(e => e.Name.LocalName == "Schema").ToList();
        foreach (var schema in schemas)
        {
            var space = Said(schema, "Namespace") ?? "";
            if (Said(schema, "Alias") is { } alias)
                model.namespaces[alias] = space;
            foreach (var element in schema.Elements())
            {
                var name = Said(element, "Name") ?? "";
                switch (element.Name.LocalName)
                {
                    case "EntityType" or "ComplexType" or "EnumType" or "TypeDefinition":
                        model.types.TryAdd($"{space}.{name}", element);
                        break;
                    case "Association":
                        model.associations.Add(element);
                        break;
                    case "Function":
                        model.functions.Add((element, $"{space}.{name}"));
                        break;
                    case "EntityContainer":
                        foreach (var part in element.Elements())
                        {
                            if (part.Name.LocalName is "EntitySet" or "Singleton" && Said(part, "Name") is { } set)
                                model.sources.TryAdd(set, (Said(part, "EntityType") ?? Said(part, "Type") ?? "", part.Name.LocalName == "EntitySet"));
                            else if (part.Name.LocalName == "FunctionImport")
                                model.imports.Add(part);
                        }
                        break;
                }
            }
        }
        return model;
    }

    static string? Said(XElement element, string name) => (string?)element.Attribute(name);

    /// <summary>A name of a type with the namespace in the place of its alias.</summary>
    string Whole(string name) => name.LastIndexOf('.') is > 0 and var end && namespaces.TryGetValue(name[..end], out var space) ? space + name[end..] : name;

    XElement? Find(string type) => types.GetValueOrDefault(Whole(type));

    /// <summary>The type of the entities of a set or of a single one, and which of the two the name is; null for neither.</summary>
    public (string Type, bool IsSet)? Source(string name) => sources.TryGetValue(name, out var found) ? (Whole(found.Type), found.IsSet) : null;

    public bool IsType(string name) => name.StartsWith("Edm.", StringComparison.Ordinal) || Find(name) != null;

    /// <summary>Whether values of the type have properties.</summary>
    public bool HasProperties(string type) => Find(type)?.Name.LocalName is "EntityType" or "ComplexType";

    public bool IsEnum(string type) => Find(type)?.Name.LocalName == "EnumType";

    /// <summary>The type and those it is made of, the first of them first; one that is made of itself ends there.</summary>
    IEnumerable<XElement> Line(string type)
    {
        var line = new List<XElement>();
        for (var next = Find(type); next != null && !line.Contains(next); next = Said(next, "BaseType") is { } other ? Find(other) : null)
            line.Add(next);
        return line.AsEnumerable().Reverse();
    }

    /// <summary>Whether entities may have properties nobody described.</summary>
    public bool IsOpen(string type) => Line(type).Any(e => Said(e, "OpenType") == "true");

    /// <summary>The names of the properties that tell the entities apart.</summary>
    public IReadOnlyList<string> Key(string type) =>
        Line(type).Select(e => e.Elements().FirstOrDefault(k => k.Name.LocalName == "Key")).FirstOrDefault(k => k != null)?.Elements().Select(r => Said(r, "Name") ?? "").Where(n => n.Length > 0 && !n.Contains('/')).ToList() ?? [];

    public ODataProperty? Property(string type, string name) => Properties(type).FirstOrDefault(p => p.Name == name);

    /// <summary>The properties of a type, those of the type it is made of first.</summary>
    public IEnumerable<ODataProperty> Properties(string type)
    {
        foreach (var element in Line(type))
        {
            foreach (var part in element.Elements())
            {
                if (part.Name.LocalName is not ("Property" or "NavigationProperty") || Said(part, "Name") is not { } name)
                    continue;
                if (part.Name.LocalName == "NavigationProperty" && Said(part, "Type") == null)
                {
                    // Until version 3 the ends of an association tell where a property leads.
                    var relation = Whole(Said(part, "Relationship") ?? "");
                    var end = associations.Where(a => relation.EndsWith("." + Said(a, "Name"), StringComparison.Ordinal)).Elements().FirstOrDefault(e => e.Name.LocalName == "End" && Said(e, "Role") == Said(part, "ToRole"));
                    yield return new(name, Whole(end == null ? "" : Said(end, "Type") ?? ""), end != null && Said(end, "Multiplicity") == "*", true, true);
                }
                else
                {
                    yield return Typed(part, name, part.Name.LocalName == "NavigationProperty");
                }
            }
        }
    }

    ODataProperty Typed(XElement element, string name, bool isLink)
    {
        var type = Said(element, "Type") ?? "";
        var isCollection = type.StartsWith("Collection(", StringComparison.Ordinal) && type.EndsWith(')');
        type = Whole(isCollection ? type["Collection(".Length..^1] : type);
        // A definition is another name for a simple type.
        if (Find(type) is { Name.LocalName: "TypeDefinition" } other)
            type = Said(other, "UnderlyingType") ?? "Edm.String";
        return new(name, type, isCollection, Said(element, "Nullable") != "false", isLink);
    }

    /// <summary>The functions a service offers by a name; one for each set of parameters.</summary>
    public IReadOnlyList<ODataFunction> Functions(string name)
    {
        var made = new List<ODataFunction>();
        foreach (var import in imports.Where(i => Said(i, "Name") == name))
        {
            if (Said(import, "Function") is { } function)
            {
                foreach (var (element, _) in functions.Where(f => f.Name == Whole(function) && Said(f.Element, "IsBound") != "true"))
                    made.Add(new(name, Parameters(element), element.Elements().FirstOrDefault(e => e.Name.LocalName == "ReturnType") is { } result ? Typed(result, "", false) : null));
            }
            else
            {
                made.Add(new(name, Parameters(import), Said(import, "ReturnType") is { } result ? Typed(new XElement("Result", new XAttribute("Type", result)), "", false) : null));
            }
        }
        return made;

        List<ODataProperty> Parameters(XElement element) => [.. element.Elements().Where(e => e.Name.LocalName == "Parameter").Select(e => Typed(e, Said(e, "Name") ?? "", false))];
    }

    /// <summary>
    /// What the address of a description says of an answer: "Customers" are the entities of a set, "Customers/$entity" is one of them,
    /// "Customers(1)/Name" a property, "Edm.Decimal" a value. Null where it says nothing that is known here.
    /// </summary>
    public (ODataProperty Value, string? Set)? Context(string fragment)
    {
        ODataProperty? value = null;
        string? set = null;
        foreach (var part in Parts(fragment))
        {
            var name = part.IndexOf('(') is > 0 and var end && !part.StartsWith("Collection(", StringComparison.Ordinal) ? part[..end] : part;
            if (name is "$entity" or "@Element" or "$delta")
            {
                value = value == null ? null : value with { IsCollection = false };
            }
            else if (value == null)
            {
                if (Source(name) is { } source)
                    (value, set) = (new("", source.Type, source.IsSet, false, true), source.IsSet ? name : null);
                else
                    value = Typed(new XElement("Value", new XAttribute("Type", name)), "", false);
                if (!IsType(value.Type))
                    return null;
            }
            else if (name.Contains('.'))
            {
                // One of the types made of this one.
                value = value with { Type = Whole(name) };
            }
            else
            {
                value = Property(value.Type, name);
                set = null;
                if (value == null)
                    return null;
            }
        }
        return value == null ? null : (value, set);

        static IEnumerable<string> Parts(string text)
        {
            var (start, depth, isText) = (0, 0, false);
            for (var i = 0; i < text.Length; i++)
            {
                if (text[i] == '\'')
                    isText = !isText;
                else if (!isText && text[i] is '(' or ')')
                    depth += text[i] == '(' ? 1 : -1;
                else if (!isText && depth == 0 && text[i] == '/')
                {
                    yield return text[start..i];
                    start = i + 1;
                }
            }
            if (start < text.Length)
                yield return text[start..];
        }
    }

    // --- Values ----------------------------------------------------------------------------------------------------

    /// <summary>The type formulas have for a simple type.</summary>
    public static MType TypeOf(string type) => type switch
    {
        "Edm.Boolean" => MType.Logical,
        "Edm.Byte" => MType.Named["Byte.Type"],
        "Edm.SByte" => MType.Named["Int8.Type"],
        "Edm.Int16" => MType.Named["Int16.Type"],
        "Edm.Int32" => MType.Named["Int32.Type"],
        "Edm.Int64" => MType.Named["Int64.Type"],
        "Edm.Single" => MType.Named["Single.Type"],
        "Edm.Double" => MType.Named["Double.Type"],
        "Edm.Decimal" => MType.Named["Decimal.Type"],
        "Edm.Date" => MType.Date,
        "Edm.DateTime" => MType.DateTime,
        "Edm.DateTimeOffset" => MType.DateTimeZone,
        "Edm.Time" or "Edm.TimeOfDay" => MType.Time,
        "Edm.Duration" => MType.Duration,
        "Edm.Binary" or "Edm.Stream" => MType.Binary,
        "Edm.String" or "Edm.Guid" => MType.Text,
        _ when type.StartsWith("Edm.", StringComparison.Ordinal) => MType.Any,
        _ => MType.Text,
    };

    /// <summary>A value of a simple type as formulas have it.</summary>
    /// <exception cref="MException">It is none of the type.</exception>
    public static MValue Value(string type, MValue value)
    {
        if (value.IsNull)
            return value;
        var text = (value as MText)?.Text;
        try
        {
            return type switch
            {
                "Edm.Byte" or "Edm.SByte" or "Edm.Int16" or "Edm.Int32" or "Edm.Int64" when text != null => MNumber.Of(long.Parse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture)),
                "Edm.Decimal" when text != null => MNumber.Of(decimal.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture)),
                "Edm.Double" or "Edm.Single" when text != null => MNumber.Of(text switch { "INF" => double.PositiveInfinity, "-INF" => double.NegativeInfinity, _ => double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture) }),
                "Edm.Date" when text != null => new MDate(DateOnly.ParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture)),
                "Edm.DateTime" when text != null => new MDateTime(DateTime.Parse(text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal)),
                "Edm.DateTimeOffset" when text != null => new MDateTimeZone(DateTimeOffset.Parse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal)),
                "Edm.TimeOfDay" when text != null => new MTime(TimeOnly.Parse(text, CultureInfo.InvariantCulture).ToTimeSpan()),
                "Edm.Time" when text != null => new MTime(XmlConvert.ToTimeSpan(text)),
                "Edm.Duration" when text != null => new MDuration(XmlConvert.ToTimeSpan(text)),
                "Edm.Binary" when text != null => new MBinary(Bytes(text)),
                _ => value,
            };
        }
        catch (Exception error) when (error is FormatException or OverflowException or ArgumentException)
        {
            throw MException.Format($"The service gives a value that is no {type}.", value);
        }

        // Version 4 writes the letters that are safe in addresses, and leaves the signs at the end away.
        static byte[] Bytes(string text)
        {
            text = text.TrimEnd('=').Replace('-', '+').Replace('_', '/');
            return Convert.FromBase64String(text.PadRight((text.Length + 3) / 4 * 4, '='));
        }
    }

    /// <summary>A value as it stands in an address: a key, a parameter.</summary>
    public static string Literal(string type, MValue value) => value switch
    {
        MNull => "null",
        MText text when type == "Edm.Guid" => text.Text,
        MText text => $"'{Uri.EscapeDataString(text.Text).Replace("%27", "''", StringComparison.Ordinal)}'",
        MLogical logical => logical.IsTrue ? "true" : "false",
        MNumber number => number.TryWhole(out var whole) ? whole.ToString(CultureInfo.InvariantCulture) : MWriter.NumberText(number),
        MDate date => date.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        MDateTime moment => moment.Moment.ToString("yyyy-MM-ddTHH:mm:ss.FFFFFFF", CultureInfo.InvariantCulture),
        MDateTimeZone moment => Uri.EscapeDataString(moment.Moment.ToString("yyyy-MM-ddTHH:mm:ss.FFFFFFFzzz", CultureInfo.InvariantCulture)),
        MTime time => time.SinceMidnight.ToString("hh\\:mm\\:ss", CultureInfo.InvariantCulture),
        MDuration length => $"duration'{XmlConvert.ToString(length.Length)}'",
        _ => throw MException.Expression("The value has no form in an address.", value),
    };
}
