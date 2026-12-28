using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

// What the file says about itself: the properties Excel's File > Info shows and those of the user's own.
public sealed partial class Workbook
{
    const string CoreProperties = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    const string DublinCore = "http://purl.org/dc/elements/1.1/";
    const string DublinCoreTerms = "http://purl.org/dc/terms/";
    const string OfficeProperties = "http://schemas.openxmlformats.org/officeDocument/2006/";
    const string SchemaInstance = "http://www.w3.org/2001/XMLSchema-instance";

    /// <summary>The part of the package's own a relationship of a kind names, as it is written; null where it has none.</summary>
    XDocument? PropertyPart(string kind, out string? name)
    {
        name = Package.FirstRelationship("/", kind) is { External: false } relationship && Package.Exists(relationship.Target) ? relationship.Target : null;
        if (name == null)
            return null;
        using var stream = new MemoryStream(Package.ReadBytes(name), false);
        try
        {
            return XDocument.Load(stream);
        }
        catch (System.Xml.XmlException)
        {
            return null;
        }
    }

    static XElement? Named(XElement? root, string name) => root?.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>The workbook's properties (docProps/core.xml and app.xml); a value null where it has none.</summary>
    public DocumentProperties Properties
    {
        get
        {
            var (core, app) = (PropertyPart("core-properties", out _)?.Root, PropertyPart("extended-properties", out _)?.Root);
            static string? Of(XElement? root, string name) => Named(root, name)?.Value is { Length: > 0 } value ? value : null;
            return new DocumentProperties
            {
                Title = Of(core, "title"), Subject = Of(core, "subject"), Author = Of(core, "creator"), Keywords = Of(core, "keywords"),
                Comments = Of(core, "description"), Category = Of(core, "category"), Status = Of(core, "contentStatus"),
                Company = Of(app, "Company"), Manager = Of(app, "Manager"),
                Created = Of(core, "created") is { } created && Time(created) is { } time ? time : null,
            };
        }
    }

    /// <summary>When the workbook was last saved, as the program that saved it says; null where it does not.</summary>
    public DateTime? LastSaved => Named(PropertyPart("core-properties", out _)?.Root, "modified")?.Value is { Length: > 0 } text ? Time(text) : null;

    static DateTime? Time(string text) =>
        DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var time) ? time : null;

    static string Time(DateTime time) => (time.Kind == DateTimeKind.Local ? time.ToUniversalTime() : time).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);

    /// <summary>
    /// Sets the properties given: one that is null stays as it is, an empty one is taken away. Nothing else is written, no
    /// name of a user and no date. Gives whether anything changed.
    /// </summary>
    public bool SetProperties(DocumentProperties given)
    {
        ArgumentNullException.ThrowIfNull(given);
        XNamespace core = CoreProperties, dc = DublinCore, terms = DublinCoreTerms;
        // Each list in the order Excel writes it, with what stands between the ones set here.
        var changed = SetProperties("core-properties", "/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml",
            "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
            () => new XElement(core + "coreProperties", new XAttribute(XNamespace.Xmlns + "cp", CoreProperties), new XAttribute(XNamespace.Xmlns + "dc", DublinCore),
                new XAttribute(XNamespace.Xmlns + "dcterms", DublinCoreTerms), new XAttribute(XNamespace.Xmlns + "xsi", SchemaInstance)),
            [
                (dc + "title", given.Title), (dc + "subject", given.Subject), (dc + "creator", given.Author), (core + "keywords", given.Keywords),
                (dc + "description", given.Comments), (core + "lastModifiedBy", null), (core + "lastPrinted", null),
                (terms + "created", given.Created is { } created ? Time(created) : null), (terms + "modified", null),
                (core + "category", given.Category), (core + "contentStatus", given.Status),
            ]);
        XNamespace app = OfficeProperties + "extended-properties";
        changed |= SetProperties("extended-properties", "/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml",
            OfficeProperties + "relationships/extended-properties", () => new XElement(app + "Properties"),
            [
                (app + "Application", null), (app + "DocSecurity", null), (app + "ScaleCrop", null), (app + "HeadingPairs", null), (app + "TitlesOfParts", null),
                (app + "Manager", given.Manager), (app + "Company", given.Company),
            ]);
        return changed;
    }

    bool SetProperties(string kind, string file, string contentType, string type, Func<XElement> blank, (XName Name, string? Value)[] items)
    {
        if (Array.TrueForAll(items, i => i.Value == null))
            return false;
        var document = PropertyPart(kind, out var part);
        var root = document?.Root ?? blank();
        var changed = false;
        for (var i = 0; i < items.Length; i++)
        {
            var (name, value) = items[i];
            if (value == null)
                continue;
            var element = Named(root, name.LocalName);
            if (value == (element?.Value ?? ""))
                continue;
            changed = true;
            if (value.Length == 0)
            {
                element!.Remove();
                continue;
            }
            if (element == null)
            {
                // The names of a Strict package's extended properties are its own.
                element = new XElement(name.Namespace.NamespaceName.EndsWith("extended-properties", StringComparison.Ordinal) ? root.Name.Namespace + name.LocalName : name);
                if (name.LocalName == "created")
                    element.SetAttributeValue(XName.Get("type", SchemaInstance), "dcterms:W3CDTF");
                if (items[..i].Select(b => Named(root, b.Name.LocalName)).LastOrDefault(e => e != null) is { } before)
                    before.AddAfterSelf(element);
                else
                    root.AddFirst(element);
            }
            element.Value = value;
        }
        if (changed)
            WriteProperties(document ?? new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), root), part, file, contentType, type);
        return changed;
    }

    void WriteProperties(XDocument document, string? part, string file, string contentType, string type)
    {
        if (part != null)
            Package.Replace(part, PackageParts.Bytes(document));
        else
            SheetParts.Add(Package, "/", Package.Exists(file) ? SheetParts.Free(Package, file[..^4], ".xml") : file, PackageParts.Bytes(document), type, contentType);
    }

    /// <summary>The workbook's custom properties by name: texts, numbers (int or double), true and false, and times in UTC.</summary>
    public IReadOnlyDictionary<string, object> CustomProperties
    {
        get
        {
            var properties = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            foreach (var property in PropertyPart("custom-properties", out _)?.Root?.Elements() ?? [])
            {
                if ((string?)property.Attribute("name") is { } name && property.Elements().FirstOrDefault() is { } value)
                    properties[name] = Value(value);
            }
            return properties;

            static object Value(XElement value) => value.Name.LocalName switch
            {
                "i1" or "i2" or "i4" or "int" or "ui1" or "ui2" when int.TryParse(value.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) => number,
                "i8" or "ui4" or "ui8" or "uint" or "r4" or "r8" or "decimal" when double.TryParse(value.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) => number,
                "bool" => value.Value.Trim() is "1" or "true",
                "filetime" or "date" when Time(value.Value) is { } time => time,
                _ => value.Value,
            };
        }
    }

    /// <summary>Sets a custom property of the workbook, or takes it away with null.</summary>
    /// <param name="value">A text, a number, true or false, or a date.</param>
    /// <exception cref="ArgumentException">The name is empty or longer than 255 characters, or the value is of another kind.</exception>
    public void SetCustomProperty(string name, object? value)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (name.Length > 255)
            throw new ArgumentException("The name of a property has no more than 255 characters.", nameof(name));
        XNamespace types = OfficeProperties + "docPropsVTypes";
        var made = value switch
        {
            null => null,
            string text => new XElement(types + "lpwstr", text),
            bool logical => new XElement(types + "bool", logical ? "true" : "false"),
            int or short or byte or sbyte or ushort => new XElement(types + "i4", Convert.ToInt32(value, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture)),
            double or float or decimal or long or uint or ulong => new XElement(types + "r8", Convert.ToDouble(value, CultureInfo.InvariantCulture).ToString("R", CultureInfo.InvariantCulture)),
            DateTime time => new XElement(types + "filetime", Time(time)),
            _ => throw new ArgumentException($"A property is a text, a number, true, false or a date, no {value.GetType().Name}.", nameof(value)),
        };
        XNamespace custom = OfficeProperties + "custom-properties";
        var document = PropertyPart("custom-properties", out var part);
        var root = document?.Root ?? new XElement(custom + "Properties", new XAttribute(XNamespace.Xmlns + "vt", types.NamespaceName));
        var property = root.Elements().FirstOrDefault(p => string.Equals((string?)p.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));
        if (made == null)
        {
            if (property == null)
                return;
            property.Remove();
        }
        else if (property != null)
        {
            // A property tied to a name of the workbook is a value of its own from now on.
            property.SetAttributeValue("linkTarget", null);
            property.ReplaceNodes(made);
        }
        else
        {
            var last = root.Elements().Select(p => int.TryParse((string?)p.Attribute("pid"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) ? id : 1).DefaultIfEmpty(1).Max();
            root.Add(new XElement(root.Name.Namespace + "property", new XAttribute("fmtid", "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"),
                new XAttribute("pid", last + 1), new XAttribute("name", name), made));
        }
        WriteProperties(document ?? new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), root), part, "/docProps/custom.xml",
            "application/vnd.openxmlformats-officedocument.custom-properties+xml", OfficeProperties + "relationships/custom-properties");
    }
}
