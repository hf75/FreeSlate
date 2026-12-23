using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate;

// What else a workbook says about itself, as macros ask for it: properties by their names in the file, and custom ones that are tied to a name of the workbook.
public sealed partial class Workbook
{
    /// <summary>A property as the file has it: of the core properties (title, creator, modified) or of the extended ones (Company, Template, HyperlinkBase); null where it has none.</summary>
    internal string? PropertyText(bool isCore, string name) => Named(PropertyPart(isCore ? "core-properties" : "extended-properties", out _)?.Root, name)?.Value is { Length: > 0 } value ? value : null;

    /// <summary>Sets one of them; an empty text takes it away.</summary>
    internal void SetPropertyText(bool isCore, string name, string value)
    {
        XNamespace core = CoreProperties, dc = DublinCore, terms = DublinCoreTerms, app = OfficeProperties + "extended-properties";
        var changed = isCore
            ? SetProperties("core-properties", "/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
                () => new XElement(core + "coreProperties", new XAttribute(XNamespace.Xmlns + "cp", CoreProperties), new XAttribute(XNamespace.Xmlns + "dc", DublinCore), new XAttribute(XNamespace.Xmlns + "dcterms", DublinCoreTerms),
                    new XAttribute(XNamespace.Xmlns + "xsi", SchemaInstance)),
                [((name is "title" or "subject" or "creator" or "description" or "language" ? dc : name is "created" or "modified" ? terms : core) + name, value)])
            : SetProperties("extended-properties", "/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml", OfficeProperties + "relationships/extended-properties", () => new XElement(app + "Properties"), [(app + name, value)]);
        if (changed)
            Edited();
    }

    /// <summary>The name of the workbook a custom property takes its value from; null for one with a value of its own.</summary>
    internal string? CustomPropertyLink(string name) => (string?)CustomProperty(PropertyPart("custom-properties", out _)?.Root, name)?.Attribute("linkTarget");

    static XElement? CustomProperty(XElement? root, string name) => root?.Elements().FirstOrDefault(p => string.Equals((string?)p.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));

    /// <summary>Ties a custom property to a name of the workbook, or lets it have the value it has for good (null).</summary>
    internal void LinkCustomProperty(string name, string? target) => ChangeCustomProperty(name, property => property.SetAttributeValue("linkTarget", target));

    /// <summary>Gives a custom property another name; it stays at its place among the others.</summary>
    internal void RenameCustomProperty(string name, string to) => ChangeCustomProperty(name, property => property.SetAttributeValue("name", to));

    void ChangeCustomProperty(string name, Action<XElement> change)
    {
        var document = PropertyPart("custom-properties", out var part);
        if (CustomProperty(document?.Root, name) is not { } property)
            return;
        change(property);
        WriteProperties(document!, part, "/docProps/custom.xml", "application/vnd.openxmlformats-officedocument.custom-properties+xml", OfficeProperties + "relationships/custom-properties");
        Edited();
    }

    /// <summary>A time as the properties write it, in the time of the place; null for a text that is none.</summary>
    internal static DateTime? PropertyTime(string? text) => text != null && Time(text) is { } time ? time.ToLocalTime() : null;
}
