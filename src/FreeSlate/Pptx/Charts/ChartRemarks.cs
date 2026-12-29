using System.Xml.Linq;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// What this engine remarks in a chart that comes from another format and that DrawingML has no words for: which way a pie
/// goes around, marks of other shapes, the line at the mean of a series. The remarks stand in extension elements, which other
/// programs pass over.
/// </summary>
static class ChartRemarks
{
    static readonly XNamespace Own = "urn:freeslate:chart";
    const string Uri = "{6F1F6D52-2C7B-4B0E-9A5B-0D7C5E3A9B41}";

    /// <summary>A remark as the extension list that ends a chart's element.</summary>
    public static XElement Write(string name, string value) =>
        new(Ns.C + "extLst", new XElement(Ns.C + "ext", new XAttribute("uri", Uri), new XElement(Own + name, new XAttribute(XNamespace.Xmlns + "fs", Own), new XAttribute("val", value))));

    /// <summary>What an element is remarked; null where it is not.</summary>
    public static string? Read(XElement? element, string name) => (string?)Piece(element, name)?.Attribute("val");

    /// <summary>A remark with markup of its own; null where there is none.</summary>
    public static XElement? Piece(XElement? element, string name) =>
        element?.Element(Ns.C + "extLst")?.Elements(Ns.C + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == Uri)?.Element(Own + name);

    /// <summary>Puts a remark with markup of its own into an element that may have extensions already, or takes it away.</summary>
    /// <param name="content">What the remark holds; null for none.</param>
    /// <returns>The remark; null where it was taken away.</returns>
    public static XElement? Put(XElement element, string name, params object?[]? content)
    {
        var list = element.Element(Ns.C + "extLst");
        var ext = list?.Elements(Ns.C + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == Uri);
        ext?.Element(Own + name)?.Remove();
        if (content == null)
        {
            if (ext is { HasElements: false })
                ext.Remove();
            if (list is { HasElements: false })
                list.Remove();
            return null;
        }
        if (list == null)
            element.Add(list = new XElement(Ns.C + "extLst"));
        if (ext == null)
            list.Add(ext = new XElement(Ns.C + "ext", new XAttribute("uri", Uri)));
        var made = new XElement(Own + name, new XAttribute(XNamespace.Xmlns + "fs", Own), content);
        ext.Add(made);
        return made;
    }
}
