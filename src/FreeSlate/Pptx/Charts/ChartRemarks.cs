using System.Xml.Linq;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// What this engine remarks in a chart that comes from another format and that DrawingML has no words for: which way a pie
/// goes around, marks of other shapes. The remarks stand in extension elements, which other programs pass over.
/// </summary>
static class ChartRemarks
{
    static readonly XNamespace Own = "urn:freeslate:chart";
    const string Uri = "{6F1F6D52-2C7B-4B0E-9A5B-0D7C5E3A9B41}";

    /// <summary>A remark as the extension list that ends a chart's element.</summary>
    public static XElement Write(string name, string value) =>
        new(Ns.C + "extLst", new XElement(Ns.C + "ext", new XAttribute("uri", Uri), new XElement(Own + name, new XAttribute(XNamespace.Xmlns + "fs", Own), new XAttribute("val", value))));

    /// <summary>What an element is remarked; null where it is not.</summary>
    public static string? Read(XElement? element, string name) =>
        (string?)element?.Element(Ns.C + "extLst")?.Elements(Ns.C + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == Uri)?.Element(Own + name)?.Attribute("val");
}
