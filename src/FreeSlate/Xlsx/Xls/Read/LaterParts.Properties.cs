using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

// What a workbook says of itself: its title, who made it and when, the user's own properties ([MS-OSHARED] 2.3.3).
sealed partial class LaterParts
{
    void Properties()
    {
        var summary = file.Stream(PropertySet.SummaryStream) is { } first ? PropertySet.Read(first).Find(s => s.Format == PropertySet.Summary) : null;
        var more = file.Stream(PropertySet.DocumentSummaryStream) is { } second ? PropertySet.Read(second) : [];
        var document = more.Find(s => s.Format == PropertySet.DocumentSummary);
        var own = more.Find(s => s.Format == PropertySet.Own);
        if (summary != null || document != null)
        {
            Core(summary, document);
            Application(summary, document, own);
        }
        if (own != null)
            OwnProperties(own);
    }

    void Add(string name, XElement content, string type, string contentType) => Editing.SheetParts.Add(package, "/", name, Bytes(content), type, contentType);

    static string? Text(PropertySet? set, uint id) => Given(set?[id] switch { string text => Clean(text), int number => Said(number), _ => null });

    /// <summary>A text without the characters XML has no way to say.</summary>
    static string Clean(string text) => text.All(System.Xml.XmlConvert.IsXmlChar) ? text : string.Concat(text.Where(c => System.Xml.XmlConvert.IsXmlChar(c) || char.IsSurrogate(c)));

    void Core(PropertySet? summary, PropertySet? document)
    {
        XNamespace core = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties", dublin = "http://purl.org/dc/elements/1.1/", terms = "http://purl.org/dc/terms/",
            instance = "http://www.w3.org/2001/XMLSchema-instance";
        var root = new XElement(core + "coreProperties", new XAttribute(XNamespace.Xmlns + "cp", core), new XAttribute(XNamespace.Xmlns + "dc", dublin),
            new XAttribute(XNamespace.Xmlns + "dcterms", terms), new XAttribute(XNamespace.Xmlns + "xsi", instance));
        void Put(XName name, string? text)
        {
            if (text != null)
                root.Add(new XElement(name, text));
        }
        void Time(XName name, uint id)
        {
            if (summary?[id] is not DateTime time)
                return;
            var element = new XElement(name, time.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture));
            if (name.Namespace == terms)
                element.SetAttributeValue(instance + "type", "dcterms:W3CDTF");
            root.Add(element);
        }
        Put(dublin + "title", Text(summary, 2));
        Put(dublin + "subject", Text(summary, 3));
        Put(dublin + "creator", Text(summary, 4));
        Put(core + "keywords", Text(summary, 5));
        Put(dublin + "description", Text(summary, 6));
        Put(core + "lastModifiedBy", Text(summary, 8));
        Put(core + "revision", Text(summary, 9));
        Time(core + "lastPrinted", 11);
        Time(terms + "created", 12);
        Time(terms + "modified", 13);
        Put(core + "category", Text(document, 2));
        Put(core + "contentType", Text(document, 26));
        Put(core + "contentStatus", Text(document, 27));
        Put(dublin + "language", Text(document, 28));
        Put(core + "version", Text(document, 29));
        if (root.HasElements)
            Add("/docProps/core.xml", root, "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "application/vnd.openxmlformats-package.core-properties+xml");
    }

    static readonly XNamespace Variant = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";

    void Application(PropertySet? summary, PropertySet? document, PropertySet? own)
    {
        XNamespace app = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
        var root = new XElement(app + "Properties", new XAttribute(XNamespace.Xmlns + "vt", Variant));
        void Put(string name, string? text)
        {
            if (text != null)
                root.Add(new XElement(app + name, text));
        }
        void Flag(string name, uint id) => Put(name, document?[id] is bool flag ? flag ? "true" : "false" : null);
        Put("Application", Text(summary, 18));
        // Without the bits for a password and a recommendation, which the package has not (as Excel).
        Put("DocSecurity", summary?[19] is int security ? Said(security & ~3) : null);
        Flag("ScaleCrop", 11);
        if (document?[12] is object[] { Length: > 0 } headings && document[13] is string[] { Length: > 0 } parts && Array.TrueForAll(headings, h => h is string or int))
        {
            // Pairs of a heading and how many of the names after it are under it.
            root.Add(new XElement(app + "HeadingPairs", new XElement(Variant + "vector", new XAttribute("size", headings.Length), new XAttribute("baseType", "variant"),
                headings.Select(h => new XElement(Variant + "variant", h is int count ? new XElement(Variant + "i4", count) : new XElement(Variant + "lpstr", Clean((string)h)))))));
            root.Add(new XElement(app + "TitlesOfParts", new XElement(Variant + "vector", new XAttribute("size", parts.Length), new XAttribute("baseType", "lpstr"),
                parts.Select(p => new XElement(Variant + "lpstr", Clean(p))))));
        }
        Put("Manager", Text(document, 14));
        Put("Company", Text(document, 15));
        Flag("LinksUpToDate", 16);
        Flag("SharedDoc", 19);
        // The address links are counted from stands among the user's own properties.
        if (own != null && own.Names.FirstOrDefault(n => n.Value == "_PID_LINKBASE") is { Value: not null } link && own[link.Key] is byte[] address)
            Put("HyperlinkBase", Given(Clean(Encoding.Unicode.GetString(address).TrimEnd('\0'))));
        Flag("HyperlinksChanged", 22);
        if (document?[23] is int version)
            Put("AppVersion", string.Create(CultureInfo.InvariantCulture, $"{version >> 16 & 0x7FFF}.{version & 0xFFFF:0000}"));
        if (root.HasElements)
            Add("/docProps/app.xml", root, Office + "/extended-properties", "application/vnd.openxmlformats-officedocument.extended-properties+xml");
    }

    void OwnProperties(PropertySet own)
    {
        XNamespace custom = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
        var root = new XElement(custom + "Properties", new XAttribute(XNamespace.Xmlns + "vt", Variant));
        foreach (var (id, value) in own.Values)
        {
            // What Office itself keeps among them begins with a line; what a property follows has the property's number with another bit.
            if (!own.Names.TryGetValue(id, out var name) || name.Length == 0 || name.StartsWith("_PID_", StringComparison.Ordinal))
                continue;
            var (kind, text) = value switch
            {
                string words => ("lpwstr", Clean(words)),
                bool flag => ("bool", flag ? "true" : "false"),
                int number => ("i4", Said(number)),
                double number => ("r8", Said(number)),
                DateTime time => ("filetime", time.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture)),
                _ => ("", ""),
            };
            if (kind.Length == 0)
                continue;
            var property = new XElement(custom + "property", new XAttribute("fmtid", PropertySet.Own.ToString("B").ToUpperInvariant()), new XAttribute("pid", root.Elements().Count() + 2),
                new XAttribute("name", Clean(name)));
            if (own[id | 0x100_0000] is string { Length: > 0 } target)
                property.SetAttributeValue("linkTarget", Clean(target));
            property.Add(new XElement(Variant + kind, text));
            root.Add(property);
        }
        if (root.HasElements)
            Add("/docProps/custom.xml", root, Office + "/custom-properties", "application/vnd.openxmlformats-officedocument.custom-properties+xml");
    }
}
