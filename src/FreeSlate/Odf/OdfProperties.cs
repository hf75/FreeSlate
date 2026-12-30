using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>What a document says of itself (meta.xml): title, author, dates, own properties.</summary>
static class OdfProperties
{
    static readonly XNamespace Cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties", Dc = "http://purl.org/dc/elements/1.1/", Terms = "http://purl.org/dc/terms/",
        Xsi = "http://www.w3.org/2001/XMLSchema-instance";

    /// <summary>A date as Office's parts write it ("2010-02-05T10:00:00Z"), without the letter; null for none. One that says how far its clock is from universal time is told in that, wherever the computer stands.</summary>
    public static string? Date(string? text) =>
        text != null && DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var date)
            ? date.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture) : null;

    /// <summary>The day changes have of which nobody knows when they were made: the format wants one, and LibreOffice says and takes this one.</summary>
    public const string NoDate = "1970-01-01T00:00:00";

    /// <summary>Writes the core properties of an Office document.</summary>
    public static void Core(OdfDocument document, XElement core)
    {
        void Say(XName name, string? text)
        {
            if (!string.IsNullOrEmpty(text))
                core.Add(new XElement(name, text));
        }
        void When(string name, string? text)
        {
            if (Date(text) is { } date)
                core.Add(new XElement(Terms + name, new XAttribute(Xsi + "type", "dcterms:W3CDTF"), date + "Z"));
        }
        Say(Dc + "title", document.Property(OdfNs.Dc + "title"));
        Say(Dc + "subject", document.Property(OdfNs.Dc + "subject"));
        Say(Dc + "creator", document.Property(OdfNs.Meta + "initial-creator") ?? document.Property(OdfNs.Dc + "creator"));
        Say(Cp + "keywords", document.Meta == null ? null : string.Join(", ", document.Meta.Elements(OdfNs.Meta + "keyword").Select(k => k.Value)));
        Say(Dc + "description", document.Property(OdfNs.Dc + "description"));
        Say(Cp + "lastModifiedBy", document.Property(OdfNs.Dc + "creator"));
        Say(Cp + "revision", document.Property(OdfNs.Meta + "editing-cycles"));
        When("created", document.Property(OdfNs.Meta + "creation-date"));
        When("modified", document.Property(OdfNs.Dc + "date"));
        Say(Dc + "language", document.Property(OdfNs.Dc + "language"));
    }

    /// <summary>Writes all a document says of itself into an Office document: its core properties, how many pages it has, and its own ones.</summary>
    /// <param name="counted">What the program's own properties count: "Slides" or "Pages".</param>
    public static void Add(OdfDocument document, OfficeParts parts, string counted, int? count)
    {
        XNamespace app = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
        var core = new XElement(Cp + "coreProperties", new XAttribute(XNamespace.Xmlns + "cp", Cp.NamespaceName), new XAttribute(XNamespace.Xmlns + "dc", Dc.NamespaceName), new XAttribute(XNamespace.Xmlns + "dcterms", Terms.NamespaceName), new XAttribute(XNamespace.Xmlns + "xsi", Xsi.NamespaceName));
        Core(document, core);
        parts.Relate("/", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "/docProps/core.xml");
        parts.Add("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml", core);
        parts.Relate("/", "extended-properties", "/docProps/app.xml");
        parts.Add("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml", new XElement(app + "Properties", count is { } pages ? new XElement(app + counted, pages) : null,
            OdfUnits.Seconds(document.Property(OdfNs.Meta + "editing-duration")) is > 0 and < 1e10 and var seconds ? new XElement(app + "TotalTime", (long)Math.Round(seconds / 60)) : null));
        if (Own(document.Meta) is not { } own)
            return;
        parts.Relate("/", "custom-properties", "/docProps/custom.xml");
        parts.Add("/docProps/custom.xml", CustomType, own);
    }

    public const string CustomType = "application/vnd.openxmlformats-officedocument.custom-properties+xml";

    /// <summary>The properties a user gave a document, as a part of an Office document (docProps/custom.xml); null for none.</summary>
    /// <param name="meta">What the document says of itself (office:meta).</param>
    /// <param name="but">The names of those that have a place elsewhere.</param>
    public static XElement? Own(XElement? meta, params string[] but)
    {
        XNamespace custom = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties", vt = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
        var own = new List<XElement>();
        foreach (var said in meta?.Elements(OdfNs.Meta + "user-defined") ?? [])
        {
            if ((string?)said.Attribute(OdfNs.Meta + "name") is not { Length: > 0 } name || but.Contains(name) || own.Any(o => string.Equals((string?)o.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)))
                continue;
            var value = (string?)said.Attribute(OdfNs.Meta + "value-type") switch
            {
                "float" or "percentage" or "currency" when OdfUnits.Number(said.Value) is { } number => number == Math.Floor(number) && Math.Abs(number) <= int.MaxValue ? new XElement(vt + "i4", (int)number) : new XElement(vt + "r8", number),
                "boolean" => new XElement(vt + "bool", said.Value.Trim() == "true"),
                "date" when Date(said.Value) is { } date => new XElement(vt + "filetime", date + "Z"),
                _ => new XElement(vt + "lpwstr", said.Value),
            };
            own.Add(new XElement(custom + "property", new XAttribute("fmtid", "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"), new XAttribute("pid", own.Count + 2), new XAttribute("name", name), value));
        }
        return own.Count == 0 ? null : new XElement(custom + "Properties", new XAttribute(XNamespace.Xmlns + "vt", vt.NamespaceName), own);
    }
}
