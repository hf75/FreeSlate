using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>What a document says of itself (meta.xml): title, author, dates, own properties.</summary>
static class OdfProperties
{
    static readonly XNamespace Cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties", Dc = "http://purl.org/dc/elements/1.1/", Terms = "http://purl.org/dc/terms/",
        Xsi = "http://www.w3.org/2001/XMLSchema-instance";

    /// <summary>A date as Office's parts write it ("2010-02-05T10:00:00Z"); null for none.</summary>
    public static string? Date(string? text) =>
        text != null && DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var date) ? date.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture) : null;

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
}
