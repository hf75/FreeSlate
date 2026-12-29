using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Odf;

/// <summary>What a document of Office says of itself, as OpenDocument keeps it (meta.xml): the counterpart of <see cref="OdfProperties"/>.</summary>
static class OdfMeta
{
    static readonly XNamespace Cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties", Terms = "http://purl.org/dc/terms/";

    /// <summary>The properties of a package's document.</summary>
    /// <param name="counted">How many pages, words and the like it has, as attributes of its statistics.</param>
    public static XElement Write(OpcPackage package, Func<string, XDocument> load, params XAttribute[] counted) => Write(package, load, true, counted);

    /// <summary>The properties of a package's document, with or without who worked on it.</summary>
    /// <param name="people">Whether the names of the author, of who saved it last, of the manager and the company are said.</param>
    /// <param name="counted">How many pages, words and the like it has, as attributes of its statistics.</param>
    public static XElement Write(OpcPackage package, Func<string, XDocument> load, bool people, params XAttribute[] counted)
    {
        XElement? Load(string type) => package.FirstRelationship("/", type)?.Target is { } part && package.Exists(part) ? load(part).Root : null;
        var (core, app, own) = (Load("core-properties"), Load("extended-properties"), Load("custom-properties"));
        var meta = new XElement(OdfNs.Office + "meta", new XElement(OdfNs.Meta + "generator", OdfOutput.Generator));
        void Say(XName name, string? text)
        {
            if (!string.IsNullOrWhiteSpace(text))
                meta.Add(new XElement(name, Clean(text)));
        }
        void Own(string name, string? text, string type = "string")
        {
            if (!string.IsNullOrWhiteSpace(text))
                meta.Add(new XElement(OdfNs.Meta + "user-defined", new XAttribute(OdfNs.Meta + "name", name), new XAttribute(OdfNs.Meta + "value-type", type), Clean(text)));
        }
        string? Core(XName name) => core?.Element(name)?.Value.Trim();
        // In a strict package these two parts have names of other spaces.
        string? App(string name) => app?.Elements().FirstOrDefault(e => e.Name.LocalName == name)?.Value;
        Say(OdfNs.Dc + "title", Core(OdfNs.Dc + "title"));
        Say(OdfNs.Dc + "subject", Core(OdfNs.Dc + "subject"));
        Say(OdfNs.Dc + "description", Core(OdfNs.Dc + "description"));
        foreach (var word in (Core(Cp + "keywords") ?? "").Split([',', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            Say(OdfNs.Meta + "keyword", word);
        Say(OdfNs.Meta + "initial-creator", people ? Core(OdfNs.Dc + "creator") : null);
        Say(OdfNs.Dc + "creator", people ? Core(Cp + "lastModifiedBy") : null);
        Say(OdfNs.Meta + "creation-date", OdfProperties.Date(Core(Terms + "created")));
        Say(OdfNs.Dc + "date", OdfProperties.Date(Core(Terms + "modified")));
        Say(OdfNs.Meta + "print-date", OdfProperties.Date(Core(Cp + "lastPrinted")));
        Say(OdfNs.Dc + "language", Core(OdfNs.Dc + "language"));
        if (int.TryParse(Core(Cp + "revision"), NumberStyles.None, CultureInfo.InvariantCulture, out var cycles))
            Say(OdfNs.Meta + "editing-cycles", cycles.ToString(CultureInfo.InvariantCulture));
        if (long.TryParse(App("TotalTime"), NumberStyles.None, CultureInfo.InvariantCulture, out var minutes) && minutes is > 0 and < 100_000_000)
            Say(OdfNs.Meta + "editing-duration", string.Create(CultureInfo.InvariantCulture, $"PT{minutes / 60}H{minutes % 60}M0S"));
        if (counted.Length > 0)
            meta.Add(new XElement(OdfNs.Meta + "document-statistic", counted));
        Own("Category", Core(Cp + "category"));
        Own("Company", people ? App("Company") : null);
        Own("Manager", people ? App("Manager") : null);
        foreach (var property in own?.Elements().Where(e => e.Name.LocalName == "property") ?? [])
        {
            if (property.Str("name") is not { Length: > 0 } name || property.Elements().FirstOrDefault() is not { } value)
                continue;
            switch (value.Name.LocalName)
            {
                case "bool":
                    Own(name, value.Value.Trim() is "1" or "true" ? "true" : "false", "boolean");
                    break;
                case "filetime" or "date":
                    Own(name, OdfProperties.Date(value.Value), "date");
                    break;
                case "i1" or "i2" or "i4" or "i8" or "int" or "ui1" or "ui2" or "ui4" or "ui8" or "uint" or "r4" or "r8" or "decimal":
                    Own(name, value.Value.Trim(), "float");
                    break;
                default:
                    Own(name, value.Value);
                    break;
            }
        }
        return meta;
    }

    /// <summary>A text without the signs XML cannot hold: most of those of control, and halves of pairs.</summary>
    public static string Clean(string text) => string.Concat(text.Where((c, i) => c is '\t' or '\n' or '\r' or >= ' ' and not ('\uFFFE' or '\uFFFF')
        && (!char.IsSurrogate(c) || (char.IsHighSurrogate(c) ? i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]) : i > 0 && char.IsHighSurrogate(text[i - 1])))));
}
