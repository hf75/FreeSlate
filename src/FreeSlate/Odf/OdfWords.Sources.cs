using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Docx.Citations;

namespace FreeSlate.Odf;

/// <summary>The marks of a bibliography as citations of Word's, their sources in the part Word keeps them in.</summary>
sealed partial class OdfWords
{
    /// <summary>The sources a file of ours kept as Word had them.</summary>
    SourceList? kept;
    readonly List<Source> sources = [];

    /// <summary>What Word calls the sources, by the short names of the marks.</summary>
    readonly Dictionary<string, string> tags = new(StringComparer.Ordinal);

    /// <summary>How a citation of Word's begins, which other programs too keep whole as the short name of its mark.</summary>
    const string Citation = "CITATION ";

    /// <summary>The field a mark becomes, and the short name it keeps.</summary>
    (string Code, string Identifier) CitationOf(XElement mark)
    {
        if (kept == null && sources.Count == 0 && document.Ours && document.Setting(OdfSources.Setting) is { Length: > 0 } list)
            kept = SourceList.Read(list);
        var identifier = (string?)mark.Attribute(OdfNs.Text + "identifier") ?? "";
        var own = document.Ours ? (string?)mark.Attribute(Wml.Own + "code") : null;
        if ((own ?? identifier).Trim() is var whole && whole.StartsWith(Citation, StringComparison.OrdinalIgnoreCase))
        {
            // The title of one that has no short name of its own is what it shows.
            if (OdtWriter.WordsOf(whole) is [_, { Length: > 0 } named, ..] && Find(named) == null)
                sources.Add(OdfSources.Read(mark, named, titled: own != null || (string?)mark.Attribute(OdfNs.Text + "title") != mark.Value));
            return (whole, identifier);
        }
        if (!tags.TryGetValue(identifier, out var tag))
        {
            tag = string.Join(' ', identifier.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
            if (kept?.Find(tag) == null)
            {
                // Word tells its sources apart without regard to the case of letters.
                var name = tag = tag.Length > 0 ? tag : "Source";
                for (var i = 2; Find(tag) != null; i++)
                    tag = name + " " + OdfUnits.Text(i);
                sources.Add(OdfSources.Read(mark, tag, titled: true));
            }
            tags[identifier] = tag;
        }
        return (Naming(tag), identifier);
    }

    /// <summary>The field that names a source and asks for nothing else.</summary>
    internal static string Naming(string tag) => Citation + (tag.All(char.IsLetterOrDigit) ? tag : "\"" + tag.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"");

    Source? Find(string tag) => kept?.Find(tag) ?? sources.FirstOrDefault(s => s.Tag.Equals(tag, StringComparison.OrdinalIgnoreCase));

    /// <summary>Adds the part of the sources, related as Word does.</summary>
    void AddSources()
    {
        if (kept == null && sources.Count == 0 && document.Ours && document.Setting(OdfSources.Setting) is { Length: > 0 } text)
            kept = SourceList.Read(text);
        if (kept == null && sources.Count == 0)
            return;
        // Numbers where the file has them, names and years otherwise.
        var numbered = (string?)styles.Setting(OdfNs.Text + "bibliography-configuration")?.Attribute(OdfNs.Text + "numbered-entries") == "true";
        var list = kept != null ? kept with { Sources = [.. kept.Sources, .. sources] }
            : new SourceList(sources, numbered ? "\\IEEE2006OfficeOnline.xsl" : "\\APASixthEditionOfficeOnline.xsl", numbered ? "IEEE" : "APA", numbered ? "2006" : "6");
        const string Items = "http://schemas.openxmlformats.org/officeDocument/2006/customXml", Item = "/customXml/item1.xml", Properties = "/customXml/itemProps1.xml";
        parts.Relate(Main, "customXml", Item);
        parts.Add(Item, "application/xml", Encoding.UTF8.GetBytes(list.Write()));
        XNamespace ds = Items;
        parts.Relate(Item, "customXmlProps", Properties);
        parts.Add(Properties, "application/vnd.openxmlformats-officedocument.customXmlProperties+xml", new XElement(ds + "datastoreItem", new XAttribute(XNamespace.Xmlns + "ds", Items),
            new XAttribute(ds + "itemID", "{6C1D2F0A-4B7E-4E53-9A64-2B8F0D5C7E11}"), new XElement(ds + "schemaRefs", new XElement(ds + "schemaRef", new XAttribute(ds + "uri", SourceList.Namespace)))));
    }

    sealed partial class Story
    {
        sealed partial class Line
        {
            /// <summary>A citation: Word's field in the control its citations stand in.</summary>
            void Cite(XElement mark, Tone tone)
            {
                var (code, identifier) = words.CitationOf(mark);
                var content = new XElement(W + "sdtContent");
                var before = holder;
                holder = content;
                Coded(code, tone, () => Write(mark.Value, tone), formula: identifier, kind: "bibliography-mark");
                holder = before;
                holder.Add(new XElement(W + "sdt", new XElement(W + "sdtPr", new XElement(W + "citation")), content));
            }
        }
    }
}
