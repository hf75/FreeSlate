using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;

namespace XlsxCheck.Checks;

/// <summary>
/// What OpenDocument copies of Word documents say of the labels of lists. LibreOffice goes by a common style of letters a level names, not by
/// what stands in the level itself, takes the letters of a span that covers a paragraph over to its label, and leaves that where the paragraph
/// names a style for its end (measured with its version 26.8).
/// </summary>
public sealed partial class WordLabelSteps
{
    static readonly XNamespace Style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0", Text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";

    static byte[] Copy(byte[] document) => WordDocument.Open(document).ToArray(WordFormat.OpenDocument);

    static XElement Part(byte[] file, string name)
    {
        using var package = new ZipArchive(new MemoryStream(file));
        using var entry = package.GetEntry(name)!.Open();
        return XElement.Load(entry);
    }

    /// <summary>What a style says of letters: its words without those that only say what is usual beside them.</summary>
    static string Said(XElement? properties) => string.Join(' ', properties?.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => a.Name.LocalName + "=" + a.Value)
        .Where(a => !Regex.IsMatch(a, "^(text-underline-(width|color|type)|text-line-through-style|use-window-font-color|opacity)=")) ?? []);

    /// <summary>The first levels of the lists a copy uses: what the level says itself, and behind an arrow what the style says it names.</summary>
    static string Levels(byte[] file)
    {
        var (content, styles) = (Part(file, "content.xml"), Part(file, "styles.xml"));
        return string.Join(" | ", content.Descendants(Text + "list").Select(l => (string?)l.Attribute(Text + "style-name")).OfType<string>().Distinct().Select(name =>
        {
            var level = content.Descendants(Text + "list-style").Concat(styles.Descendants(Text + "list-style")).First(l => (string?)l.Attribute(Style + "name") == name).Elements().First();
            var named = (string?)level.Attribute(Text + "style-name");
            var style = styles.Descendants(Style + "style").FirstOrDefault(s => (string?)s.Attribute(Style + "name") == named && (string?)s.Attribute(Style + "family") == "text");
            return $"{Said(level.Element(Style + "text-properties"))} -> {(style == null ? "none" : Said(style.Element(Style + "text-properties")))}";
        }));
    }

    /// <summary>What the paragraphs of a copy say of their labels' letters: "-" for those that say nothing of them.</summary>
    static string Markers(byte[] file)
    {
        var content = Part(file, "content.xml");
        return string.Join(" | ", content.Descendants(Text + "p").Select(p => p.Attributes().FirstOrDefault(a => a.Name.LocalName == "marker-style-name")?.Value is not { } name ? "-"
            : Said(content.Descendants(Style + "style").First(s => (string?)s.Attribute(Style + "name") == name).Element(Style + "text-properties"))));
    }

    void Copies(string folder)
    {
        const string bold = "<w:b/>", big = "<w:sz w:val=\"40\"/>", yellow = "<w:highlight w:val=\"yellow\"/>", cyan = "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"00FFFF\"/>";
        byte[] Made(params string[] paragraphs) => Copy(Document(string.Concat(paragraphs)));

        Is("Levels name styles for what they say of their labels, the lines of which leave the tab out", " -> none |  -> text-underline-style=solid text-underline-mode=skip-white-space"
            + " |  -> text-line-through-type=single text-line-through-mode=skip-white-space |  -> text-line-through-type=single text-line-through-mode=skip-white-space |  -> display=none",
            Levels(Made([.. Enumerable.Range(1, 5).Select(i => Paragraph(i, "", Run("a")))])));
        Is("Labels go by the end of their paragraph, not by letters that cover all of it", "color=#000000 | color=#ff0000 | - | font-size=11pt font-size-asian=11pt font-size-complex=11pt | font-size=20pt font-size-asian=20pt font-size-complex=20pt color=#000000 | -",
            Markers(Made(Paragraph(1, "", Run("letters", Red)), Paragraph(1, Red, Run("end")), Paragraph(1, "", Run("half", Red), Run("half")), Paragraph(1, "", Run("letters", big)), Paragraph(1, big, Run("red", Red)), Paragraph(1, ""))));
        Is("The line through a label goes on where the text is struck too", "text-line-through-type=single text-line-through-mode=skip-white-space | - | text-line-through-type=none",
            Markers(Made(Paragraph(1, Struck, Run("end")), Paragraph(1, Struck, Run("both", Struck)), Paragraph(1, "", Run("letters", Struck)))));
        Is("Small capitals of the end are none of the label", "font-variant=normal", Markers(Made(Paragraph(1, "<w:smallCaps/>", Run("end", "<w:smallCaps/>")))));

        // The end's shading is none of the label, a highlighter's color is.
        static string Grounds(byte[] file)
        {
            var body = Part(file, "word/document.xml");
            var w = body.Name.Namespace;
            return string.Join(" | ", body.Descendants(w + "p").Select(p => string.Join(' ', p.Element(w + "pPr")?.Element(w + "rPr")?.Elements().Where(e => e.Name.LocalName is "highlight" or "shd")
                .Select(e => e.Name.LocalName + "=" + (string?)(e.Attribute(w + "fill") ?? e.Attribute(w + "val"))) ?? [])));
        }
        var grounds = Made(Paragraph(1, yellow, Run("highlighted")), Paragraph(1, cyan, Run("shaded")), Paragraph(1, cyan, Run("both", cyan)));
        var ends = Part(grounds, "content.xml").Descendants(Style + "style").Where(s => (string?)s.Attribute(Style + "family") == "paragraph").Select(s => (string?)s.Element(Style + "text-properties")?.Attribute("{urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0}background-color"));
        Is("Shading of a paragraph's end is told beside its letters", "#ffff00 transparent", string.Join(' ', ends.OfType<string>().Distinct()));
        Is("What highlights and what shades comes back", "highlight=yellow | shd=00FFFF | shd=00FFFF", Grounds(WordDocument.Open(grounds).ToArray(WordFormat.OpenXml)));

        // Letters of a paragraph that runs on in the next one keep those of its own style.
        const string named = "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:style w:type=\"paragraph\" w:styleId=\"Secret\"><w:name w:val=\"Secret\"/><w:rPr><w:vanish/></w:rPr></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Loud\"><w:name w:val=\"Loud\"/><w:rPr><w:b/></w:rPr></w:style></w:styles>";
        static string Styled(string style, string paragraph) => paragraph.Replace("<w:pPr>", $"<w:pPr><w:pStyle w:val=\"{style}\"/>", StringComparison.Ordinal);
        var joined = WordDocument.Open(Document(Styled("Secret", Paragraph(1, "", Run("not to be seen"))) + Styled("Loud", Paragraph(1, Hidden, Run("loud"))) + Paragraph(1, "", Run("plain"))));
        joined.DefineStyles(named);
        var path = Path.Combine(folder, "joined.odt");
        File.WriteAllBytes(path, joined.ToArray(WordFormat.OpenDocument));
        Is("Paragraphs that run on in others keep the letters of their styles", "n2. loud:b plain", string.Join(' ', All<FreeSlate.Rendering.TextItem>(DocxConverter.ToScenes(path)[0].Items).Where(t => t.Text.Trim().Length > 0)
            .Select(t => t.Text.Trim() + (t.Font.BoldFlag && !t.Text.StartsWith('n') ? ":b" : ""))));

        // Word raises all of a document's text where a style that raises letters by a share is a level's.
        const string raised = "<w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:abstractNum w:abstractNumId=\"40\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/>"
            + "<w:lvlText w:val=\"r%1.\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"720\"/></w:pPr><w:rPr><w:color w:val=\"FF0000\"/><w:position w:val=\"11\"/></w:rPr></w:lvl></w:abstractNum>"
            + "<w:num w:numId=\"40\"><w:abstractNumId w:val=\"40\"/></w:num></w:numbering>";
        const string nothing = "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>";
        var lifted = WordDocument.Open(Document(Paragraph(1, "", Run("one"))));
        lifted.DefineStyles(nothing, raised);
        lifted.Format(lifted.Beginning!.Value, new ParagraphFormatting { List = "40", ListLevel = 0 });
        var up = lifted.ToArray(WordFormat.OpenDocument);
        Is("How far a level raises its labels", " -> color=#ff0000 position=50% 100% / text-position=50% 100%", Levels(up) + " / " + Markers(up));
        static string Looks(byte[] file)
        {
            var lists = Part(file, "word/numbering.xml");
            var w = lists.Name.Namespace;
            return string.Join(" | ", lists.Descendants(w + "lvl").Where(l => (string?)l.Attribute(w + "ilvl") == "0").Select(l => string.Join(' ', l.Element(w + "rPr")?.Elements().Select(e => e.Name.LocalName + "=" + (string?)e.Attribute(w + "val")) ?? []))
                .Where(l => l.Length > 0).Distinct());
        }
        Is("It comes back with the rest of its look", "color=FF0000 position=11 vertAlign=baseline", Looks(WordDocument.Open(up).ToArray(WordFormat.OpenXml)));

        // A list of the same look put into the file goes by the style that is there.
        var again = WordDocument.Open(up);
        again.DefineStyles(nothing, raised.Replace("40", "41", StringComparison.Ordinal).Replace("r%1", "s%1", StringComparison.Ordinal));
        again.InsertBlocks(again.Beginning!.Value, "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"41\"/></w:numPr></w:pPr><w:r><w:t>two</w:t></w:r></w:p>");
        var both = again.ToArray(WordFormat.OpenDocument);
        Is("The same look is there once", "ListLabel_20_1 / ListLabel_20_1 ListLabel_20_1", string.Join(' ', Part(both, "styles.xml").Descendants(Style + "style").Select(s => (string?)s.Attribute(Style + "name")).Where(n => n!.StartsWith("ListLabel", StringComparison.Ordinal)))
            + " / " + string.Join(' ', new[] { "content.xml", "styles.xml" }.SelectMany(p => Part(both, p).Descendants(Text + "list-style")).Select(l => (string?)l.Elements().First().Attribute(Text + "style-name")).OfType<string>()));
    }
}
