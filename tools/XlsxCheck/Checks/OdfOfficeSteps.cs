using System.IO.Compression;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

/// <summary>
/// Documents of Word and presentations of PowerPoint saved as OpenDocument and opened again: what Office has otherwise than the programs of
/// OpenDocument stands where it stood.
/// </summary>
public sealed partial class OdfOfficeSteps : SmallSteps
{
    public override string Name => "odfoffice";

    string at = "";

    public override void Run(string folder)
    {
        at = folder;
        Places();
        Letters();
        Notes();
        Numbers();
        Opens();
    }

    /// <summary>The pieces of text with their places, on pages and on slides.</summary>
    static IEnumerable<(string Text, double X, double Y)> Texts(IEnumerable<SceneItem> items) => items.SelectMany(i => i switch
    {
        IHoldsItems holder => Texts(holder.Items),
        TextItem text => [(text.Text, text.X, text.Y)],
        SvgTextItem text => [(text.Text, text.Positions[0], text.Y)],
        _ => [],
    });

    /// <summary>The pieces of text on the first page with their places, in points from the first of them.</summary>
    string Standing(WordDocument document, string ending)
    {
        var path = Path.Combine(at, "office" + ending);
        document.Save(path);
        var texts = Texts(DocxConverter.ToScenes(path)[0].Items).OrderBy(t => t.Text, StringComparer.Ordinal).ToList();
        return string.Join(" | ", texts.Select(t => $"{t.Text} {t.X - texts[0].X:0} {t.Y - texts[0].Y:0}"));
    }

    void Places()
    {
        // Word keeps the space above a paragraph that begins with a break of its column; LibreOffice does not.
        const string columns = "<w:sectPr><w:pgSz w:w=\"6000\" w:h=\"12000\"/><w:pgMar w:top=\"400\" w:right=\"400\" w:bottom=\"400\" w:left=\"400\" w:header=\"0\" w:footer=\"0\" w:gutter=\"0\"/><w:cols w:num=\"2\" w:space=\"200\"/></w:sectPr>";
        const string broken = "<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:pPr><w:spacing w:before=\"480\"/></w:pPr><w:r><w:br w:type=\"column\"/></w:r><w:r><w:t>b</w:t></w:r></w:p><w:p><w:pPr>" + columns + "</w:pPr></w:p><w:p><w:r><w:t>c</w:t></w:r></w:p>";
        // A box that fits its text shrinks to it in Word, whatever size the file says; in LibreOffice it has at least the size the file says.
        static string Box(string wrap) => "<w:p><w:r><w:t>a</w:t></w:r><w:r><w:drawing><wp:anchor xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" "
            + "behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"page\"><wp:posOffset>1270000</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"page\"><wp:posOffset>1270000</wp:posOffset></wp:positionV>"
            + "<wp:extent cx=\"1447800\" cy=\"977900\"/><wp:wrapNone/><wp:docPr id=\"1\" name=\"S\"/><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">"
            + "<wps:wsp xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1447800\" cy=\"977900\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/></wps:spPr>"
            + "<wps:txbx><w:txbxContent><w:p><w:r><w:t>b</w:t></w:r></w:p></w:txbxContent></wps:txbx>"
            + $"<wps:bodyPr wrap=\"{wrap}\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" anchor=\"ctr\"><a:spAutoFit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>";
        foreach (var (what, paragraphs) in new[] { ("a break of the column in a paragraph with space above", broken), ("a box as high as its text", Box("square")), ("a box as high and wide as its text", Box("none")) })
        {
            using var word = WordDocument.Open(VariableFontSteps.Document(paragraphs));
            using var again = WordDocument.Open(word.ToArray(WordFormat.OpenDocument));
            Is("From Word, " + what, Standing(word, ".docx"), Standing(again, ".odt"));
        }
    }

    /// <summary>A field that becomes one element looks as most of its letters do, whether they have a look of their own or not.</summary>
    void Letters()
    {
        static string Run(string text, bool bold) => $"<w:r>{(bold ? "<w:rPr><w:b/></w:rPr>" : "")}{text}</w:r>";
        foreach (var bold in new[] { false, true })
        {
            using var word = WordDocument.Open(VariableFontSteps.Document("<w:p>" + Run("<w:fldChar w:fldCharType=\"begin\"/>", false) + Run("<w:instrText> CITATION Alpha09 </w:instrText>", false) + Run("<w:fldChar w:fldCharType=\"separate\"/>", false)
                + Run("<w:t>[</w:t>", !bold) + Run("<w:t>Alpha 2009</w:t>", bold) + Run("<w:t>]</w:t>", !bold) + Run("<w:fldChar w:fldCharType=\"end\"/>", false) + "</w:p>"));
            using var package = new ZipArchive(new MemoryStream(word.ToArray(WordFormat.OpenDocument)));
            using var reader = new StreamReader(package.GetEntry("content.xml")!.Open());
            var before = reader.ReadToEnd().Split("<text:bibliography-mark ")[0];
            Is("From Word, a citation with other brackets than letters, bold " + bold, bold, before.LastIndexOf("<text:span ", StringComparison.Ordinal) > before.LastIndexOf("<text:p ", StringComparison.Ordinal));
        }
    }

    /// <summary>
    /// The number before a note has a style of its own, since LibreOffice sets it plain by chance where the sign in the text has the same; it comes back in the one it had.
    /// </summary>
    void Notes()
    {
        const string styles = "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:style w:type=\"character\" w:styleId=\"Sign\"><w:name w:val=\"footnote reference\"/>"
            + "<w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr></w:style></w:styles>";
        foreach (var (what, defined, looks, sign, back) in new[]
        {
            ("a named style", styles, "", "Footnote_20_Symbol < Footnote_20_anchor, Footnote_20_anchor", "<w:rStyle w:val=\"FootnoteReference\" />"),
            ("a named style, bold in most notes", styles, "<w:b/>", "Footnote_20_Symbol < Footnote_20_anchor bold, Footnote_20_anchor", "<w:rStyle w:val=\"FootnoteReference\" /><w:b />"),
            ("no style", "", "", "Footnote_20_Symbol <  super, Default_20_Paragraph_20_Font", "<w:vertAlign w:val=\"superscript\" />"),
        })
        {
            using var word = WordDocument.New("Liberation Sans", size: 11);
            word.Insert(word.Beginning!.Value, 0, "abc");
            if (defined.Length > 0)
                word.DefineStyles(defined);
            foreach (var offset in new[] { 1, 2, 3 })
                word.InsertNote(word.Beginning!.Value, offset, "<w:r><w:t>note</w:t></w:r>");
            var file = word.ToArray(WordFormat.OpenXml);
            // The first of the three notes stays as it is.
            if (looks.Length > 0)
                file = Changed(file, "word/footnotes.xml", t => { var at = t.IndexOf("</w:rPr><w:footnoteRef", StringComparison.Ordinal) + 1; return t[..at] + t[at..].Replace("</w:rPr><w:footnoteRef", looks + "</w:rPr><w:footnoteRef", StringComparison.Ordinal); });
            using var changed = WordDocument.Open(file);
            var odt = changed.ToArray(WordFormat.OpenDocument);
            var said = Part(odt, "styles.xml");
            var settings = Regex.Match(said, "<text:notes-configuration text:note-class=\"footnote\"[^>]*>").Value;
            string Of(string name) => Regex.Match(settings, name + "=\"([^\"]*)\"").Groups[1].Value;
            var own = Regex.Match(said, "<style:style style:name=\"Footnote_20_Symbol\".*?(/>|</style:style>)", RegexOptions.Singleline).Value;
            Is("From Word, the numbers of notes with " + what, sign, $"{Of("text:citation-style-name")} < {Regex.Match(own, "parent-style-name=\"([^\"]*)\"").Groups[1].Value}"
                + (own.Contains("fo:font-weight=\"bold\"") ? " bold" : "") + (own.Contains("text-position=\"super") ? " super" : "") + ", " + Of("text:citation-body-style-name"));
            using var again = WordDocument.Open(odt);
            var word2 = again.ToArray(WordFormat.OpenXml);
            Is("... and back", $"{back} {back} {back} False", string.Join(' ', Regex.Matches(Part(word2, "word/footnotes.xml"), "<w:rPr>((?:(?!</w:rPr>).)*)</w:rPr><w:footnoteRef").Select(m => m.Groups[1].Value)) + " " + Part(word2, "word/styles.xml").Contains("Symbol"));
        }
    }

    static string Part(byte[] file, string name)
    {
        using var package = new ZipArchive(new MemoryStream(file));
        using var reader = new StreamReader(package.GetEntry(name)!.Open());
        return reader.ReadToEnd();
    }

    static byte[] Changed(byte[] file, string name, Func<string, string> change)
    {
        var text = change(Part(file, name));
        using var kept = new MemoryStream();
        kept.Write(file);
        using (var package = new ZipArchive(kept, ZipArchiveMode.Update, leaveOpen: true))
        {
            package.GetEntry(name)!.Delete();
            using var writer = new StreamWriter(package.CreateEntry(name).Open());
            writer.Write(text);
        }
        return kept.ToArray();
    }

    /// <summary>All ways PowerPoint numbers paragraphs in.</summary>
    void Numbers()
    {
        // OpenDocument has one kind of numbers in circles, PowerPoint three.
        string[] kinds = ["alphaLcParenBoth", "alphaUcParenBoth", "alphaLcParenR", "alphaUcParenR", "alphaLcPeriod", "alphaUcPeriod", "arabicParenBoth", "arabicParenR", "arabicPeriod", "arabicPlain", "romanLcParenBoth", "romanUcParenBoth",
            "romanLcParenR", "romanUcParenR", "romanLcPeriod", "romanUcPeriod", "circleNumDbPlain", "arabicDbPeriod", "arabicDbPlain", "ea1ChsPeriod", "ea1ChsPlain", "ea1ChtPeriod", "ea1ChtPlain", "ea1JpnChsDbPeriod", "ea1JpnKorPlain",
            "ea1JpnKorPeriod", "arabic1Minus", "arabic2Minus", "hebrew2Minus", "thaiAlphaPeriod", "thaiAlphaParenR", "thaiAlphaParenBoth", "thaiNumPeriod", "thaiNumParenR", "thaiNumParenBoth", "hindiAlphaPeriod", "hindiNumPeriod", "hindiNumParenR",
            "hindiAlpha1Period"];
        using var deck = PresentationDocument.Open(VariableFontSteps.Slide(string.Concat(kinds.Select(k => $"<a:p><a:pPr marL=\"342900\" indent=\"-342900\"><a:buAutoNum type=\"{k}\" startAt=\"3\"/></a:pPr><a:r><a:rPr lang=\"en-US\" sz=\"800\"/><a:t>{k}</a:t></a:r></a:p>"))));
        using var again = PresentationDocument.Open(deck.ToArray(PresentationFormat.OpenDocument));
        string Lines(PresentationDocument document, string ending)
        {
            var path = Path.Combine(at, "office" + ending);
            document.Save(path);
            return string.Join(" | ", Texts(PptxConverter.ToScenes(path)[0].Items).GroupBy(t => Math.Round(t.Y)).OrderBy(g => g.Key).Select(g => string.Join(' ', g.OrderBy(t => t.X).Select(t => t.Text))));
        }
        Is("From PowerPoint, the ways of numbering", Lines(deck, ".pptx"), Lines(again, ".odp"));
    }
}
