using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Docx;
using FreeSlate.Odf;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

/// <summary>
/// Words in drawn shapes of texts and slides: that they are written the way LibreOffice shows them (measured with LibreOffice 26.8), come back
/// as they were, are read from its files and from Office's, and stay when such a file is changed. And what Word makes of distances said in
/// lines and of automatic ones at the end of a text box (measured with Word 365).
/// </summary>
public sealed class OdfShapeSteps : SmallSteps
{
    public override string Name => "odfshapes";

    static readonly XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
        wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", a = "http://schemas.openxmlformats.org/drawingml/2006/main", p = "http://schemas.openxmlformats.org/presentationml/2006/main";

    const string Pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

    string at = "";

    public override void Run(string folder)
    {
        at = folder;
        Held();
        Groups();
        Rooms();
        Turned();
        Upright();
        Places();
        Slides();
        Read();
        Kept();
        InLines();
    }

    // ---------------------------------------------------------------- documents made by hand

    static byte[] Package(params (string Name, string Text)[] parts)
    {
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
        {
            foreach (var (name, text) in parts)
            {
                using var entry = zip.CreateEntry(name).Open();
                entry.Write(name.EndsWith(".png", StringComparison.Ordinal) ? Convert.FromBase64String(text) : Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + text));
            }
        }
        return stream.ToArray();
    }

    /// <summary>A document of Word: Arial of 10 points, a list, a picture; the style "Big" says 20 points.</summary>
    static byte[] Word(string body, string grid = "") => Package(
        ("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/>"
            + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>"
            + "<Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/></Types>"),
        ("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>"),
        ("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
            + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/><Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/image1.png\"/></Relationships>"),
        ("word/media/image1.png", Pixel),
        ("word/styles.xml", $"<w:styles xmlns:w=\"{w}\"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/><w:sz w:val=\"20\"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>"
            + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Big\"><w:name w:val=\"Big\"/><w:basedOn w:val=\"Normal\"/><w:rPr><w:sz w:val=\"40\"/></w:rPr></w:style></w:styles>"),
        ("word/numbering.xml", $"<w:numbering xmlns:w=\"{w}\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"360\" w:hanging=\"360\"/></w:pPr></w:lvl></w:abstractNum>"
            + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>"),
        ("word/document.xml", $"<w:document xmlns:w=\"{w}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:wp=\"{wp}\" xmlns:a=\"{a}\" xmlns:wps=\"{wps}\" xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
            + $"<w:body>{body}<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1134\" w:right=\"1134\" w:bottom=\"1134\" w:left=\"1134\" w:header=\"567\" w:footer=\"567\" w:gutter=\"0\"/>{grid}</w:sectPr></w:body></w:document>"));

    static string P(string text, string look = "") => $"<w:p>{(look.Length > 0 ? $"<w:pPr>{look}</w:pPr>" : "")}{(text.StartsWith('<') ? text : $"<w:r><w:t>{text}</w:t></w:r>")}</w:p>";

    static string Table(string text) => $"<w:tbl><w:tblPr><w:tblW w:w=\"1000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/></w:tcPr>{P(text)}</w:tc></w:tr></w:tbl>";

    static readonly string Picture = $"<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"254000\" cy=\"254000\"/><wp:docPr id=\"90\" name=\"Dot\"/><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
        + "<pic:pic><pic:nvPicPr><pic:cNvPr id=\"90\" name=\"Dot\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rId3\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"254000\" cy=\"254000\"/></a:xfrm>"
        + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";

    static string Properties(string preset, string line, string turn, string at = "<a:off x=\"0\" y=\"0\"/>") =>
        $"<wps:spPr><a:xfrm {turn}>{at}<a:ext cx=\"2540000\" cy=\"1270000\"/></a:xfrm><a:prstGeom prst=\"{preset}\"><a:avLst/></a:prstGeom>{(line.Length > 0 ? $"<a:ln w=\"{line}\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln>" : "")}</wps:spPr>";

    /// <summary>A shape of 200 by 100 points in the line, or beside it aligned to a side of the column.</summary>
    static string Shape(string preset, string words, string body = "", string line = "", string side = "", string turn = "") => "<w:r><w:drawing>"
        + (side.Length == 0 ? "<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">" : "<wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>"
            + $"<wp:positionH relativeFrom=\"column\"><wp:align>{side}</wp:align></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>0</wp:posOffset></wp:positionV>")
        + $"<wp:extent cx=\"2540000\" cy=\"1270000\"/>{(side.Length == 0 ? "" : "<wp:wrapNone/>")}<wp:docPr id=\"1\" name=\"One\"/><a:graphic><a:graphicData uri=\"{wps}\"><wps:wsp><wps:cNvSpPr/>{Properties(preset, line, turn)}"
        + $"<wps:txbx><w:txbxContent>{words}</w:txbxContent></wps:txbx><wps:bodyPr {body}/></wps:wsp></a:graphicData></a:graphic>{(side.Length == 0 ? "</wp:inline>" : "</wp:anchor>")}</w:drawing></w:r>";

    // ---------------------------------------------------------------- what files say

    static string Points(string? said) => OdfUnits.Points(said) is { } value ? Math.Round(value, 1).ToString(CultureInfo.InvariantCulture) : "-";

    static XElement Content(byte[] file)
    {
        using var package = OdfPackage.Open(file);
        return OdfPackage.Xml(package.Read("content.xml")).Root!;
    }

    /// <summary>
    /// The shapes of an OpenDocument file: what they are, whether their words are a frame of the text ("Frame"), how the lines run, the paddings at
    /// the left, the top, the right and the bottom, where the words stand and how far they are turned, and what they hold.
    /// </summary>
    static string Told(byte[] file)
    {
        var content = Content(file);
        var styles = content.Descendants(OdfNs.Style + "style").Where(s => (string?)s.Attribute(OdfNs.Style + "family") is "graphic" or "presentation").ToDictionary(s => (string)s.Attribute(OdfNs.Style + "name")!);
        return string.Join('|', content.Element(OdfNs.Office + "body")!.Descendants().Where(e => e.Name == OdfNs.Draw + "custom-shape" || e.Name == OdfNs.Draw + "frame" && e.Element(OdfNs.Draw + "text-box") != null).Select(shape =>
        {
            var style = styles[(string)(shape.Attribute(OdfNs.Draw + "style-name") ?? shape.Attribute(OdfNs.Presentation + "style-name"))!];
            var look = style.Element(OdfNs.Style + "graphic-properties")!;
            string Pad(string side) => Points((string?)(look.Attribute(OdfNs.Fo + ("padding-" + side)) ?? look.Attribute(OdfNs.Fo + "padding")));
            var runs = style.Elements().Attributes(OdfNs.Loext + "writing-mode").Concat(style.Elements().Attributes(OdfNs.Style + "writing-mode")).FirstOrDefault()?.Value;
            var inner = shape.Element(OdfNs.Draw + "text-box") ?? shape;
            return string.Join(' ', new[] { shape.Name.LocalName, (string?)style.Attribute(OdfNs.Style + "parent-style-name"), runs, $"{Pad("left")}/{Pad("top")}/{Pad("right")}/{Pad("bottom")}",
                (string?)look.Attribute(OdfNs.Draw + "textarea-vertical-align"), (string?)shape.Element(OdfNs.Draw + "enhanced-geometry")?.Attribute(OdfNs.Draw + "text-rotate-angle") is { } turn ? "turned " + turn : null,
                string.Join('+', inner.Descendants().Where(e => e.Name.LocalName is "table" or "image" or "list" or "page-number").Select(e => (e.Name.Namespace == OdfNs.Loext ? "loext:" : "") + e.Name.LocalName)) }.Where(s => s is { Length: > 0 }));
        }));
    }

    /// <summary>The shapes of a document or a slide as Office has them: how the lines run, the insets at the left, the top, the right and the bottom, where the words stand, and what they hold.</summary>
    static string Back(byte[] file, bool slides = false)
    {
        using var package = new ZipArchive(new MemoryStream(slides ? Deck(file) : Text(file)));
        using var part = package.GetEntry(slides ? "ppt/slides/slide1.xml" : "word/document.xml")!.Open();
        return string.Join('|', XElement.Load(part).Descendants().Where(e => e.Name == wps + "bodyPr" || e.Name == a + "bodyPr").Select(body =>
        {
            string Inset(string name, long otherwise) => Math.Round(((long?)body.Attribute(name) ?? otherwise) / 12700.0, 1).ToString(CultureInfo.InvariantCulture);
            var holder = body.Parent!;
            return string.Join(' ', new[] { (string?)body.Attribute("vert") is { } vert and not "horz" ? vert : null, $"{Inset("lIns", 91440)}/{Inset("tIns", 45720)}/{Inset("rIns", 91440)}/{Inset("bIns", 45720)}", (string?)body.Attribute("anchor") ?? "t",
                (string?)body.Attribute("anchorCtr") == "1" ? "ctr" : null, (string?)body.Attribute("upright") == "1" ? "upright" : null, (string?)body.Attribute("rot") is { } rot and not "0" ? "turned " + long.Parse(rot, CultureInfo.InvariantCulture) / 60000 : null,
                string.Join('+', holder.Descendants().Where(e => e.Name == w + "tbl" || e.Name.LocalName == "pic" || e.Name == w + "numPr" || e.Name == w + "instrText").Select(e => e.Name.LocalName == "instrText" ? e.Value.Trim() : e.Name.LocalName)) }
                .Where(s => s is { Length: > 0 }));
        }));
    }

    static string? Cut(byte[] file) => Content(file).Descendants(OdfNs.Style + "graphic-properties").Attributes(OdfNs.Style + "overflow-behavior").SingleOrDefault()?.Value;

    static byte[] Text(byte[] file)
    {
        using var document = WordDocument.Open(file);
        return document.ToArray(WordFormat.OpenXml);
    }

    static byte[] Deck(byte[] file)
    {
        using var deck = PresentationDocument.Open(file);
        return deck.ToArray(PresentationFormat.OpenXml);
    }

    static byte[] Odt(byte[] file)
    {
        using var document = WordDocument.Open(file);
        return document.ToArray(WordFormat.OpenDocument);
    }

    // ---------------------------------------------------------------- texts

    /// <summary>What only a frame of the text shows makes the words of a shape one; plain words in one that stands at a side say all that they look like themselves.</summary>
    void Held()
    {
        var file = Odt(Word(P(Shape("ellipse", Table("in a cell") + P("after")))));
        Is("a table in an ellipse", "custom-shape Frame 7.2/3.6/7.2/3.6 top loext:table", Told(file));
        Is("a table in an ellipse, back", "7.2/3.6/7.2/3.6 t tbl", Back(file));
        file = Odt(Word(P(Shape("ellipse", P(Picture)))));
        Is("a picture in an ellipse", ("custom-shape Frame 7.2/3.6/7.2/3.6 top image", "7.2/3.6/7.2/3.6 t pic"), (Told(file), Back(file)));
        file = Odt(Word(P(Shape("ellipse", P("one", "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>"), side: "left"))));
        Is("a list in an ellipse at the left", ("custom-shape Frame 7.2/3.6/7.2/3.6 top list", "7.2/3.6/7.2/3.6 t numPr"), (Told(file), Back(file)));
        file = Odt(Word(P(Shape("ellipse", P("<w:fldSimple w:instr=\" PAGE \"><w:r><w:t>1</w:t></w:r></w:fldSimple>"), side: "left"))));
        Is("a field in an ellipse at the left", ("custom-shape Frame 7.2/3.6/7.2/3.6 top page-number", "7.2/3.6/7.2/3.6 t PAGE"), (Told(file), Back(file)));
        // The words of a frame would stand beside such an ellipse: these stay words of a drawing, which know nothing of the common styles.
        file = Odt(Word(P(Shape("ellipse", P("big words", "<w:pStyle w:val=\"Big\"/>"), side: "left"))));
        Is("words in an ellipse at the left", "custom-shape 7.2/3.6/7.2/3.6 top", Told(file));
        var content = Content(file);
        var paragraph = content.Descendants(OdfNs.Draw + "custom-shape").Elements(OdfNs.Text + "p").Single();
        Is("what they say of themselves", "20pt Arial", content.Descendants(OdfNs.Style + "style").Single(s => (string?)s.Attribute(OdfNs.Style + "name") == (string?)paragraph.Attribute(OdfNs.Text + "style-name")).Element(OdfNs.Style + "text-properties") is { } said
            ? (string?)said.Attribute(OdfNs.Fo + "font-size") + " " + ((string?)said.Attribute(OdfNs.Style + "font-name") ?? (string?)said.Attribute(OdfNs.Fo + "font-family")) : "nothing");
        using (var back = WordDocument.Open(Text(file)))
            Is("the words, back", "big words", string.Join('|', back.TextBoxParagraphs(back.Beginning!.Value, 0).Select(back.Text)));
        // A line around keeps the words of Word's shapes half its width further in: those of a frame do not know it.
        file = Odt(Word(P(Shape("ellipse", Table("in a cell") + P("after"), line: "127000"))));
        Is("a thick line around a frame's words", ("custom-shape Frame 12.2/8.6/12.2/8.6 top loext:table", "7.2/3.6/7.2/3.6 t tbl"), (Told(file), Back(file)));
        file = Odt(Word(P(Shape("ellipse", P("words"), line: "127000", side: "left"))));
        Is("a thick line around a drawing's words", ("custom-shape 7.2/3.6/7.2/3.6 top", "7.2/3.6/7.2/3.6 t"), (Told(file), Back(file)));
    }

    /// <summary>LibreOffice places a group in the line lower by its upper margin, and off the page: a rectangle nobody sees holds its room instead.</summary>
    void Groups()
    {
        var group = "<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"2540000\" cy=\"1270000\"/><wp:effectExtent l=\"0\" t=\"508000\" r=\"0\" b=\"127000\"/><wp:docPr id=\"1\" name=\"Group\"/><a:graphic>"
            + "<a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"5080000\" cy=\"1270000\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"5080000\" cy=\"1270000\"/></a:xfrm></wpg:grpSpPr>"
            + $"<wps:wsp><wps:cNvPr id=\"2\" name=\"Two\"/><wps:cNvSpPr/>{Properties("ellipse", "", "")}<wps:txbx><w:txbxContent>{Table("in a cell")}{P("after")}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"
            + $"<wps:wsp><wps:cNvPr id=\"3\" name=\"Three\"/><wps:cNvSpPr/>{Properties("rect", "", "", "<a:off x=\"2540000\" y=\"0\"/>")}<wps:bodyPr/></wps:wsp></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
        var file = Odt(Word(P(group)));
        var room = Content(file).Descendants(OdfNs.Draw + "g").Single();
        var first = room.Elements().First(e => e.Name.Namespace == OdfNs.Draw);
        Is("the room of a group in the line", ("rect", "0/-40/200/150"), (first.Name.LocalName, string.Join('/', new[] { "x", "y", "width", "height" }.Select(n => Points((string?)first.Attribute(OdfNs.Svg + n))))));
        Is("a table in a group", "custom-shape Frame 7.2/3.6/7.2/3.6 top loext:table", Told(file).Split('|')[0]);
        using var package = new ZipArchive(new MemoryStream(Text(file)));
        using var part = package.GetEntry("word/document.xml")!.Open();
        var back = XElement.Load(part).Descendants(wp + "inline").First();
        // Its room is the group's own then: nothing stands elsewhere.
        Is("the group, back", (2, "0/0/0/0", "2540000/1905000"), (back.Descendants(wps + "wsp").Count(),
            string.Join('/', new[] { "l", "t", "r", "b" }.Select(n => (string?)back.Element(wp + "effectExtent")?.Attribute(n))), (string?)back.Element(wp + "extent")!.Attribute("cx") + "/" + (string?)back.Element(wp + "extent")!.Attribute("cy")));
    }

    /// <summary>What Word leaves below the last words, LibreOffice never counts: it is said as a padding, and is the paragraph's again on the way back.</summary>
    void Rooms()
    {
        foreach (var (what, look, more) in new[] { ("a distance below", "<w:spacing w:after=\"200\"/>", 10.0), ("lines of one and a half", "<w:spacing w:line=\"360\" w:lineRule=\"auto\"/>", 5.8), ("neither", "", 0.0) })
        {
            foreach (var (anchor, name) in new[] { ("ctr", "middle"), ("b", "bottom"), ("t", "top") })
            {
                var file = Odt(Word(P(Shape("rect", P("words", look), $"anchor=\"{anchor}\""))));
                var below = (3.6 + (anchor == "t" ? 0 : more)).ToString("0.#", CultureInfo.InvariantCulture);
                Is($"{what}, words at the {name}", ($"frame Frame 7.2/3.6/7.2/{below} {name}", $"7.2/3.6/7.2/3.6 {anchor}"), (Told(file), Back(file)));
                using var package = new ZipArchive(new MemoryStream(Text(file)));
                using var part = package.GetEntry("word/document.xml")!.Open();
                Is($"{what}, words at the {name}, the paragraph back", look.Contains("after", StringComparison.Ordinal) ? "200" : "0",
                    (string?)XElement.Load(part).Descendants(w + "txbxContent").Descendants(w + "spacing").FirstOrDefault()?.Attribute(w + "after") ?? "0");
            }
        }
    }

    /// <summary>The paddings of a text that is turned count from the text in LibreOffice, from the page in Office.</summary>
    void Turned()
    {
        const string Four = "lIns=\"127000\" tIns=\"254000\" rIns=\"381000\" bIns=\"508000\"";
        foreach (var (vert, frame, drawing) in new[] { ("horz", "10/20/30/40", "10/20/30/40"), ("vert", "20/30/40/10", "20/30/40/10"), ("vert270", "20/10/40/30", "40/10/20/30"), ("eaVert", "20/30/40/10", "20/30/40/10") })
        {
            var (runs, back) = (vert switch { "vert" => "tb-rl90 ", "vert270" => "bt-lr ", "eaVert" => "tb-rl ", _ => "" }, vert == "horz" ? "" : vert + " ");
            foreach (var (what, shape, wanted) in new[]
            {
                ("a box", Shape("rect", P("words"), $"vert=\"{vert}\" {Four}"), $"frame Frame {runs}{frame} top"),
                ("an ellipse", Shape("ellipse", Table("in a cell") + P("after"), $"vert=\"{vert}\" {Four}"), $"custom-shape Frame {runs}{frame} top loext:table"),
                ("an ellipse at the left", Shape("ellipse", P("words"), $"vert=\"{vert}\" {Four}", side: "left"), $"custom-shape {runs}{drawing}"),
            })
            {
                var file = Odt(Word(P(shape)));
                var told = Told(file);
                Is($"insets of {what}, {vert}", wanted, what.EndsWith("left", StringComparison.Ordinal) ? string.Join(' ', told.Split(' ').SkipLast(1)) : told);
                Is($"insets of {what}, {vert}, back", $"{back}10/20/30/40 t{(what == "an ellipse" ? " tbl" : "")}", Back(file));
                // Of two words for one thing LibreOffice takes either, as it happens, in a style that says some thirty things.
                Is($"one word for the way of the lines of {what}, {vert}", vert == "horz" ? 0 : 1, Content(file).Descendants(OdfNs.Style + "graphic-properties").Attributes().Count(x => x.Name.LocalName == "writing-mode"));
            }
        }
    }

    /// <summary>A text that stands level in a shape that is turned takes the turn back; its room lies the other way round in one on its side.</summary>
    void Upright()
    {
        // The room as far from the corner of the box round the turned shape as it is in Word, 223.2 by 186.6 points or 100 by 200; on its side what its insets leave is turned.
        foreach (var (turn, mirrored, own, area) in new[] { (30, "", "30", "11603 43301 211603 143301"), (90, "", "90", "-3600 3600 103600 196400"), (0, "flipV=\"1\"", "180", "0 0 200000 100000"), (90, "flipH=\"1\"", "90", "-3600 3600 103600 196400") })
        {
            var file = Odt(Word(P(Shape("rect", P("words"), "upright=\"1\"", side: "left", turn: $"rot=\"{turn * 60000}\" {mirrored}"))));
            var geometry = Content(file).Descendants(OdfNs.Draw + "enhanced-geometry").SingleOrDefault();
            Is($"level words in a box turned by {turn} {mirrored}", (own, area), ((string?)geometry?.Attribute(OdfNs.Draw + "text-rotate-angle"), (string?)geometry?.Attribute(OdfNs.Draw + "text-areas")));
            Is($"level words in a box turned by {turn} {mirrored}, back", "7.2/3.6/7.2/3.6 t upright", Back(file));
        }
    }

    /// <summary>
    /// The room of words that are a drawing's, by where Word has them: the room it has before the shape is turned over, or turned while they stand level; high enough for
    /// every line Word shows at least half of; and as much higher as LibreOffice sets the letters lower. On the way back it is the one the shape itself has.
    /// </summary>
    void Places()
    {
        // The words of this shape have 175 of its 200 points.
        const string Tight = "tIns=\"571500\" bIns=\"571500\"";
        var line = P("words");
        foreach (var (what, words, body, turn, wanted, cut) in new[]
        {
            ("words that fit", line, "", "", "", false), ("in a shape turned over", line, "", "flipV=\"1\"", "0/0/175/100 180", false), ("in a shape turned over and on its side", line, "", "rot=\"5400000\" flipV=\"1\"", "0/0/175/100 270", false),
            ("in a mirrored shape", line, "", "flipH=\"1\"", "25/0/200/100 0", false), ("in a shape turned both ways", line, "", "flipH=\"1\" flipV=\"1\"", "25/0/200/100 180", false),
            // 160.6 by 92.8 points within the insets, the other way round, 12.5 to the left of the shape's middle, in a box of 100 by 200.
            ("level in a shape on its side", line, "upright=\"1\"", "rot=\"5400000\"", "-16.1/16.1/91.1/183.9 90", false), ("level in a turned shape", line, "upright=\"1\"", "rot=\"10800000\"", "0/0/175/100 180", false),
            ("a line a little too high", line, Tight, "", "0/0/175/101.5 0", false), ("two lines, one with room", line + line, Tight, "", "0/0/175/101.5 0", true),
            // Word shows it as high as its words need, whatever it says: 23 points and its insets.
            ("growing", line + line, Tight + " grows", "", "0/0/171.8/113 0", false),
            ("lines apart", P("words", "<w:spacing w:line=\"480\" w:lineRule=\"auto\"/>"), "", "", "0/-11.5/175/88.5 0", false),
            ("lines apart in the middle", P("words", "<w:spacing w:line=\"480\" w:lineRule=\"auto\"/>"), "anchor=\"ctr\"", "", "0/-5.8/175/94.3 0", false),
            ("lines apart at the bottom", P("words", "<w:spacing w:line=\"480\" w:lineRule=\"auto\"/>"), "anchor=\"b\"", "", "", false),
            ("room above", P("words", "<w:spacing w:before=\"240\"/>"), "", "", "0/12/175/112 0", false),
            ("lines that run down, apart", P("words", "<w:spacing w:line=\"480\" w:lineRule=\"auto\"/>"), "vert=\"vert\"", "", "11.5/0/186.5/100 0", false),
        })
        {
            var shape = Shape("homePlate", words, body.Replace(" grows", "", StringComparison.Ordinal), side: "right", turn: turn);
            if (body.Contains("grows", StringComparison.Ordinal))
                shape = shape.Replace("/></wps:wsp>", "><a:spAutoFit/></wps:bodyPr></wps:wsp>", StringComparison.Ordinal);
            var file = Odt(Word(P(shape)));
            Is("the room of words, " + what, (wanted.Length > 0 ? wanted : "0/0/175/100 0", cut ? "clip" : null), (Area(file), Cut(file)));
            using var before = new ZipArchive(new MemoryStream(Word(P(shape))));
            using var after = new ZipArchive(new MemoryStream(Text(file)));
            Is("the room of words, back, " + what, Stands(before), Stands(after));
        }
        // The words of a frame keep no distance below zero: their room is as much larger.
        var beyond = Odt(Word(P(Shape("ellipse", Table("in a cell") + P("after"), "lIns=\"-47625\" tIns=\"0\" rIns=\"-95250\" bIns=\"0\""))));
        Is("the room of a frame's words beyond the shape", ("25.5/14.6/178.2/85.4 0", "-3.8/0/-7.5/0 t tbl"), (Area(beyond), Back(beyond)));

        static string Area(byte[] file)
        {
            var geometry = Content(file).Descendants(OdfNs.Draw + "enhanced-geometry").Single();
            var turned = (string?)geometry.Parent!.Attribute(OdfNs.Draw + "transform") is { } said && said.StartsWith("rotate(", StringComparison.Ordinal) ? double.Parse(said[7..said.IndexOf(')', StringComparison.Ordinal)], CultureInfo.InvariantCulture) : 0;
            return string.Join('/', ((string?)geometry.Attribute(OdfNs.Draw + "text-areas") ?? "-").Split(' ').Select(v => Math.Round(double.Parse(v, CultureInfo.InvariantCulture) / 1000, 1, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture)))
                + " " + (int)Math.Round(-turned * 180 / Math.PI);
        }

        // How the shape is turned, and what its words say of their room.
        static string Stands(ZipArchive package)
        {
            using var part = package.GetEntry("word/document.xml")!.Open();
            var shape = XElement.Load(part).Descendants(wps + "wsp").Single();
            var (turn, body) = (shape.Descendants(a + "xfrm").Single(), shape.Element(wps + "bodyPr")!);
            return string.Join(' ', new[] { "rot", "flipH", "flipV" }.Select(n => (string?)turn.Attribute(n) ?? "0")) + " " + (string?)shape.Descendants(a + "prstGeom").Single().Attribute("prst") + " "
                + string.Join('/', new[] { ("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720) }.Select(i => Math.Round(((long?)body.Attribute(i.Item1) ?? i.Item2) / 12700.0, 1).ToString(CultureInfo.InvariantCulture)))
                + ((string?)body.Attribute("upright") == "1" ? " level" : "") + " " + ((string?)body.Attribute("vert") ?? "horz") + (body.Element(a + "spAutoFit") != null ? " grows" : "");
        }
    }

    // ---------------------------------------------------------------- slides

    static string SlideShape(string words, string body, string turn = "", bool box = false, string preset = "rect") =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"One\"/><p:cNvSpPr{(box ? " txBox=\"1\"" : "")}/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm {turn}><a:off x=\"0\" y=\"0\"/><a:ext cx=\"2540000\" cy=\"1270000\"/></a:xfrm><a:prstGeom prst=\"{preset}\"><a:avLst/></a:prstGeom></p:spPr>"
        + $"<p:txBody><a:bodyPr {body}/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\"/><a:t>{words}</a:t></a:r></a:p></p:txBody></p:sp>";

    /// <summary>A presentation with one slide, whose shapes are given.</summary>
    static byte[] Slide(string shapes)
    {
        const string types = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>", kind = "application/vnd.openxmlformats-officedocument.presentationml.",
            relations = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">", type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        var declared = $"xmlns:p=\"{p}\" xmlns:a=\"{a}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        const string tree = "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>";
        string Override(string part, string of) => $"<Override PartName=\"/ppt/{part}.xml\" ContentType=\"{kind}{of}+xml\"/>";
        var colors = string.Concat(new[] { "dk1:000000", "lt1:FFFFFF", "dk2:000000", "lt2:FFFFFF", "accent1:4472C4", "accent2:ED7D31", "accent3:A5A5A5", "accent4:FFC000", "accent5:5B9BD5", "accent6:70AD47", "hlink:0563C1", "folHlink:954F72" }
            .Select(c => $"<a:{c.Split(':')[0]}><a:srgbClr val=\"{c.Split(':')[1]}\"/></a:{c.Split(':')[0]}>"));
        const string font = "<a:latin typeface=\"Arial\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/>", fill = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>", outline = "<a:ln w=\"9525\">" + fill + "</a:ln>", none = "<a:effectStyle><a:effectLst/></a:effectStyle>";
        return Package(
            ("[Content_Types].xml", types + Override("presentation", "presentation.main") + Override("slides/slide1", "slide") + Override("slideLayouts/slideLayout1", "slideLayout") + Override("slideMasters/slideMaster1", "slideMaster")
                + "<Override PartName=\"/ppt/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/></Types>"),
            ("_rels/.rels", $"{relations}<Relationship Id=\"rId1\" Type=\"{type}officeDocument\" Target=\"ppt/presentation.xml\"/></Relationships>"),
            ("ppt/presentation.xml", $"<p:presentation {declared}><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId1\"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId2\"/></p:sldIdLst><p:sldSz cx=\"9144000\" cy=\"6858000\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>"),
            ("ppt/_rels/presentation.xml.rels", $"{relations}<Relationship Id=\"rId1\" Type=\"{type}slideMaster\" Target=\"slideMasters/slideMaster1.xml\"/><Relationship Id=\"rId2\" Type=\"{type}slide\" Target=\"slides/slide1.xml\"/></Relationships>"),
            ("ppt/slides/slide1.xml", $"<p:sld {declared}><p:cSld><p:spTree>{tree}{shapes}</p:spTree></p:cSld></p:sld>"),
            ("ppt/slides/_rels/slide1.xml.rels", $"{relations}<Relationship Id=\"rId1\" Type=\"{type}slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/></Relationships>"),
            ("ppt/slideLayouts/slideLayout1.xml", $"<p:sldLayout {declared} type=\"blank\"><p:cSld name=\"Blank\"><p:spTree>{tree}</p:spTree></p:cSld></p:sldLayout>"),
            ("ppt/slideLayouts/_rels/slideLayout1.xml.rels", $"{relations}<Relationship Id=\"rId1\" Type=\"{type}slideMaster\" Target=\"../slideMasters/slideMaster1.xml\"/></Relationships>"),
            ("ppt/slideMasters/slideMaster1.xml", $"<p:sldMaster {declared}><p:cSld><p:spTree>{tree}</p:spTree></p:cSld><p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>"
                + "<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst></p:sldMaster>"),
            ("ppt/slideMasters/_rels/slideMaster1.xml.rels", $"{relations}<Relationship Id=\"rId1\" Type=\"{type}slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/><Relationship Id=\"rId2\" Type=\"{type}theme\" Target=\"../theme/theme1.xml\"/></Relationships>"),
            ("ppt/theme/theme1.xml", $"<a:theme xmlns:a=\"{a}\" name=\"One\"><a:themeElements><a:clrScheme name=\"One\">{colors}</a:clrScheme><a:fontScheme name=\"One\"><a:majorFont>{font}</a:majorFont><a:minorFont>{font}</a:minorFont></a:fontScheme>"
                + $"<a:fmtScheme name=\"One\"><a:fillStyleLst>{fill}{fill}{fill}</a:fillStyleLst><a:lnStyleLst>{outline}{outline}{outline}</a:lnStyleLst><a:effectStyleLst>{none}{none}{none}</a:effectStyleLst><a:bgFillStyleLst>{fill}{fill}{fill}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"));
    }

    static byte[] Odp(byte[] file)
    {
        using var deck = PresentationDocument.Open(file);
        return deck.ToArray(PresentationFormat.OpenDocument);
    }

    /// <summary>On slides a frame of text turns its lines only downwards, by the common word; where the first line stands is said by the shape where the letters are not turned.</summary>
    void Slides()
    {
        const string Four = "lIns=\"127000\" tIns=\"254000\" rIns=\"381000\" bIns=\"508000\"";
        foreach (var (vert, anchor, box, wanted) in new[]
        {
            ("vert", "t", true, "frame tb-rl90 20/30/40/10 top"), ("vert270", "t", true, "custom-shape bt-lr 40/10/20/30 top"), ("eaVert", "t", true, "frame tb-rl 20/30/40/10 justify"),
            ("vert", "b", false, "custom-shape tb-rl90 20/30/40/10 bottom"), ("vert270", "ctr", false, "custom-shape bt-lr 40/10/20/30 middle"), ("eaVert", "b", false, "custom-shape tb-rl 20/30/40/10 justify"),
        })
        {
            var file = Odp(Slide(SlideShape("words", $"vert=\"{vert}\" anchor=\"{anchor}\" {Four}", box: box)));
            Is($"{(box ? "a text box" : "a shape")} on a slide, {vert}, {anchor}", (wanted, $"{vert} 10/20/30/40 {anchor}"), (Told(file), Back(file, slides: true)));
        }
        foreach (var (anchor, ctr, across, down) in new[] { ("t", 0, "right", "justify"), ("ctr", 0, "center", "justify"), ("b", 1, "left", "middle") })
        {
            var file = Odp(Slide(SlideShape("words", $"vert=\"eaVert\" anchor=\"{anchor}\" anchorCtr=\"{ctr}\"")));
            var look = Content(file).Descendants(OdfNs.Style + "graphic-properties").Single(e => e.Attribute(OdfNs.Draw + "textarea-horizontal-align") != null);
            Is($"where lines stand that run down, {anchor} {ctr}", (across, down, $"eaVert 7.2/3.6/7.2/3.6 {anchor}{(ctr == 1 ? " ctr" : "")}"),
                ((string?)look.Attribute(OdfNs.Draw + "textarea-horizontal-align"), (string?)look.Attribute(OdfNs.Draw + "textarea-vertical-align"), Back(file, slides: true)));
        }
        foreach (var said in new[] { "clip", "ellipsis", "overflow" })
        {
            var file = Odp(Slide(SlideShape("words", $"vertOverflow=\"{said}\"")));
            using var package = new ZipArchive(new MemoryStream(Deck(file)));
            using var part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
            Is("what finds no room on a slide, " + said, said == "overflow" ? (null, null) : ("clip", "clip"), (Cut(file), (string?)XElement.Load(part).Descendants(a + "bodyPr").Single().Attribute("vertOverflow")));
        }
        // A turn of its own counts against the clock, in a mirrored shape too, where Office's own counts the other way round.
        foreach (var (turn, rot, own) in new[] { ("", 12, "-12"), ("flipH=\"1\"", 12, "12"), ("rot=\"1800000\"", 12, "-12") })
        {
            var file = Odp(Slide(SlideShape("words", $"rot=\"{rot * 60000}\"", turn)));
            Is($"words turned by {rot} in a shape {turn}", (own, $"7.2/3.6/7.2/3.6 t turned {rot}"), ((string?)Content(file).Descendants(OdfNs.Draw + "enhanced-geometry").Single().Attribute(OdfNs.Draw + "text-rotate-angle"), Back(file, slides: true)));
        }
        foreach (var (turn, own) in new[] { ("rot=\"1800000\"", "30"), ("rot=\"5400000\" flipV=\"1\"", "270") })
        {
            var file = Odp(Slide(SlideShape("words", "upright=\"1\"", turn)));
            Is($"level words in a shape {turn}", (own, "7.2/3.6/7.2/3.6 t upright"), ((string?)Content(file).Descendants(OdfNs.Draw + "enhanced-geometry").Single().Attribute(OdfNs.Draw + "text-rotate-angle"), Back(file, slides: true)));
        }
        // What is not to be seen says so in LibreOffice's word; the layer of such things the standard has for shapes, not for groups.
        var hidden = SlideShape("words", "").Replace("name=\"One\"", "name=\"One\" hidden=\"1\"");
        var group = $"<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"9\" name=\"All\" hidden=\"1\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"2540000\" cy=\"1270000\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"2540000\" cy=\"1270000\"/></a:xfrm></p:grpSpPr>{SlideShape("words", "")}</p:grpSp>";
        foreach (var (what, shape, wanted) in new[] { ("shape", hidden, "custom-shape none Invisible"), ("group", group, "g none no layer") })
        {
            var file = Odp(Slide(shape));
            var unseen = Content(file).Descendants().Single(e => e.Attribute(OdfNs.DrawOoo + "display") != null);
            using var package = new ZipArchive(new MemoryStream(Deck(file)));
            using var part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
            Is($"a hidden {what} on a slide", (wanted, 1), ($"{unseen.Name.LocalName} {(string?)unseen.Attribute(OdfNs.DrawOoo + "display")} {(string?)unseen.Attribute(OdfNs.Draw + "layer") ?? "no layer"}",
                XElement.Load(part).Descendants(p + "cNvPr").Count(e => (string?)e.Attribute("hidden") is "1" or "true")));
        }
    }

    // ---------------------------------------------------------------- files of others

    const string Declared = "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\""
        + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\""
        + " xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\" office:version=\"1.3\"";

    const string Four = "draw:stroke=\"none\" fo:padding-left=\"10pt\" fo:padding-top=\"20pt\" fo:padding-right=\"30pt\" fo:padding-bottom=\"40pt\"";

    /// <summary>A file of another program with one shape of 200 by 100 points.</summary>
    static byte[] Other(string kind, string style, string shape, string generator = "Other/1.0", string more = "") => Encoding.UTF8.GetBytes(
        $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document {Declared} office:mimetype=\"application/vnd.oasis.opendocument.{kind}\"><office:meta><meta:generator>{generator}</meta:generator></office:meta><office:styles><style:style style:name=\"Standard\" style:family=\"paragraph\"/>"
        + $"<style:style style:name=\"Frame\" style:family=\"graphic\"/></office:styles><office:automatic-styles>{style}</office:automatic-styles><office:body>"
        + (kind == "text" ? $"<office:text><text:p text:style-name=\"Standard\">Go {shape}</text:p>{more}</office:text>" : $"<office:presentation><draw:page draw:name=\"p1\">{shape}</draw:page></office:presentation>") + "</office:body></office:document>");

    static string Drawn(string inside, string geometry = "", string words = "<text:p>words</text:p>") =>
        $"<draw:custom-shape {inside} draw:style-name=\"g\" svg:width=\"200pt\" svg:height=\"100pt\">{words}<draw:enhanced-geometry svg:viewBox=\"0 0 200 100\" draw:type=\"non-primitive\" draw:enhanced-path=\"M 0 0 L 200 0 200 100 0 100 Z N\" {geometry}/></draw:custom-shape>";

    void Read()
    {
        static string Style(string properties, string parent = "", string mode = "") =>
            $"<style:style style:name=\"g\" style:family=\"graphic\"{(parent.Length > 0 ? $" style:parent-style-name=\"{parent}\"" : "")}><style:graphic-properties {properties}/>{(mode.Length > 0 ? $"<style:paragraph-properties style:writing-mode=\"{mode}\"/>" : "")}</style:style>";
        // LibreOffice counts the paddings of turned words from the words, and the two kinds of words in shapes of texts differ where they run up.
        foreach (var (parent, mode, wanted) in new[]
        {
            ("Frame", "tb-rl90", "vert 40/10/20/30 t"), ("Frame", "bt-lr", "vert270 20/10/40/30 t"), ("", "tb-rl90", "vert 40/10/20/30 t"), ("", "bt-lr", "vert270 20/30/40/10 t"), ("Frame", "tb-rl", "eaVert 40/10/20/30 t"), ("Frame", "tb-lr", "mongolianVert 20/10/40/30 t"),
        })
            Is($"words that run {mode} in a shape {parent}", wanted, Back(Other("text", Style($"{Four} loext:writing-mode=\"{mode}\"", parent), Drawn("text:anchor-type=\"paragraph\""))));
        Is("turned words in a frame of text", "vert 40/10/20/30 t", Back(Other("text", Style($"{Four} loext:writing-mode=\"tb-rl90\"", "Frame"), "<draw:frame draw:style-name=\"g\" text:anchor-type=\"paragraph\" svg:width=\"200pt\" svg:height=\"100pt\"><draw:text-box><text:p>words</text:p></draw:text-box></draw:frame>")));
        Is("turned words on a slide", "vert 40/10/20/30 t", Back(Other("presentation", Style(Four, mode: "tb-rl90"), Drawn("svg:x=\"0pt\" svg:y=\"0pt\"")), slides: true));
        // PowerPoint counts them from the page, and says where the lines stand by the shape.
        Is("turned words on a slide of PowerPoint", "vert 10/20/30/40 b", Back(Other("presentation", Style($"{Four} draw:textarea-vertical-align=\"top\" draw:textarea-horizontal-align=\"left\"", mode: "sideways-rl"), Drawn("svg:x=\"0pt\" svg:y=\"0pt\""), "MicrosoftOffice/16.0 MicrosoftPowerPoint"), slides: true));
        Is("words that take the turn of their shape back", "7.1/3.5/7.1/3.5 t turned 270", Back(Other("presentation", Style("draw:stroke=\"none\" fo:padding=\"0.25cm\" fo:padding-left=\"0.25cm\" fo:padding-top=\"0.125cm\" fo:padding-right=\"0.25cm\" fo:padding-bottom=\"0.125cm\""),
            Drawn("draw:transform=\"rotate(-1.5707963) translate(200pt 0pt)\"", "draw:text-rotate-angle=\"90\"")), slides: true).Replace("turned -90", "turned 270", StringComparison.Ordinal));
        // Those that are a frame of the text stand level all the same, whatever turn they or their shape have: as far from the corner of the box round it as they say.
        Is("a frame's words with a turn of their own", "0/0/0/0 t", Back(Other("text", Style("draw:stroke=\"none\"", "Frame"), Drawn("text:anchor-type=\"paragraph\"", "draw:text-rotate-angle=\"-270\""))));
        // In a shape on its side Word has their room of 200 by 100 points as one of 100 by 200, whose middle is 50 points to the right of the shape's and above it.
        Is("a frame's words in a shape on its side", "100/-100/0/0 t upright", Back(Other("text", Style("draw:stroke=\"none\"", "Frame"), Drawn("text:anchor-type=\"paragraph\" draw:transform=\"rotate(-1.5707963) translate(100pt 0pt)\""))));
        // A shape that holds a table and nothing else has words all the same.
        const string table = "<loext:table table:name=\"T\"><loext:table-column/><loext:table-row><loext:table-cell office:value-type=\"string\"><text:p>in a cell</text:p></loext:table-cell></loext:table-row></loext:table>";
        Is("a shape with nothing but a table", "0/0/0/0 t tbl", Back(Other("text", Style("draw:stroke=\"none\"", "Frame"), Drawn("text:anchor-type=\"paragraph\"", words: table))));
        // The line around the words of a frame does not keep them away, where Word's would by half its width.
        Is("a thick line around a frame's words", "2/2/2/2 t", Back(Other("text", Style("draw:stroke=\"solid\" svg:stroke-width=\"10pt\" fo:padding-left=\"7pt\" fo:padding-top=\"7pt\" fo:padding-right=\"7pt\" fo:padding-bottom=\"7pt\"", "Frame"), Drawn("text:anchor-type=\"paragraph\""))));
    }

    /// <summary>A file of LibreOffice with a table in a shape that is changed keeps it in the words LibreOffice reads.</summary>
    void Kept()
    {
        const string table = "<loext:table table:name=\"T\"><loext:table-column/><loext:table-row><loext:table-cell office:value-type=\"string\"><text:p>in a cell</text:p></loext:table-cell></loext:table-row></loext:table><text:p>after</text:p>";
        var file = Other("text", "<style:style style:name=\"g\" style:family=\"graphic\" style:parent-style-name=\"Frame\"><style:graphic-properties draw:stroke=\"none\"/></style:style>", Drawn("text:anchor-type=\"paragraph\"", words: table), more: "<text:p>Below</text:p>");
        static string Tables(byte[] file) => string.Join('|', Content(file).Descendants().Where(e => e.Name.LocalName is "table" or "table-cell").Select(e => (e.Name.Namespace == OdfNs.Loext ? "loext:" : "table:") + e.Name.LocalName + (e.Name.LocalName == "table-cell" ? " " + e.Value : "")));
        using (var document = WordDocument.Open(file))
        {
            var below = document.Next(document.Beginning!.Value)!.Value;
            document.Replace(below, 0, 5, "Lower");
            Is("a table in a shape, another word changed", "loext:table|loext:table-cell in a cell", Tables(document.ToArray(WordFormat.OpenDocument)));
        }
        using (var document = WordDocument.Open(file))
        {
            var cell = document.TextBoxParagraphs(document.Beginning!.Value, 3).First(at => document.Text(at) == "in a cell");
            document.Replace(cell, 0, 2, "within");
            Is("a table in a shape, its own word changed", "loext:table|loext:table-cell within a cell", Tables(document.ToArray(WordFormat.OpenDocument)));
        }
    }

    // ---------------------------------------------------------------- Word's distances

    /// <summary>How far below the first each line of a document stands, in points.</summary>
    string Lines(byte[] file)
    {
        static IEnumerable<SceneItem> All(IEnumerable<SceneItem> items) => items.SelectMany(i => i is IHoldsItems holder ? All(holder.Items).Prepend(i) : [i]);
        var path = Path.Combine(at, "lines.docx");
        File.WriteAllBytes(path, file);
        var lines = DocxConverter.ToScenes(path).SelectMany(s => All(s.Items)).OfType<TextItem>().Where(t => t.Text.Trim().Length > 0).Select(t => t.Y).Distinct().ToList();
        return string.Join(' ', lines.Skip(1).Select(y => Math.Round(y - lines[0], 1).ToString(CultureInfo.InvariantCulture)));
    }

    /// <summary>
    /// Distances in hundredths of a line go before those in points; a line is 12 points, or that of the grid of the page; none of them leaves the others.
    /// The automatic distance goes before both. Lines of Arial of 10 points are 11.5 points high.
    /// </summary>
    void InLines()
    {
        const string Plain = "<w:docGrid w:linePitch=\"360\"/>", Grid = "<w:docGrid w:type=\"lines\" w:linePitch=\"312\"/>";
        foreach (var (what, spacing, grid, wanted) in new[]
        {
            ("one line before", "w:beforeLines=\"100\"", Plain, 12.0), ("one line before, five points as well", "w:beforeLines=\"100\" w:before=\"100\"", Plain, 12.0), ("none before, ten points as well", "w:beforeLines=\"0\" w:before=\"200\"", Plain, 10.0),
            ("half a line and automatic", "w:beforeLines=\"50\" w:beforeAutospacing=\"1\"", Plain, 14.0), ("one line before on a grid", "w:beforeLines=\"100\"", Grid, 15.6),
        })
        {
            var far = Lines(Word(P("one") + P("two", $"<w:spacing {spacing}/>"), grid)).Split(' ')[0];
            var near = Lines(Word(P("one") + P("two"), grid)).Split(' ')[0];
            Is(what, wanted, Math.Round(double.Parse(far, CultureInfo.InvariantCulture) - double.Parse(near, CultureInfo.InvariantCulture), 1));
        }
        // Of an automatic distance below the last words of a box in the middle half is seen above them, at its bottom all; above the first there is none.
        double Place(string anchor, string spacing) => double.Parse(Lines(Word(P("one") + P(Shape("rect", P("words", $"<w:spacing {spacing}/>"), $"anchor=\"{anchor}\"")))).Split(' ')[0], CultureInfo.InvariantCulture);
        foreach (var (anchor, wanted) in new[] { ("t", 0.0), ("ctr", -7.0), ("b", -14.0) })
            Is($"automatic distances of a box, {anchor}", wanted, Math.Round(Place(anchor, "w:beforeAutospacing=\"1\" w:afterAutospacing=\"1\"") - Place(anchor, "w:before=\"0\""), 1));
    }
}
