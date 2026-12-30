namespace XlsxCheck.Checks;

/// <summary>Frames of paragraphs, floating tables, drawings and text boxes in <see cref="OdfWrittenSteps"/>.</summary>
public sealed partial class OdfWrittenSteps
{
    const string Place = "<w:framePr w:w=\"2268\" w:h=\"1134\" w:hRule=\"atLeast\" w:hSpace=\"142\" w:vSpace=\"100\" w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"margin\" w:x=\"4000\" w:y=\"100\"/>";

    static string Sides(string side) => $"<w:pBdr>{string.Concat(new[] { "top", "left", "bottom", "right" }.Select(s => $"<w:{s} {side}/>"))}</w:pBdr>";

    /// <summary>Paragraphs that stand in a frame: other programs show a frame, this engine reads the paragraphs again.</summary>
    void FramedParagraphs()
    {
        const string single = "w:val=\"single\" w:sz=\"8\" w:space=\"6\" w:color=\"auto\"";
        var around = P("cc " + string.Join(' ', Enumerable.Repeat("mm", 80))) + P("dd");
        foreach (var (what, framed, before) in new[]
        {
            ("two paragraphs in a frame", P("aa", Place) + P("bb", Place), ""), ("words turned in a frame", P("aa bb", Place + "<w:textDirection w:val=\"btLr\"/>"), ""),
            ("a frame that begins a page", P("aa", Place + "<w:pageBreakBefore/>"), P("zz")), ("a frame with lines round it", P("aa", Place + Sides(single)) + P("bb", Place + Sides(single)), ""),
            ("a frame whose paragraphs have lines of their own", P("aa", Place + Sides(single)) + P("bb", Place), ""),
        })
        {
            var made = Text(what, Word(before + framed + around));
            Says(what, made.Said("draw:frame", "text:anchor-type", "svg:x", "svg:y", "svg:width", "w:framePr", "w:pBdr", "w:textDirection"), made.Said("text:p", "w:holder!"),
                made.Said("style:graphic-properties", "draw:stroke", "fo:border", "fo:padding", "fo:border-left", "fo:padding-left", "fo:padding-right", "fo:margin-right", "style:writing-mode"));
        }
        var head = Text("a frame in a header", Word(P("cc") + Section("<w:headerReference w:type=\"default\" r:id=\"header1\"/>"), parts: ("header1", P("aa", Place) + P("bb"))));
        Says("a frame in a header", head.Said("draw:frame", "text:anchor-type", "svg:x", "svg:y", "w:framePr"));
    }

    static string Table(string rows, string looks = "", int[]? columns = null) =>
        $"<w:tbl><w:tblPr>{looks}</w:tblPr><w:tblGrid>{string.Concat((columns ?? [2268, 2268]).Select(c => $"<w:gridCol w:w=\"{c}\"/>"))}</w:tblGrid>{rows}</w:tbl>";

    static string Row(params string[] cells) => $"<w:tr>{string.Concat(cells)}</w:tr>";

    static string High(int height, string rule, params string[] cells) => $"<w:tr><w:trPr><w:trHeight w:val=\"{height}\" w:hRule=\"{rule}\"/></w:trPr>{string.Concat(cells)}</w:tr>";

    static string Cell(string content, string looks = "", int width = 2268) => $"<w:tc><w:tcPr><w:tcW w:w=\"{width}\" w:type=\"dxa\"/>{looks}</w:tcPr>{(content.StartsWith("<w:", StringComparison.Ordinal) ? content : P(content))}</w:tc>";

    /// <summary>Tables that text goes round: other programs show a frame that holds one, this engine reads the table with its place.</summary>
    void FloatingTables()
    {
        const string floats = "<w:tblpPr w:leftFromText=\"141\" w:rightFromText=\"141\" w:topFromText=\"50\" w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpX=\"3000\" w:tblpY=\"200\"/>";
        var around = P("cc " + string.Join(' ', Enumerable.Repeat("mm", 80))) + P("dd");
        foreach (var (what, looks, mode) in new[] { ("a floating table", floats, 15), ("a floating table that keeps off others", floats + "<w:tblOverlap w:val=\"never\"/>", 15), ("a floating table of an older document", floats, 12) })
        {
            var made = Text(what, Word(P("zz") + Table(Row(Cell("aa"), Cell("bb")), looks) + around, mode: mode));
            Says(what, made.Said("draw:frame", "text:anchor-type", "svg:x", "svg:y", "w:tblpPr"), made.Said("style:graphic-properties", "loext:allow-overlap"), made.Said("text:p", "w:holder!"));
        }
        // The last thing of a text needs a paragraph that holds the frame.
        var last = Text("a floating table before a table", Word(P("zz") + Table(Row(Cell("aa"), Cell("bb")), floats) + Table(Row(Cell("ee"), Cell("ff"))) + P("")));
        Says("a floating table before a table", last.Said("text:p", "w:holder!"), last.Said("draw:frame", "svg:x", "svg:y"));
    }

    /// <summary>A shape beside or in the text: where it stands and what it says, its size in points.</summary>
    static string Shape(double wide, double high, string place, string words, string body = "", string anchor = "", string wrap = "<wp:wrapSquare wrapText=\"bothSides\"/>", string turned = "", string effect = "")
    {
        static int Emu(double points) => (int)(points * 12700);
        var inline = place.Length == 0;
        var inside = $"<wp:extent cx=\"{Emu(wide)}\" cy=\"{Emu(high)}\"/>{(effect.Length > 0 ? $"<wp:effectExtent {effect}/>" : "")}{(inline ? "" : wrap)}<wp:docPr id=\"1\" name=\"s\"/><a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">"
            + $"<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm {turned}><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emu(wide)}\" cy=\"{Emu(high)}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>"
            + (words.Length == 0 ? "" : $"<wps:txbx><w:txbxContent>{words}</w:txbxContent></wps:txbx>") + $"<wps:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" {(body.StartsWith('<') ? "" : body[..(body.IndexOf('<') is >= 0 and var k ? k : body.Length)])}>{(body.IndexOf('<') is >= 0 and var i ? body[i..] : "")}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic>";
        return "<w:r><w:drawing>" + (inline ? $"<wp:inline>{inside}</wp:inline>"
            : $"<wp:anchor simplePos=\"0\" relativeHeight=\"2\" behindDoc=\"0\" locked=\"0\" {(anchor.Contains("layoutInCell", StringComparison.Ordinal) ? "" : "layoutInCell=\"1\" ")}allowOverlap=\"1\" {anchor}><wp:simplePos x=\"0\" y=\"0\"/>{place}{inside}</wp:anchor>") + "</w:drawing></w:r>";
    }

    static string At(string across, double x, string down, double y) =>
        FormattableString.Invariant($"<wp:positionH relativeFrom=\"{across}\"><wp:posOffset>{x * 12700:0}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"{down}\"><wp:posOffset>{y * 12700:0}</wp:posOffset></wp:positionV>");

    /// <summary>Drawings whose place, outline or turn OpenDocument says otherwise than Word, or not at all.</summary>
    void Drawings()
    {
        var around = string.Join(' ', Enumerable.Repeat("mm", 120));
        var made = Text("a box that reaches beyond the page", Word(Around(Shape(100, 60, At("page", 540, "page", 800), P("aa")) + R("bb"))));
        Says("a box that reaches beyond the page", made.Said("draw:frame", "svg:x", "svg:y", "svg:width", "svg:height"));

        // The outline that words keep to, drawn by hand: the left half of the shape is free.
        const string outline = "<wp:wrapTight wrapText=\"bothSides\"><wp:wrapPolygon edited=\"1\"><wp:start x=\"10800\" y=\"0\"/><wp:lineTo x=\"10800\" y=\"21600\"/><wp:lineTo x=\"21600\" y=\"21600\"/><wp:lineTo x=\"21600\" y=\"0\"/><wp:lineTo x=\"10800\" y=\"0\"/></wp:wrapPolygon></wp:wrapTight>";
        made = Text("a shape with an outline of its own", Word(Around(Shape(160, 60, At("column", 150, "paragraph", 0), "", wrap: outline) + R(around))));
        Says("a shape with an outline of its own", made.Said("draw:custom-shape", "w:wrapPolygon", "w:effectExtent"));
        // Words keep nothing from the effects beside an outline.
        made = Text("an outline of a shape with effects", Word(Around(Shape(160, 60, At("column", 150, "paragraph", 0), "", wrap: outline, effect: "l=\"127000\" t=\"0\" r=\"254000\" b=\"63500\"") + R(around))));
        Says("an outline of a shape with effects", made.Said("draw:custom-shape", "w:effectExtent"), made.Looks("", "draw:custom-shape", "style:graphic-properties", "fo:margin-left", "fo:margin-right", "fo:margin-bottom"));

        foreach (var (what, turned, effect) in new[] { ("a shape turned in the line", "rot=\"2700000\"", "l=\"381000\" t=\"127000\" r=\"381000\" b=\"127000\""), ("a turned shape narrower than its bounds", "rot=\"5400000\"", "l=\"-254000\" t=\"254000\" r=\"-254000\" b=\"254000\"") })
        {
            made = Text(what, Word(P("aa") + Around(R("bb ") + Shape(100, 40, "", "", turned: turned, effect: effect) + R(" cc")) + P("dd")));
            Says(what, made.Said("draw:custom-shape", "text:anchor-type", "w:effectExtent"), made.Said("style:graphic-properties", "fo:margin-left!", "fo:margin-top", "fo:margin-right", "fo:margin-bottom"));
        }

        foreach (var (what, place, anchor, mode) in new[]
        {
            ("a drawing of a cell measured from the page", At("page", 20, "page", 10), "", 15), ("a drawing of a cell measured from the margins", At("margin", 20, "margin", 10), "", 15),
            ("a drawing of a cell that stands outside of it", At("page", 300, "paragraph", 40), "layoutInCell=\"0\"", 14),
        })
        {
            made = Text(what, Word(P("zz") + Table(Row(Cell("aa"), Cell(Around(Shape(50, 20, place, P("bb"), anchor: anchor) + R("cc dd ee ff"))))) + P("yy"), mode: mode));
            Says(what, made.Said("draw:frame", "svg:x", "svg:y"), made.Said("style:graphic-properties", "style:horizontal-rel!", "style:vertical-rel", "style:flow-with-text"));
        }
    }

    /// <summary>Boxes that are as large as their text, whatever size was saved.</summary>
    void FittedBoxes()
    {
        const string fits = "<a:spAutoFit/>";
        foreach (var (what, body, place) in new[]
        {
            ("a box higher than its text", fits, At("column", 100, "paragraph", 30)), ("a box wider than its turned text", "vert=\"vert270\"" + fits, At("column", 100, "paragraph", 30)),
            ("a box that does not break its text", "wrap=\"none\"" + fits, "<wp:positionH relativeFrom=\"column\"><wp:align>right</wp:align></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>381000</wp:posOffset></wp:positionV>"),
        })
        {
            var made = Text(what, Word(Around(Shape(120, 90, place, P("aa bb"), body) + R("cc " + string.Join(' ', Enumerable.Repeat("mm", 90))))));
            Says(what, made.Said("draw:frame", "svg:x", "svg:y", "svg:width", "svg:height"), made.Said("draw:text-box", "fo:min-height", "fo:min-width"));
        }
    }
}
