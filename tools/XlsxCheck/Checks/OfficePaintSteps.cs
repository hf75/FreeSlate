using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using SkiaSharp;
using XlsxCheck.Signed;

namespace XlsxCheck.Checks;

/// <summary>
/// What turned and mirrored shapes in the files of Excel, Word and PowerPoint are filled with, and the cells Excel prints for the sake of an object.
/// All that is wanted here was read from the pages these programs print of the same files.
/// </summary>
public sealed class OfficePaintSteps : PaintSteps
{
    public override string Name => "officepaint";

    public override void Run(string folder)
    {
        Fillings();
        Patterns();
        Reached();
    }

    const string Declared = "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"",
        Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>", Office = "application/vnd.openxmlformats-officedocument.", Links = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/",
        Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    /// <summary>A shape by the middle of its box and its own size (thousands of EMU), its transform's attributes, outline and paint.</summary>
    sealed record Drawn(int X, int Y, int Width, int Height, string Turn, string Outline, string Paint);

    static string Properties(Drawn s, (int X, int Y) at) => $"<a:xfrm {s.Turn}><a:off x=\"{at.X}000\" y=\"{at.Y}000\"/><a:ext cx=\"{s.Width}000\" cy=\"{s.Height}000\"/></a:xfrm>"
        + $"<a:prstGeom prst=\"{s.Outline}\"><a:avLst/></a:prstGeom>{s.Paint}";

    /// <summary>A package of Office from its parts, each with its type; "rels" of a part name what it needs.</summary>
    static byte[] Package(string main, params (string Name, string Type, string Text)[] parts)
    {
        static byte[] Bytes(string text) => Encoding.UTF8.GetBytes(Head + text);
        var held = new Dictionary<string, byte[]>
        {
            ["/[Content_Types].xml"] = Bytes("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"png\" ContentType=\"image/png\"/>" + string.Concat(parts.Where(p => p.Type.Length > 0).Select(p => $"<Override PartName=\"/{p.Name}\" ContentType=\"{Office}{p.Type}+xml\"/>")) + "</Types>"),
            ["/_rels/.rels"] = Bytes(Related(("rId1", "officeDocument", main))),
        };
        foreach (var (name, _, text) in parts)
            held["/" + name] = Bytes(text);
        held[$"/{main[..main.IndexOf('/')]}/media/image1.png"] = Quarters();
        return SigningKit.Pack(held);
    }

    static string Related(params (string Id, string Type, string Target)[] links) => "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        + string.Concat(links.Select(l => $"<Relationship Id=\"{l.Id}\" Type=\"{Links}{l.Type}\" Target=\"{l.Target}\"/>")) + "</Relationships>";

    /// <summary>A sheet whose drawing holds these anchors; its cells have Calibri 11, print from the paper's corner on, and their rows and columns are the usual ones.</summary>
    static byte[] Book(string anchors, string margin = "0") => Package("xl/workbook.xml",
        ("xl/workbook.xml", "spreadsheetml.sheet.main", $"<workbook xmlns=\"{Main}\" xmlns:r=\"{Links[..^1]}\"><sheets><sheet name=\"S\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"),
        ("xl/_rels/workbook.xml.rels", "", Related(("rId1", "worksheet", "worksheets/sheet1.xml"), ("rId2", "styles", "styles.xml"))),
        ("xl/styles.xml", "spreadsheetml.styles", $"<styleSheet xmlns=\"{Main}\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>"
            + "<borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf/></cellStyleXfs><cellXfs count=\"1\"><xf xfId=\"0\"/></cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>"),
        ("xl/worksheets/sheet1.xml", "spreadsheetml.worksheet", $"<worksheet xmlns=\"{Main}\" xmlns:r=\"{Links[..^1]}\"><sheetFormatPr defaultRowHeight=\"15\"/><sheetData/>"
            + $"<pageMargins left=\"{margin}\" right=\"{margin}\" top=\"{margin}\" bottom=\"{margin}\" header=\"0\" footer=\"0\"/><pageSetup paperSize=\"9\"/><drawing r:id=\"rId1\"/></worksheet>"),
        ("xl/worksheets/_rels/sheet1.xml.rels", "", Related(("rId1", "drawing", "../drawings/drawing1.xml"))),
        ("xl/drawings/drawing1.xml", "drawing", $"<xdr:wsDr xmlns:xdr=\"{Xdr}\" {Declared}>{anchors}</xdr:wsDr>"),
        ("xl/drawings/_rels/drawing1.xml.rels", "", Related(("rIdP", "image", "../media/image1.png"))));

    static string Sheeted(string placed, Drawn s, (int X, int Y) at, int id) =>
        $"{placed}<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{id}\" name=\"s{id}\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>{Properties(s, at)}</xdr:spPr></xdr:sp><xdr:clientData/>";

    /// <summary>The same shapes in a workbook, a document and a deck, each middle at the same place of the page.</summary>
    static byte[] Held(string kind, IReadOnlyList<Drawn> shapes)
    {
        static (int X, int Y) Corner(Drawn s) => (s.X - s.Width / 2, s.Y - s.Height / 2);
        if (kind == "xlsx")
        {
            // The anchor of a shape that lies across is the box it takes, as wide as the shape is high.
            return Book(string.Concat(shapes.Select((s, i) => (s.Turn.Contains("5400000", StringComparison.Ordinal) ? (s.Height, s.Width) : (s.Width, s.Height)) is var (w, h)
                ? Sheeted($"<xdr:absoluteAnchor><xdr:pos x=\"{s.X - w / 2}000\" y=\"{s.Y - h / 2}000\"/><xdr:ext cx=\"{w}000\" cy=\"{h}000\"/>", s, Corner(s), i + 2) + "</xdr:absoluteAnchor>" : "")));
        }
        if (kind == "docx")
        {
            const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", shape = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
            static string Along(string side, int at) => $"<wp:position{side} relativeFrom=\"page\"><wp:posOffset>{at}000</wp:posOffset></wp:position{side}>";
            return Package("word/document.xml", ("word/document.xml", "wordprocessingml.document.main", $"<w:document xmlns:w=\"{word}\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:wps=\"{shape}\" "
                + $"xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" {Declared}><w:body><w:p>" + string.Concat(shapes.Select((s, i) =>
                    $"<w:r><mc:AlternateContent><mc:Choice Requires=\"wps\"><w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"{i + 1}\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">"
                    + $"<wp:simplePos x=\"0\" y=\"0\"/>{Along("H", Corner(s).X)}{Along("V", Corner(s).Y)}<wp:extent cx=\"{s.Width}000\" cy=\"{s.Height}000\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:wrapNone/>"
                    + $"<wp:docPr id=\"{i + 1}\" name=\"s{i}\"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri=\"{shape}\"><wps:wsp><wps:cNvSpPr/><wps:spPr>{Properties(s, default)}</wps:spPr><wps:bodyPr/></wps:wsp>"
                    + "</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>"))
                + "</w:p><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1000\" w:right=\"1000\" w:bottom=\"1000\" w:left=\"1000\" w:header=\"700\" w:footer=\"700\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>"),
                ("word/_rels/document.xml.rels", "", Related(("rIdP", "image", "media/image1.png"))));
        }
        const string slides = "http://schemas.openxmlformats.org/presentationml/2006/main",
            tree = "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>",
            map = "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>";
        var solid = string.Concat(Enumerable.Repeat("<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>", 3));
        return Package("ppt/presentation.xml",
            ("ppt/presentation.xml", "presentationml.presentation.main", $"<p:presentation xmlns:p=\"{slides}\" {Declared}><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId1\"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId2\"/></p:sldIdLst>"
                + "<p:sldSz cx=\"7560000\" cy=\"10692000\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>"),
            ("ppt/_rels/presentation.xml.rels", "", Related(("rId1", "slideMaster", "slideMasters/slideMaster1.xml"), ("rId2", "slide", "slides/slide1.xml"), ("rId3", "theme", "theme/theme1.xml"))),
            ("ppt/slideMasters/slideMaster1.xml", "presentationml.slideMaster", $"<p:sldMaster xmlns:p=\"{slides}\" {Declared}><p:cSld><p:spTree>{tree}</p:spTree></p:cSld>{map}<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst></p:sldMaster>"),
            ("ppt/slideMasters/_rels/slideMaster1.xml.rels", "", Related(("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"), ("rId2", "theme", "../theme/theme1.xml"))),
            ("ppt/slideLayouts/slideLayout1.xml", "presentationml.slideLayout", $"<p:sldLayout xmlns:p=\"{slides}\" {Declared} type=\"blank\"><p:cSld><p:spTree>{tree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"),
            ("ppt/slideLayouts/_rels/slideLayout1.xml.rels", "", Related(("rId1", "slideMaster", "../slideMasters/slideMaster1.xml"))),
            ("ppt/theme/theme1.xml", "theme", $"<a:theme {Declared} name=\"T\"><a:themeElements><a:clrScheme name=\"T\">" + string.Concat(new[] { "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" }
                    .Select((c, i) => $"<a:{c}><a:srgbClr val=\"{(i % 2 == 0 ? "000000" : "FFFFFF")}\"/></a:{c}>"))
                + "</a:clrScheme><a:fontScheme name=\"T\"><a:majorFont><a:latin typeface=\"Arial\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont><a:minorFont><a:latin typeface=\"Arial\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont></a:fontScheme>"
                + $"<a:fmtScheme name=\"T\"><a:fillStyleLst>{solid}</a:fillStyleLst><a:lnStyleLst>" + string.Concat(Enumerable.Repeat("<a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>", 3))
                + $"</a:lnStyleLst><a:effectStyleLst>{string.Concat(Enumerable.Repeat("<a:effectStyle><a:effectLst/></a:effectStyle>", 3))}</a:effectStyleLst><a:bgFillStyleLst>{solid}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"),
            ("ppt/slides/slide1.xml", "presentationml.slide", $"<p:sld xmlns:p=\"{slides}\" {Declared}><p:cSld><p:spTree>{tree}" + string.Concat(shapes.Select((s, i) =>
                $"<p:sp><p:nvSpPr><p:cNvPr id=\"{i + 2}\" name=\"s{i}\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{Properties(s, Corner(s))}</p:spPr></p:sp>")) + "</p:spTree></p:cSld></p:sld>"),
            ("ppt/slides/_rels/slide1.xml.rels", "", Related(("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"), ("rIdP", "image", "../media/image1.png"))));
    }

    /// <summary>Fillings that turn with their shape, and those that do not: these lie level over the room the turned outline takes.</summary>
    void Fillings()
    {
        const string stops = "<a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/>",
            picture = "<a:blip r:embed=\"rIdP\"/><a:srcRect/>";
        string[] paints = [$"<a:gradFill rotWithShape=\"#\">{stops}</a:gradFill>", $"<a:blipFill dpi=\"0\" rotWithShape=\"#\">{picture}<a:stretch><a:fillRect/></a:stretch></a:blipFill>",
            $"<a:blipFill dpi=\"0\" rotWithShape=\"#\">{picture}<a:tile tx=\"0\" ty=\"0\" sx=\"120000\" sy=\"120000\" flip=\"none\" algn=\"tl\"/></a:blipFill>"];
        string[] turns = ["rot=\"1800000\"", "flipH=\"1\"", "rot=\"5400000\"", "rot=\"1800000\" flipH=\"1\""];
        // Four colors of each rectangle, two of each triangle.
        const string level = "dc008f e10086 8600e1 b000c3 ff0000 00ff00 0000ff ffff00 0000ff ffff00 0000ff 00ff00 ec006e f1005f 5e00f1 a900c9 ff0000 00ff00 0000ff ffff00 00ff00 00ff00 ff0000 ffff00 dc008e e10085 8500e1 b000c3 ff0000 00ff00 0000ff ffff00 0000ff 0000ff ffff00 ff0000 dc008f e10086 8600e1 b000c3 ff0000 00ff00 0000ff ffff00 0000ff ffff00 0000ff 00ff00 "
            + "dd008d 8800e0 00ff00 ffff00 0000ff 0000ff 6200f0 6e00ec ffff00 0000ff 00ff00 ff0000 d90093 8200e3 ff0000 0000ff 0000ff 0000ff f2005c fc0032 ff0000 00ff00 ff0000 00ff00";
        const string turned = "d000a0 f9003f 5f00f1 d4009b ff0000 00ff00 ffff00 00ff00 ffff00 ff0000 ff0000 ffff00 ec006e f1005f 5e00f1 a900c9 00ff00 ff0000 ffff00 0000ff 00ff00 00ff00 ff0000 ffff00 6e00ec ef0066 a500cc f40056 0000ff ff0000 ffff00 00ff00 00ff00 00ff00 ffff00 ff0000 cf00a1 f90041 5e00f2 d3009c 00ff00 ff0000 0000ff ff0000 ffff00 ff0000 ff0000 ffff00 "
            + "d50099 6300f0 ff0000 ffff00 ffff00 ff0000 6200f0 6e00ec 0000ff ffff00 00ff00 ff0000 6300f0 6600ef 0000ff ffff00 00ff00 00ff00 6600ef d000a0 ffff00 ff0000 ff0000 ffff00";
        foreach (var (turning, wanted) in new[] { ('0', level), ('1', turned) })
        {
            var shapes = (from outline in new[] { "rect", "rtTriangle" } from turn in turns from paint in paints select (outline, turn, paint))
                .Select((s, i) => new Drawn(1000 + i % 6 * 1100, 1000 + i / 6 * 1200, 900, 540, s.turn, s.outline, s.paint.Replace('#', turning))).ToList();
            // Places round the middle of each, away from the edges between two colors: four, and two in a triangle, which lies otherwise with every turn.
            (double, double)[][] triangles = [[(-3.1, -3.6), (-1.1, 4)], [(3.9, 4), (-1.5, 3.6)], [(-4, -3.2), (-3.8, 4.4)], [(-3.5, 2.5), (4.2, 0.9)]];
            var places = string.Join(' ', shapes.SelectMany(s => (s.Outline == "rect" ? [(-3.6, -3.6), (3.8, -4.2), (-1.1, 4.2), (4.5, 0.9)] : triangles[Array.IndexOf(turns, s.Turn)])
                .Select(p => string.Create(CultureInfo.InvariantCulture, $"{s.X / 36.0 + p.Item1:0.00},{s.Y / 36.0 + p.Item2:0.00}"))));
            foreach (var kind in new[] { "xlsx", "docx", "pptx" })
                Shows($"Fillings {(turning == '0' ? "that do not turn with" : "that turn with")} their shapes (.{kind})", kind, Held(kind, shapes), places, wanted, 24);
        }
    }

    /// <summary>The bits of a pattern lie on the paper, not on the shape: the middles of shapes that many tiles apart look alike, however these are turned.</summary>
    void Patterns()
    {
        // Eight bits of three quarters of a point, in thousands of EMU 76.2: fifteen of them across, twenty down.
        const string paint = "<a:pattFill prst=\"wdUpDiag\"><a:fgClr><a:srgbClr val=\"FF0000\"/></a:fgClr><a:bgClr><a:srgbClr val=\"FFFF00\"/></a:bgClr></a:pattFill>";
        string[] turns = ["", "rot=\"1800000\"", "flipH=\"1\"", "flipV=\"1\"", "rot=\"5400000\""];
        foreach (var kind in new[] { "xlsx", "docx", "pptx" })
        {
            var file = Held(kind, [.. turns.Select((turn, i) => new Drawn(1000 + i * 1143, 1000, 900, 540, turn, "rect", paint))]);
            using var page = SKBitmap.Decode(SkiaScene.Png(Pages(kind, file)[0], 4));
            // A block of 64 × 40 dots, two tiles across, in the middle of each.
            string Block(int i)
            {
                var (x, y) = ((int)Math.Round((1000 + i * 1143) / 914.4 * 384) - 32, (int)Math.Round(1000 / 914.4 * 384) - 20);
                return string.Concat(from down in Enumerable.Range(0, 40) from across in Enumerable.Range(0, 64) select page.GetPixel(x + across, y + down).Green > 127 ? 'y' : 'r');
            }
            var level = Block(0);
            Is($"Patterns of turned shapes lie on the page (.{kind})", "0% 0% 0% 0%", string.Join(' ', Enumerable.Range(1, turns.Length - 1).Select(i =>
                $"{Math.Round(Block(i).Zip(level).Count(p => p.First != p.Second) * 100.0 / level.Length / 5) * 5:0}%")));
        }
    }

    /// <summary>The columns and rows Excel prints for one object: those over which anything of it is seen on the paper, where rows are lower and columns wider than on the screen.</summary>
    void Reached()
    {
        const string blue = "<a:solidFill><a:srgbClr val=\"00B0F0\"/></a:solidFill>", ink = "<a:solidFill><a:srgbClr val=\"7030A0\"/></a:solidFill>";
        static string Line(double points, string more = "") => string.Create(CultureInfo.InvariantCulture, $"<a:ln w=\"{points * 12700:0}\">{ink}{more}</a:ln>");
        static string Effect(string effect) => $"<a:effectLst>{effect}</a:effectLst>";
        static string Shadow(int away, int blur) => Effect($"<a:outerShdw dist=\"{away * 12700}\" dir=\"5400000\" blurRad=\"{blur * 12700}\"><a:srgbClr val=\"808080\"/></a:outerShdw>");
        var glow = Effect("<a:glow rad=\"127000\"><a:srgbClr val=\"FFC000\"/></a:glow>");
        const string mirrored = "<a:reflection stA=\"50000\" endPos=\"50000\" dir=\"5400000\" sy=\"-100000\" algn=\"bl\" rotWithShape=\"0\"/>";
        foreach (var (what, kind, left, top, width, height, turn, outline, look, wanted) in new (string, string, double, double, double, double, int, string, string, string)[]
        {
            ("595 points high", "one", 0, 0, 100, 595, 0, "rect", "", "2 x 41"), ("600 points high", "one", 0, 0, 100, 600, 0, "rect", "", "2 x 42"), ("412 points wide", "one", 0, 0, 412, 100, 0, "rect", "", "8 x 7"),
            ("414 points wide", "one", 0, 0, 414, 100, 0, "rect", "", "9 x 7"), ("304 points high that goes with no cell", "absolute", 0, 0, 100, 304, 0, "rect", "", "2 x 21"),
            ("a tenth of a point above a line", "one", 0, 0, 100, 145.1, 0, "rect", "", "2 x 11"), ("three tenths above it", "one", 0, 0, 100, 144.9, 0, "rect", "", "2 x 10"),
            ("with a line of a point half a point above it", "one", 0, 0, 100, 144.7, 0, "rect", Line(1), "2 x 11"), ("with one of two points one and a half above it", "one", 0, 0, 100, 143.7, 0, "rect", Line(2), "2 x 10"),
            ("with one of four points two above it", "one", 0, 0, 100, 143.2, 0, "rect", Line(4), "2 x 11"), ("turned by 30 degrees", "absolute", 20, 290, 300, 300, 30, "rect", "", "8 x 45"),
            ("turned by 60 degrees", "one", 100, 200, 300, 100, 60, "rect", "", "8 x 25"), ("turned with its cells", "two", 100, 200, 300, 100, 135, "rect", "", "9 x 27"), ("a turned triangle", "two", 100, 200, 300, 100, 60, "triangle", "", "7 x 28"),
            ("a turned ellipse", "two", 100, 200, 300, 100, 30, "ellipse", "", "8 x 23"), ("a turned triangle whose lower corner is empty", "one", 100, 200, 200, 200, 45, "rtTriangle", "", "5 x 30"),
            ("a line with heads", "one", 100, 200, 205, 0.1, 0, "line", Line(10, "<a:tailEnd type=\"triangle\" w=\"lg\" len=\"lg\"/>"), "8 x 17"), ("with a shadow ten points below", "one", 0, 0, 100, 137.2, 0, "rect", Shadow(10, 0), "2 x 11"),
            ("with one a little shorter", "one", 0, 0, 100, 134.2, 0, "rect", Shadow(10, 0), "2 x 10"), ("with a blurred one", "one", 0, 0, 100, 141.2, 0, "rect", Shadow(10, 10), "3 x 12"), ("with a glow", "one", 0, 0, 100, 137.2, 0, "rect", glow, "3 x 11"),
            ("with soft edges", "one", 0, 0, 100, 132.2, 0, "rect", Effect("<a:softEdge rad=\"63500\"/>"), "2 x 10"), ("with a reflection", "one", 0, 0, 100, 121.2, 0, "rect", Effect(mirrored), "2 x 17"),
        })
        {
            static (int Cell, int Offset) Cell(double at, double size) => ((int)(at / size), (int)Math.Round(at % size * 12700));
            static string Mark(string name, double x, double y) => (Cell(x, 48), Cell(y, 15)) is var (c, r) ? $"<xdr:{name}><xdr:col>{c.Cell}</xdr:col><xdr:colOff>{c.Offset}</xdr:colOff><xdr:row>{r.Cell}</xdr:row><xdr:rowOff>{r.Offset}</xdr:rowOff></xdr:{name}>" : "";
            static int Emu(double points) => (int)Math.Round(points * 12700);
            // What goes with its cells and lies across says the box it takes.
            var (x, y, w, h) = kind == "two" && turn % 180 is >= 45 and < 135 ? (left + (width - height) / 2, top + (height - width) / 2, height, width) : (left, top, width, height);
            var size = $"<xdr:ext cx=\"{Emu(w)}\" cy=\"{Emu(h)}\"/>";
            var placed = kind switch { "one" => Mark("from", x, y) + size, "two" => Mark("from", x, y) + Mark("to", x + w, y + h), _ => $"<xdr:pos x=\"{Emu(x)}\" y=\"{Emu(y)}\"/>{size}" };
            var name = kind switch { "one" => "oneCellAnchor", "two" => "twoCellAnchor", _ => "absoluteAnchor" };
            var shape = $"<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"s\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm rot=\"{turn * 60000}\"><a:off x=\"{Emu(left)}\" y=\"{Emu(top)}\"/><a:ext cx=\"{Emu(width)}\" cy=\"{Emu(height)}\"/></a:xfrm>"
                + $"<a:prstGeom prst=\"{outline}\"><a:avLst/></a:prstGeom>{blue}{look}</xdr:spPr></xdr:sp><xdr:clientData/>";
            static IEnumerable<SceneItem> All(IEnumerable<SceneItem> items) => items.SelectMany(item => item is IHoldsItems held ? [item, .. All(held.Items)] : new[] { item });
            var cells = All(Pages("xlsx", Book($"<xdr:{name}>{placed}{shape}</xdr:{name}>", "0.4"))[0].Items).OfType<ClipItem>().First();
            Is($"Cells printed for an object {what}", wanted, $"{Math.Round(cells.Width / 51.6)} x {Math.Round(cells.Height / 14.52)}");
        }
    }
}
