using System.Globalization;
using System.Text;

namespace XlsxCheck.Checks;

public sealed partial class OdfPaintSteps
{
    /// <summary>Pictures that are not there, drawings in percent and pages of a PDF file.</summary>
    void Pictures()
    {
        // Where the picture that fills something is missing its color shows instead; a shape on a slide whose picture nobody defined or that cannot be read shows nothing.
        var common = $"<d:fill-image d:name=\"B\" xlink:href=\"../nowhere/x.png\" {Link}/><d:fill-image d:name=\"C\" xlink:href=\"\" {Link}/><d:fill-image d:name=\"D\"><o:binary-data>iVBORw0KGgp4eHh4</o:binary-data></d:fill-image>";
        const string fill = "d:stroke=\"none\" d:fill=\"bitmap\" d:fill-color=\"#ff8000\" s:repeat=\"stretch\" d:fill-image-name=";
        var shapes = string.Concat("ABCD".Select((c, i) => Rect("a" + c, 5 + i * 23, 10, 20, 30)));
        var automatic = string.Concat("ABCD".Select(c => Shape("a" + c, $"{fill}\"{c}\"")));
        const string places = "15,25 38,25 61,25 84,25";
        foreach (var (kind, wanted) in new[] { ("fodp", "ffffff ff8000 ff8000 ffffff"), ("fods", "ff8000 ff8000 ff8000 ff8000"), ("fodt", "ff8000 ff8000 ff8000 ff8000") })
            Shows($"Fillings without their picture ({kind})", kind, Flat(kind, shapes, automatic, common), places, wanted);

        // The first page of a PDF file, without the signs of its notes.
        static string Framed(byte[] picture) => $"<d:frame {{a}} d:style-name=\"p\" v:x=\"10mm\" v:y=\"10mm\" v:width=\"60mm\" v:height=\"40mm\"><d:image><o:binary-data>{Convert.ToBase64String(picture)}</o:binary-data></d:image></d:frame>";
        var frame = Shape("p", "d:stroke=\"none\" d:fill=\"none\"");
        Everywhere("A PDF file as a picture", Framed(PdfPage()), frame, "", "12,12 25,30 55,30 68,48 80,30", "ff0000 ff0000 0000ff 0000ff ffffff");
        Shows("A PDF file on the pages of a text", "fodt", Flat("fodt", "", "", $"<d:fill-image d:name=\"P\"><o:binary-data>{Convert.ToBase64String(PdfPage())}</o:binary-data></d:fill-image>",
            "d:fill=\"bitmap\" d:fill-image-name=\"P\" s:repeat=\"stretch\" d:background-size=\"full\""), "10,40 40,40 60,40 90,70", "ff0000 ff0000 0000ff 0000ff");

        // Shares in a drawing count from the drawing they stand in, also from one within another.
        var drawing = Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"600\" height=\"400\" viewBox=\"0 0 600 400\"><rect width=\"50%\" height=\"25%\" fill=\"#ff0000\"/><svg x=\"50%\" y=\"50%\" width=\"50%\" height=\"50%\"><rect x=\"50%\" width=\"50%\" height=\"100%\" fill=\"#0000ff\"/></svg><circle cx=\"25%\" cy=\"75%\" r=\"50\" fill=\"#00ff00\"/></svg>");
        Everywhere("A drawing in percent", Framed(drawing), frame, "", "12,12 38,18 38,22 42,15 25,40 45,40 58,40 68,48", "ff0000 ff0000 ffffff ffffff 00ff00 ffffff 0000ff 0000ff",
            inBook: "ff0000 ff0000 ffffff ff8a8a 00ff00 ffffff 0000ff 0000ff");
    }

    /// <summary>A PDF file of one page, 60 by 40 points: red at the left, blue at the right, and a note whose sign would cover the upper left corner.</summary>
    static byte[] PdfPage()
    {
        const string drawn = "1 0 0 rg 0 0 30 40 re f 0 0 1 rg 30 0 30 40 re f";
        string[] objects = ["<</Type/Catalog/Pages 2 0 R>>", "<</Type/Pages/Kids[3 0 R]/Count 1>>", "<</Type/Page/Parent 2 0 R/MediaBox[0 0 60 40]/Contents 4 0 R/Annots[5 0 R]>>", $"<</Length {drawn.Length}>>stream\n{drawn}\nendstream",
            "<</Type/Annot/Subtype/Square/Rect[0 25 15 40]/C[0 1 0]/IC[0 1 0]/F 4/AP<</N 6 0 R>>>>", "<</Type/XObject/Subtype/Form/BBox[0 0 15 15]/Length 22>>stream\n0 1 0 rg 0 0 15 15 re f\nendstream"];
        var text = new StringBuilder("%PDF-1.4\n");
        var places = new List<int>();
        foreach (var (content, i) in objects.Select((o, i) => (o, i)))
        {
            places.Add(text.Length);
            text.Append(CultureInfo.InvariantCulture, $"{i + 1} 0 obj\n{content}\nendobj\n");
        }
        var table = text.Length;
        text.Append(CultureInfo.InvariantCulture, $"xref\n0 {objects.Length + 1}\n0000000000 65535 f \n");
        foreach (var place in places)
            text.Append(CultureInfo.InvariantCulture, $"{place:0000000000} 00000 n \n");
        text.Append(CultureInfo.InvariantCulture, $"trailer<</Size {objects.Length + 1}/Root 1 0 R>>\nstartxref\n{table}\n%%EOF\n");
        return Encoding.ASCII.GetBytes(text.ToString());
    }

    const string FirstOffice = "OpenOffice.org/3.2$Win32 OpenOffice.org_project/320m12$Build-9483", LastOffice = "OpenOffice/4.1.7$Win32 OpenOffice.org_project/417m1$Build-9800",
        Older = "LibreOffice/6.2.8.2$Windows_X86_64 LibreOffice_project/f82ddfca21ebc1e222a662a32b25c0c9d20169ee", Between = "LibreOffice/6.4.7.2$Windows_X86_64 LibreOffice_project/639b8ac485750d5696d7590a72ef1b496725cfb5";

    /// <summary>How far the ground of a text's pages reaches: over all of them, or to their margins.</summary>
    void Grounds()
    {
        const string size = "f:page-width=\"10cm\" f:page-height=\"8cm\" f:margin=\"1.5cm\"", plain = "d:fill=\"solid\" d:fill-color=\"#ff8000\"";
        var picture = $"<d:fill-image d:name=\"F\"><o:binary-data>{Convert.ToBase64String(Quarters())}</o:binary-data></d:fill-image>";
        const string stretched = "d:fill=\"bitmap\" d:fill-image-name=\"F\" s:repeat=\"stretch\"", tiled = "d:fill=\"bitmap\" d:fill-image-name=\"F\" s:repeat=\"repeat\" d:fill-image-width=\"2cm\" d:fill-image-height=\"2cm\"";
        foreach (var (what, page, drawing, generator, wanted) in new[] { ("the newest program", plain, null, Newest, "ff8000 ff8000 ff8000 ff8000"), ("the newest, to the margins", plain, "d:background-size=\"border\"", Newest, "ffffff ffffff ff8000 ff8000"), ("a version of 2019", plain, null, Older, "ffffff ffffff ff8000 ff8000"),
            ("a version of 2019 that says all", plain, "d:background-size=\"full\"", Older, "ff8000 ff8000 ff8000 ff8000"), ("a version of 2019 that says nothing of it", plain, "", Older, "ff8000 ff8000 ff8000 ff8000"), ("a version of 2020", plain, null, Between, "ff8000 ff8000 ff8000 ff8000"), ("a version of 2020, a picture", stretched, null, Between, "ffffff ffffff ff0000 ffff00"),
            ("a version of 2020, tiles", tiled, null, Between, "0000ff 00ff00 ffff00 00ff00"), ("OpenOffice", plain, null, LastOffice, "ffffff ffffff ff8000 ff8000"), ("another program", plain, null, "Other/1.0", "ff8000 ff8000 ff8000 ff8000") })
            Shows("Ground of pages by " + what, "fodt", Whole("text", "<o:text><x:p x:style-name=\"Standard\"/></o:text>", drawing == null ? "" : $"<s:style s:name=\"dp\" s:family=\"drawing-page\"><s:drawing-page-properties {drawing}/></s:style>", picture, page, generator, size,
                drawing == null ? "" : "d:style-name=\"dp\""), "3,3 97,77 33,26 74,54", wanted);
    }

    /// <summary>What paragraphs are filled with: each its own box, and how the spaces between joined ones look.</summary>
    void Paragraphs()
    {
        const string page = "f:page-width=\"10cm\" f:page-height=\"8cm\" f:margin=\"5mm\"", even = "d:start-intensity=\"100%\" d:end-intensity=\"100%\" d:border=\"0%\"", box = "f:line-height=\"8mm\" f:margin-bottom=\"4mm\"";
        static string Styled(string name, string parent, string? filling, string lines) =>
            $"<s:style s:name=\"{name}\" s:family=\"paragraph\" s:parent-style-name=\"{parent}\">{(filling == null ? "" : $"<loext:graphic-properties {filling}/>")}<s:paragraph-properties {lines}/></s:style>";
        static byte[] Text(string automatic, string common, params string[] styles) => Whole("text", $"<o:text>{string.Concat(styles.Select(s => $"<x:p x:style-name=\"{s}\"/>"))}</o:text>", automatic, common, "", Newest, page);
        var common = Gradient("G", "linear", even + " d:angle=\"0deg\"") + Gradient("H", "linear", even + " d:angle=\"90deg\"") + Gradient("R", "radial", even + " d:cx=\"50%\" d:cy=\"50%\"")
            + $"<d:fill-image d:name=\"F\"><o:binary-data>{Convert.ToBase64String(Quarters())}</o:binary-data></d:fill-image>";
        const string mean = "f:background-color=\"#808000\"", picture = "d:fill=\"bitmap\" d:fill-image-name=\"F\" ";
        // One alone, then two that are joined, with four millimeters between and lines and spaces around them.
        foreach (var (what, filling, wanted) in new[] { ("a gradient downwards", "d:fill=\"gradient\" d:fill-gradient-name=\"G\"", "21dc00 9f5f00 e31b00 9f5f00 9f5f00 9f5f00 9f5f00 e31b00 ffffff 2dd000 619c00 ac5100 00ff00 00ff00 25d900 4faf00 9c6100 ec1100 ec1100 ffffff"), ("a gradient sideways", "d:fill=\"gradient\" d:fill-gradient-name=\"H\"", "07f700 07f700 07f700 46b900 7a8500 857a00 b94600 f70700 ffffff 7a8500 07f700 7a8500 07f700 f70700 07f700 7a8500 7a8500 857a00 f70700 ffffff"),
            ("a gradient about its middle", "d:fill=\"gradient\" d:fill-gradient-name=\"R\"", "0fee00 10ed00 0fee00 8f7000 f30b00 f30b00 8f7000 0fef00 ffffff ea1400 12ed00 f10e00 0ef000 0ef000 11ed00 ee0f00 f20c00 df1f00 0fef00 ffffff"), ("a gradient seen through", "d:fill=\"gradient\" d:fill-gradient-name=\"G\" d:opacity=\"40%\"", "a6f199 d9bf99 f4a499 d9bf99 d9bf99 d9bf99 d9bf99 f4a499 ffffff abec99 c0d799 deb999 99ff99 99ff99 a8f099 b9df99 d7c099 f7a099 f7a099 ffffff"),
            ("a picture as wide", picture + "s:repeat=\"stretch\"", "fe0000 0000fe 0000fe 0000fe 0000fe ffff00 ffff00 ffff00 ffffff fe0000 fe0000 0000fe ffffff ffffff fe0000 fe0000 0000fe ffff00 ffff00 ffffff"), ("a picture once", picture + "s:repeat=\"no-repeat\" d:fill-image-width=\"2cm\" d:fill-image-height=\"6mm\"", "ffffff ffffff ffffff ffffff 0000fe ffff00 ffffff ffffff ffffff ffffff ffffff 0000fe ffffff ffffff ffffff fe0000 0000fe ffffff ffffff ffffff"),
            ("a picture again and again", picture + "s:repeat=\"repeat\" d:fill-image-width=\"2cm\" d:fill-image-height=\"1cm\" d:fill-image-ref-point=\"top-left\"", "fe0000 any 0000fe any any any any 0000fe ffffff fe0000 fe0000 0000fe 0000fe 0000fe fe0000 fe0000 0000fe fe0000 fe0000 ffffff") })
        {
            var file = Text(Styled("a", "Standard", filling, $"{mean} {box}") + Styled("b", "Standard", filling, $"{mean} {box} f:padding=\"2mm\" f:border=\"0.5mm solid #0000ff\"") + Styled("c", "Standard", null, box), common, "a", "c", "b", "b");
            const string places = "8,6 8,10 8,12 30,10 48,10 52,10 70,10 92,12 8,16 48,31 8,33 48,36 8,40 92,40 8,43 48,45 48,49 52,53 92,53 48,57";
            Shows("Paragraphs filled with " + what, "fodt", file, places, wanted);
            Shows("Paragraphs filled with " + what + ", saved as .docx", "docx", Saved("fodt", file, true), places, wanted);
        }

        // What puts an end to a filling said below, and paragraphs of drawn shapes, which have neither grounds nor boxes.
        const string gradient = "d:fill=\"gradient\" d:fill-gradient-name=\"H\"", yellow = "f:background-color=\"#ffff00\"", none = "f:background-color=\"transparent\"", low = "f:line-height=\"6mm\"";
        var under = common + Styled("g", "Standard", gradient, mean);
        var over = Styled("a", "g", null, low) + Styled("b", "g", null, $"{yellow} {low}") + Styled("c", "g", null, $"{none} {low}") + Styled("d", "g", "d:fill=\"none\"", $"{none} {low}") + Styled("e", "Standard", gradient, low)
            + Styled("f", "Standard", "d:fill=\"none\"", $"{yellow} {low}") + Styled("h", "Standard", "d:fill=\"solid\" d:fill-color=\"#00ffff\"", $"{yellow} {low}") + Styled("i", "Standard", "d:fill=\"solid\" d:fill-color=\"#0000ff\" d:opacity=\"30%\"", $"f:background-color=\"#0000ff\" {low}");
        Shows("Fillings of paragraphs over those of the styles below", "fodt", Text(over, under, "a", "b", "c", "d", "e", "f", "h", "i"), "8,8 92,8 50,14 8,20 92,20 50,26 8,32 92,32 50,38 50,44 50,50", "07f700 f70700 ffff00 07f700 f70700 ffffff 07f700 f70700 ffff00 00ffff b3b3ff");
        var boxed = Styled("y", "Standard", null, $"{yellow} {low}") + Styled("z", "Standard", null, $"{low} f:border=\"1mm solid #0000ff\" f:padding=\"2mm\"") + Shape("r", "d:stroke=\"none\" d:fill=\"solid\" d:fill-color=\"#00ff00\" d:textarea-vertical-align=\"top\"");
        Shows("Paragraphs of a drawn shape", "fodt", Flat("fodt", Rect("r", 10, 10, 60, 40, "<x:p x:style-name=\"y\"/><x:p x:style-name=\"z\"/>"), boxed), "12,14 40,14 40,20 14,26 40,30", "00ff00 00ff00 00ff00 00ff00 00ff00");
    }

    /// <summary>What goes by the program that wrote a file: the usual colors of shapes, angles without a unit, the side lines begin at.</summary>
    void Programs()
    {
        const string turned = "d:angle=\"900\" d:start-intensity=\"100%\" d:end-intensity=\"100%\" d:border=\"0%\"";
        var shapes = Rect("u", 10, 10, 30, 20) + Rect("g", 50, 10, 40, 20);
        var automatic = Shape("u", "v:stroke-width=\"3mm\"") + Filled("g", "G");
        foreach (var (what, generator, version, wanted) in new[] { ("a program of 2010", FirstOffice, "1.2", "99ccff 000000 20e000 20e000 df2000"), ("OpenOffice 4", LastOffice, "1.2", "cfe7f5 808080 20e000 20e000 df2000"), ("LibreOffice 6.2", Older, "1.2", "729fcf 3465a4 20e000 20e000 df2000"), ("LibreOffice 6.2, a newer kind of file", Older, "1.3", "729fcf 3465a4 20e000 20e000 df2000"), ("the newest program", Newest, "1.3", "729fcf 3465a4 20e000 20e000 df2000") })
            Shows("Colors and angles by " + what, "fodg", Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(Flat("fodg", shapes, automatic, "<s:default-style s:family=\"graphic\"/><s:style s:name=\"standard\" s:family=\"graphic\"/>" + Gradient("G", "linear", turned.Replace("900", version == "1.2" ? "900" : "90", StringComparison.Ordinal)), "", generator))
                .Replace("office:version=\"1.3\"", $"office:version=\"{version}\"", StringComparison.Ordinal)), "25,20 25,10 55,12 55,28 85,12", wanted);

        // "Start" is the left side in all lines in files of older programs, also of those that run from the right.
        const string look = "<s:style s:name=\"P\" s:family=\"paragraph\" s:parent-style-name=\"Standard\"><s:paragraph-properties f:text-align=\"start\" s:writing-mode=\"rl-tb\"/></s:style><s:style s:name=\"T\" s:family=\"text\"><s:text-properties f:font-size=\"24pt\" s:font-size-complex=\"24pt\" f:background-color=\"#ff0000\" f:color=\"#ff0000\"/></s:style>";
        foreach (var (what, generator, wanted) in new[] { ("LibreOffice 6.2", Older, "ff0000 ffffff"), ("the newest program", Newest, "ffffff ff0000") })
            Shows("Where lines begin by " + what, "fodt", Whole("text", "<o:text><x:p x:style-name=\"P\"><x:span x:style-name=\"T\">nnnnnn</x:span></x:p></o:text>", look, "", "", generator, "f:page-width=\"10cm\" f:page-height=\"8cm\" f:margin=\"1cm\""), "16,16 84,16", wanted);
    }

    /// <summary>Shapes that lean, also mirrored and turned.</summary>
    void Leaning()
    {
        const string line = "d:stroke=\"solid\" v:stroke-width=\"1mm\" v:stroke-color=\"#0000ff\" ";
        var automatic = Shape("a", line + "d:fill=\"solid\" d:fill-color=\"#ffcc00\"");
        static string Moved(string kind, string transform, string more = "", string inner = "") => $"<d:{kind} {{a}} d:style-name=\"a\" v:width=\"24mm\" v:height=\"16mm\" d:transform=\"{transform}\" {more}>{inner}</d:{kind}>";
        const string wedge = "<d:enhanced-geometry v:viewBox=\"0 0 21600 21600\" d:mirror-horizontal=\"true\" d:type=\"right-triangle\" d:enhanced-path=\"M 0 0 L 21600 21600 0 21600 0 0 Z N\"/>";
        var shapes = Moved("rect", "skewX (0.5236) translate (4mm 4mm)") + Moved("polygon", "matrix(1 0 0.5 -1 0cm 0cm) translate (54mm 20mm)", "v:viewBox=\"0 0 2400 1600\" d:points=\"0,0 2400,0 1200,1600\"")
            + Moved("rect", "skewX (0.5236) rotate (0.7854) translate (6mm 52mm)") + Moved("custom-shape", "skewX (-0.5236) translate (66mm 44mm)", "", wedge);
        Everywhere("Shapes that lean", shapes, automatic, "", "10,6 6,17 24,6 36,17 28,17 56,18 72,17 84,18 68,10 76,8 88,8 12,52 24,40 30,56 38,44 20,34 64,46 60,58 80,58 86,46 84,56", "ffcc00 ffcc00 ffcc00 ffffff ffffff 0000ff ffcc00 ffffff ffcc00 ffffff ffffff ffcc00 0000ff ffffff ffffff ffffff ffffff ffffff ffcc00 ffffff ffcc00",
            inBook: "ffcc00 ffcc00 ffcc00 ffffff ffffff ffffff ffcc00 ffffff ffffff ffcc00 ffffff ffcc00 ffcc00 ffffff ffffff ffffff ffffff ffffff 0000ff ffffff ffcc00");
    }

    /// <summary>The ends of lines are as wide as the file says, however thick the line; it ends within them.</summary>
    void Ends()
    {
        const string common = "<d:marker d:name=\"Arrow\" v:viewBox=\"0 0 20 30\" v:d=\"M10 0l-10 30h20z\"/><d:marker d:name=\"Bar\" v:viewBox=\"0 0 200 40\" v:d=\"M0 0h200v40h-200z\"/>", line = "d:fill=\"none\" d:stroke=\"solid\" v:stroke-color=\"#0000ff\" v:stroke-width=\"{0}mm\" ";
        static string Line(string style, int y, int x = 10, int to = 90) => $"<d:line {{a}} d:style-name=\"{style}\" v:x1=\"{x}mm\" v:y1=\"{y}mm\" v:x2=\"{to}mm\" v:y2=\"{y}mm\"/>";
        static string Marker(string side, string name, double? width, bool centered = false) => $"d:marker-{side}=\"{name}\" {(width is { } w ? string.Create(CultureInfo.InvariantCulture, $"d:marker-{side}-width=\"{w}mm\" ") : "")}d:marker-{side}-center=\"{(centered ? "true" : "false")}\" ";
        static string Stroke(double width) => string.Format(CultureInfo.InvariantCulture, line, width);
        var automatic = Shape("a", Stroke(1) + Marker("start", "Arrow", 8) + Marker("end", "Arrow", 8, true)) + Shape("b", Stroke(4) + Marker("start", "Bar", 12) + Marker("end", "Arrow", null)) + Shape("c", Stroke(1) + Marker("start", "Arrow", 8) + Marker("end", "Arrow", 8))
            + Shape("d", Stroke(0.5) + Marker("end", "Arrow", 6));
        var shapes = Line("a", 8) + Line("b", 22) + Line("c", 36, 10, 26) + "<d:ellipse {a} d:style-name=\"d\" v:x=\"50mm\" v:y=\"34mm\" v:width=\"30mm\" v:height=\"30mm\" d:kind=\"arc\" d:start-angle=\"0\" d:end-angle=\"180\"/>";
        Everywhere("The ends of lines", shapes, automatic, common, "20,10.5 21,11.5 12,10 40,8 40,9.2 84,8 93,8 95,8 88,10 11,16.5 11.5,27.5 13,17 50,23.5 87.6,22 86,23.5 89.8,23 14,37 18,38 18,36 24,37 50,47 53,44 47,44 79,44 77,41 80.5,41 65,34", "0000ff 0000ff ffffff 0000ff ffffff 0000ff 0000ff 0000ff 0000ff 0000ff 0000ff ffffff 0000ff 0000ff 0000ff ffffff 0000ff 0000ff 0000ff ffffff 0000ff ffffff ffffff 0000ff 0000ff ffffff 0000ff", "0000ff 0000ff ffffff 0000ff ffffff 0000ff 0000ff 0000ff 0000ff 0000ff 0000ff ffffff 0000ff 0000ff ffffff ffffff 0000ff 0000ff 0000ff ffffff 0000ff ffffff ffffff 0000ff 0000ff ffffff 0000ff", copied: 70,
            inBook: "0000ff ffffff ffffff 0000ff ffffff 0000ff 0000ff 0000ff ffffff 0000ff bfbfff c7c7ff ffffff 0000ff ffffff 0000ff ffffff 3030ff 0000ff ffffff ffffff 0000ff ffffff ffffff ffffff 0000ff ffffff");
        // An outline within the outline of an end is a hole, whichever way it runs.
        const string rings = "<d:marker d:name=\"Ring\" v:viewBox=\"0 0 100 100\" v:d=\"M0 0h100v100h-100zM30 30h40v40h-40z\"/>";
        Everywhere("Ends with a hole", Line("e", 20, 10, 50) + Line("f", 44, 10, 50), Shape("e", Stroke(1) + Marker("end", "Ring", 12, true)) + Shape("f", Stroke(1) + Marker("end", "Ring", 12)), rings, "30,20 45,20 50,20 55,20 50,15 50,25 58,20 39,44 44,44 49,44 44,39 44,49 52,44",
            "0000ff 0000ff ffffff 0000ff 0000ff 0000ff ffffff 0000ff ffffff 0000ff 0000ff 0000ff ffffff", inBook: "ffffff ffffff 0000ff afafff 0000ff 0000ff 0000ff ffffff 0000ff aaaaff 0000ff ffffff 0000ff");
    }

    /// <summary>Shadows by what a file says of them, and where it says no more than that there is one.</summary>
    void Shadows()
    {
        var automatic = Shape("a", "d:stroke=\"none\" d:fill=\"solid\" d:fill-color=\"#ffcc00\" d:shadow=\"visible\"") + Shape("b", "d:stroke=\"none\" d:fill=\"solid\" d:fill-color=\"#ffcc00\" d:shadow=\"visible\" d:shadow-offset-x=\"4mm\" d:shadow-offset-y=\"-3mm\"")
            + Shape("c", "d:stroke=\"none\" d:fill=\"solid\" d:fill-color=\"#ffcc00\" d:shadow=\"visible\" d:shadow-offset-x=\"4mm\" d:shadow-offset-y=\"4mm\" d:shadow-color=\"#0000ff\" d:shadow-opacity=\"50%\"")
            + Shape("d", "d:stroke=\"solid\" v:stroke-width=\"2mm\" v:stroke-color=\"#ff0000\" d:fill=\"none\" d:shadow=\"visible\" d:shadow-offset-x=\"4mm\" d:shadow-offset-y=\"4mm\" d:shadow-color=\"#808080\"");
        foreach (var (kind, usual) in new[] { ("fodp", "808080"), ("fods", "000000"), ("fodt", "000000") })
            Shows($"Shadows ({kind})", kind, Flat(kind, Rect("a", 10, 10, 25, 15) + Rect("b", 50, 10, 25, 15) + Rect("c", 10, 45, 25, 15) + Rect("d", 50, 45, 25, 15), automatic), "36,20 36.6,20 20,26 20,26.6 77,9 77,20 52,8 37,55 20,62 9,55 79,55 60,64 54,50 60,49 50,50", $"{usual} {usual} {usual} {usual} {usual} {usual} ffffff 7f7fff 7f7fff ffffff 808080 808080 808080 808080 ff0000");
    }

    /// <summary>What size pages have that say none, and small ones.</summary>
    void Sizes()
    {
        static string Told(string kind, byte[] file)
        {
            using var deck = FreeSlate.PresentationDocument.Open(file);
            return string.Create(CultureInfo.InvariantCulture, $"{deck.Scenes()[0].Width / 72 * 25.4:0.0} x {deck.Scenes()[0].Height / 72 * 25.4:0.0}");
        }
        foreach (var (what, kind, size, wanted) in new[] { ("a presentation says none", "fodp", null, "280.0 x 157.5"), ("a drawing says none", "fodg", null, "210.0 x 297.0"), ("only the width is said", "fodp", "f:page-width=\"20cm\"", "200.0 x 297.0"),
            ("the page is lower than an inch", "fodg", "f:page-width=\"8cm\" f:page-height=\"15mm\"", "80.0 x 15.0") })
        {
            var file = Flat(kind, Rect("a", 2, 2, 5, 5), size: size ?? "");
            if (size == null)
                file = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(file).Replace("style:page-layout-name=\"PM\"", "", StringComparison.Ordinal));
            Is("Size of a page where " + what, wanted, Told(kind, file));
        }
        using var small = FreeSlate.PresentationDocument.Open(Flat("fodg", Rect("a", 2, 2, 5, 5), size: "f:page-width=\"8cm\" f:page-height=\"15mm\""));
        Is("Size of a low page saved again", "80.0 x 15.0", Told("odg", small.ToArray(FreeSlate.PresentationFormat.OpenDocument)));
    }

    /// <summary>
    /// Letters in shapes: how far lines of odd sizes stand apart goes by dots of 1/600 of an inch on slides and of 1/8640 on sheets; where a style wants its letters kerned they are at any
    /// size; the words of a leaning shape stand in the middle of the room it takes.
    /// </summary>
    void Letters()
    {
        static string Paragraph(string name, string size, string more = "", string align = "start") => $"<s:style s:name=\"{name}\" s:family=\"paragraph\"><s:paragraph-properties f:text-align=\"{align}\"/><s:text-properties s:font-name=\"L\" f:font-size=\"{size}\" {more}/></s:style>";
        static string Box(string name, double x, double y, double wide, double high, string words) => string.Create(CultureInfo.InvariantCulture,
            $"<d:rect {{a}} d:style-name=\"{name}\" v:x=\"{x}mm\" v:y=\"{y}mm\" v:width=\"{wide}mm\" v:height=\"{high}mm\">{words}</d:rect>");
        const string bare = "d:stroke=\"none\" d:fill=\"none\" d:auto-grow-height=\"false\" f:padding-top=\"0mm\" f:padding-bottom=\"0mm\" f:padding-left=\"0mm\" f:padding-right=\"0mm\" d:textarea-vertical-align=\"top\"", kerned = "s:letter-kerning=\"true\"";
        var styles = Shape("g", bare) + Paragraph("p1", "7.3pt") + Paragraph("p2", "11.7pt") + Paragraph("k1", "9pt", kerned, "end") + Paragraph("k2", "9pt", "s:letter-kerning=\"false\"", "end") + Paragraph("k3", "14pt", kerned, "end");
        var shapes = Box("g", 5, 5, 20, 70, string.Concat(Enumerable.Range(0, 20).Select(i => $"<x:p x:style-name=\"p1\">a{i}</x:p>"))) + Box("g", 30, 5, 20, 70, string.Concat(Enumerable.Range(0, 12).Select(i => $"<x:p x:style-name=\"p2\">b{i}</x:p>")))
            + Box("g", 55, 5, 40, 40, string.Concat(Enumerable.Range(1, 3).Select(i => $"<x:p x:style-name=\"k{i}\">AVAVAVAVAV{i}</x:p>")));
        foreach (var (kind, wanted) in new[] { ("fodp", "a0@14.1,20.8;a1@14.1,28.9;a2@14.1,37.1;a3@14.1,45.3;a4@14.1,53.4;a5@14.1,61.6;a6@14.1,69.8;a7@14.1,77.9;a8@14.1,86.1;a9@14.1,94.3;a10@14.1,102.4;a11@14.1,110.6;a12@14.1,118.7;a13@14.1,126.9;a14@14.1,135.1;a15@14.1,143.2;a16@14.1,151.4;a17@14.1,159.6;a18@14.1,167.7;a19@14.1,175.9;b0@85.0,24.9;b1@85.0,38.1;b2@85.0,51.3;b3@85.0,64.5;b4@85.0,77.7;b5@85.0,90.9;b6@85.0,104.1;b7@85.0,117.3;b8@85.0,130.5;b9@85.0,143.7;b10@85.0,157.0;b11@85.0,170.2;AVAVAVAVAV1@210.2,22.3;AVAVAVAVAV2@204.2,32.4;AVAVAVAVAV3@177.2,47.1"), ("fods", "a0@14.2,20.8;a1@14.2,29.0;a2@14.2,37.2;a3@14.2,45.4;a4@14.2,53.6;a5@14.2,61.8;a6@14.2,70.0;a7@14.2,78.2;a8@14.2,86.3;a9@14.2,94.5;a10@14.2,102.7;a11@14.2,110.9;a12@14.2,119.1;a13@14.2,127.3;a14@14.2,135.5;a15@14.2,143.7;a16@14.2,151.9;a17@14.2,160.1;a18@14.2,168.3;a19@14.2,176.5;b0@85.0,24.8;b1@85.0,37.9;b2@85.0,51.0;b3@85.0,64.1;b4@85.0,77.2;b5@85.0,90.3;b6@85.0,103.4;b7@85.0,116.4;b8@85.0,129.5;b9@85.0,142.6;b10@85.0,155.7;b11@85.0,168.8;AVAVAVAVAV1@210.2,22.3;AVAVAVAVAV2@204.1,32.4;AVAVAVAVAV3@177.5,47.0"), ("fodt", "a0@14.2,21.0;a1@14.2,29.4;a2@14.2,37.8;a3@14.2,46.2;a4@14.2,54.6;a5@14.2,63.0;a6@14.2,71.5;a7@14.2,79.9;a8@14.2,88.3;a9@14.2,96.7;a10@14.2,105.1;a11@14.2,113.5;a12@14.2,121.9;a13@14.2,130.3;a14@14.2,138.7;a15@14.2,147.1;a16@14.2,155.5;a17@14.2,163.9;a18@14.2,172.3;a19@14.2,180.7;b0@85.1,25.2;b1@85.1,38.7;b2@85.1,52.2;b3@85.1,65.7;b4@85.1,79.2;b5@85.1,92.7;b6@85.1,106.2;b7@85.1,119.7;b8@85.1,133.2;b9@85.1,146.7;b10@85.1,160.2;b11@85.1,173.8;AVAVAVAVAV1@210.3,22.6;AVAVAVAVAV2@204.3,33.0;AVAVAVAVAV3@177.6,48.0") })
        {
            var file = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(Flat(kind, shapes, styles)).Replace("</office:font-face-decls>", "<style:font-face style:name=\"L\" svg:font-family=\"'Liberation Sans'\"/></office:font-face-decls>", StringComparison.Ordinal));
            Stands($"Lines and kerned letters in shapes ({kind})", kind, file, wanted);
        }
        const string lean = "d:stroke=\"none\" d:fill=\"solid\" d:fill-color=\"#ffcc00\" d:auto-grow-height=\"false\" f:padding-top=\"0mm\" f:padding-bottom=\"0mm\" f:padding-left=\"0mm\" f:padding-right=\"0mm\" d:textarea-horizontal-align=\"center\" d:textarea-vertical-align=\"middle\"";
        var leaning = Shape("l", lean) + Paragraph("c", "10pt", "", "center");
        static string Leaned(string word, double skew, double x, double y) => string.Create(CultureInfo.InvariantCulture, $"<d:rect {{a}} d:style-name=\"l\" v:width=\"30mm\" v:height=\"16mm\" d:transform=\"skewX ({skew}) translate ({x}mm {y}mm)\"><x:p x:style-name=\"c\">{word}</x:p></d:rect>");
        Stands("Words in shapes that lean", "fodp", Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(Flat("fodp", Leaned("one", 0.4, 12, 10) + Leaned("two", -0.4, 50, 10) + Leaned("three", 0.8, 25, 45), leaning)).Replace("</office:font-face-decls>",
            "<style:font-face style:name=\"L\" svg:font-family=\"'Liberation Sans'\"/></office:font-face-decls>", StringComparison.Ordinal)), "one@58.6,54.5;two@186.1,54.5;three@78.6,153.7");
    }

    /// <summary>Sheets: notes that are shown, the arrows and circles that explain formulas, slanted cells.</summary>
    void Sheets()
    {
        const string size = "f:page-width=\"10cm\" f:page-height=\"8cm\" f:margin=\"0cm\"", empty = "<t:table-cell/>";
        static string Column(string name, double mm) => string.Create(CultureInfo.InvariantCulture, $"<s:style s:name=\"{name}\" s:family=\"table-column\"><s:table-column-properties s:column-width=\"{mm}mm\"/></s:style>");
        static string Row(string name, double mm) => string.Create(CultureInfo.InvariantCulture, $"<s:style s:name=\"{name}\" s:family=\"table-row\"><s:table-row-properties s:row-height=\"{mm}mm\" s:use-optimal-row-height=\"false\"/></s:style>");
        static string Table(string rows, string columns) => $"<o:spreadsheet><t:table t:name=\"S\" t:style-name=\"ta\">{columns}{rows}</t:table></o:spreadsheet>";
        static string Cells(string row, params string[] cells) => $"<t:table-row t:style-name=\"{row}\">{string.Concat(cells)}</t:table-row>";
        var sizes = Column("c", 20) + Row("r", 10);
        const string columns = "<t:table-column t:style-name=\"c\" t:number-columns-repeated=\"5\"/>";

        // A note: its box, the line that leads to the cell, and the shadow the style of notes says to have, in the color of the note's own.
        static string Note(string style, int x, int y) => $"<t:table-cell o:value-type=\"string\"><o:annotation o:display=\"true\" d:style-name=\"{style}\" v:x=\"{x}mm\" v:y=\"{y}mm\" v:width=\"30mm\" v:height=\"15mm\"><x:p/></o:annotation><x:p/></t:table-cell>";
        const string mark = "<d:marker d:name=\"Arrow\" v:viewBox=\"0 0 20 30\" v:d=\"M10 0l-10 30h20z\"/>";
        static string Usual(string shadow) => $"<s:style s:name=\"Note\" s:family=\"graphic\"><s:graphic-properties d:stroke=\"solid\" d:fill=\"solid\" d:fill-color=\"#ffffc0\" d:shadow=\"{shadow}\"/></s:style>";
        var looks = sizes + Shape("g1", "d:stroke=\"solid\" v:stroke-width=\"1mm\" v:stroke-color=\"#0000ff\" d:fill=\"solid\" d:fill-color=\"#ffcc00\" d:marker-start=\"Arrow\" d:marker-start-width=\"6mm\" d:shadow=\"hidden\" d:shadow-offset-x=\"3mm\" d:shadow-offset-y=\"2mm\" d:shadow-color=\"#808080\" d:auto-grow-height=\"false\"")
            + Shape("g2", "d:stroke=\"solid\" v:stroke-width=\"1mm\" v:stroke-color=\"#ff0000\" d:fill=\"none\" d:shadow=\"visible\" d:shadow-offset-x=\"3mm\" d:shadow-offset-y=\"2mm\" d:auto-grow-height=\"false\"");
        foreach (var (what, shadow, wanted) in new[] { ("with a shadow", "visible", "ffcc00 808080 808080 0000ff 0000ff 0000ff ffffff ffffff ffffff ffffff ffffff ffffff 000000 ffffff ff0000 ff0000"), ("without one", "hidden", "ffcc00 ffffff ffffff 0000ff 0000ff 0000ff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ff0000 ff0000") })
            Shows("Notes " + what, "fods", Whole("spreadsheet", Table(Cells("r", Note("g1", 40, 20)) + Cells("r", empty) + Cells("r", empty) + Cells("r", empty) + Cells("r", empty, Note("g2", 55, 55)), columns), looks, mark + Usual(shadow), size: size),
                "45,25 72,30 55,36.3 40,30 55,20 30,27.5 30,15 22,2 20,8 41,36.5 60,60 87,66 70,71.5 70,72.4 55,65 48,62.5", wanted);

        // The line leaves from the side its cell lies at, with a knee; where nothing says how notes look, it ends in a head all the same.
        string Around(string more) => Whole("spreadsheet", Table(Cells("r", empty) + Cells("r", empty, Note("g3", 50, 2)) + Cells("r", empty, empty, empty, Note("g3", 15, 50)) + Cells("r", empty) + Cells("r", empty, empty, empty, Note("g3", 68, 60)) + Cells("r", empty), columns),
            sizes + Shape("g3", $"d:stroke=\"solid\" v:stroke-width=\"1mm\" v:stroke-color=\"#0000ff\" d:fill=\"solid\" d:fill-color=\"#ffcc00\" d:auto-grow-height=\"false\" {more}"), size: size) is var file ? Encoding.UTF8.GetString(file) : "";
        foreach (var (what, more, wanted) in new[] { ("where they like", "", "0000ff 0000ff 0000ff 0000ff ffffff ffffff ffcc00 0000ff 0000ff 000000 ffffff 0000ff ffffff"), ("at their sides", "d:caption-escape-direction=\"horizontal\"", "0000ff 0000ff 0000ff 0000ff ffffff ffffff ffcc00 0000ff 0000ff 000000 ffffff 0000ff ffffff"), ("above or below them", "d:caption-escape-direction=\"vertical\"", "ffffff 0000ff ffffff ffffff 0000ff 0000ff 0000ff ffcc00 ffffff 000000 ffffff ffffff ffffff"), ("by the way to their cell", "d:caption-escape-direction=\"auto\"", "0000ff 0000ff 0000ff 0000ff ffffff ffffff ffcc00 ffcc00 ffffff 000000 ffffff 0000ff ffffff") })
            Shows("Lines leave notes " + what, "fods", Encoding.UTF8.GetBytes(Around(more)), "44,9.5 41.5,9.9 55,57.5 71,40 30,43 54,28 65,15 71,67.4 76.4,54 45.6,60 45.6,50.4 79,22 60,67", wanted);

        // Arrows to the cells a formula reads, a frame round a range, a circle round what may not stand there.
        static string Range(string cells, bool error = false) => $"<t:highlighted-range t:cell-range-address=\"{cells}\" t:direction=\"from-same-table\"{(error ? " t:contains-error=\"true\"" : "")}/>";
        static string Marked(string marks) => $"<t:table-cell t:formula=\"of:=&quot;&quot;\" o:value-type=\"string\" o:string-value=\"\"><t:detective>{marks}</t:detective><x:p/></t:table-cell>";
        Shows("Arrows and circles", "fods", Whole("spreadsheet", Table(Cells("r", empty, empty, empty, Marked(Range("S.A1:S.B1"))) + Cells("r", empty) + Cells("r", empty, empty, empty, Marked(Range("S.A3:S.A3", true)))
            + Cells("r", empty) + Cells("r", empty, Marked("<t:highlighted-range t:marked-invalid=\"true\"/>")), columns), sizes, size: size), "30,5 50,5 62.2,5 63.7,5.3 5,5 5,25 62.2,25 17.5,45 42.5,45 30,39.3 30,50.7 19,41", "0000ff 0000ff 0000ff 5f5fff 0000ff ff0000 ff0000 ff0000 ff0000 ff0000 ff0000 ffffff");

        // Slanted cells: the ground and the lines lean with the text, by the edge they go with, over what the neighbor has.
        static string Look(string name, string cell) => $"<s:style s:name=\"{name}\" s:family=\"table-cell\" s:parent-style-name=\"Default\"><s:table-cell-properties {cell}/></s:style>";
        const string leaning = "s:rotation-angle=\"45\" f:background-color=\"#99ff99\" f:border=\"2pt solid #ff0000\"";
        var slanted = sizes + Look("a", leaning) + Look("b", leaning + " s:rotation-align=\"top\"") + Look("c0", leaning + " s:rotation-align=\"center\"") + Look("d", leaning + " s:rotation-align=\"none\"") + Look("n", "f:background-color=\"#ffff99\"");
        static string Styled(string look, string text = "") => text.Length == 0 ? $"<t:table-cell t:style-name=\"{look}\"/>" : $"<t:table-cell t:style-name=\"{look}\" o:value-type=\"string\"><x:p>{text}</x:p></t:table-cell>";
        Shows("Slanted cells", "fods", Whole("spreadsheet", Table(string.Concat(new[] { "a", "b", "c0", "d" }.SelectMany(look => new[] { Cells("r", Styled("n"), Styled(look, "."), Styled("n"), Styled("n")), Cells("r", empty) })), columns), slanted,
            "<s:default-style s:family=\"table-cell\"/><s:style s:name=\"Default\" s:family=\"table-cell\"/>", size: size), string.Join(' ', Enumerable.Range(0, 4).SelectMany(i => new[] { (22, 2), (30, 5), (28, 8), (48, 2), (42, 8), (14, 8), (25, 5), (45, 5) }.Select(p => $"{p.Item1},{p.Item2 + 20 * i}"))), "ffff99 99ff99 99ff99 ff0000 ff0000 ffff99 ff0000 ff0000 99ff99 99ff99 99ff99 ffff99 ffff99 99ff99 99ff99 ffff99 ffff99 99ff99 99ff99 ffff99 ffff99 ffff99 99ff99 ffff99 99ff99 99ff99 99ff99 ffff99 ffff99 ffff99 99ff99 ffff99");
    }
}
