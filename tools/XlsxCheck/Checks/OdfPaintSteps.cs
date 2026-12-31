using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using SkiaSharp;

namespace XlsxCheck.Checks;

/// <summary>
/// Pages of OpenDocument files where only the colors tell whether they are right: fillings, grounds of pages, shapes that lean, the ends of
/// lines, notes, arrows and slanted cells. A page is drawn and looked at in some places; the colors wanted there are those of the pages
/// LibreOffice 26.8 prints of the same files.
/// </summary>
public sealed partial class OdfPaintSteps : PaintSteps
{
    public override string Name => "odfpaint";

    public override void Run(string folder)
    {
        Gradients();
        Turned();
        Hatches();
        Pictures();
        Grounds();
        Paragraphs();
        Programs();
        Leaning();
        Ends();
        Shadows();
        Sizes();
        Sheets();
        Conditions();
        Letters();
        TablesOverPages();
        BeyondCells();
        SpacesAtLineEnds();
        GroundsOfLetters();
        SharesOfTurned();
    }

    const string Open = "urn:oasis:names:tc:opendocument:xmlns:", Newest = "LibreOffice/26.8.4.2$Windows_X86_64 LibreOffice_project/a", Link = "xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"";
    const string Names = $"xmlns:office=\"{Open}office:1.0\" xmlns:style=\"{Open}style:1.0\" xmlns:text=\"{Open}text:1.0\" xmlns:table=\"{Open}table:1.0\" xmlns:fo=\"{Open}xsl-fo-compatible:1.0\" xmlns:svg=\"{Open}svg-compatible:1.0\" xmlns:number=\"{Open}datastyle:1.0\" "
        + $"xmlns:meta=\"{Open}meta:1.0\" xmlns:of=\"{Open}of:1.2\" xmlns:draw=\"{Open}drawing:1.0\" xmlns:presentation=\"{Open}presentation:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\" xmlns:calcext=\"urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0\"";

    static readonly Dictionary<string, string> Prefixes = new() { ["o"] = "office", ["s"] = "style", ["x"] = "text", ["t"] = "table", ["f"] = "fo", ["v"] = "svg", ["n"] = "number", ["m"] = "meta", ["d"] = "draw" };

    [GeneratedRegex("(?<=[<\\s/])[osxtfvnmd](?=:)")]
    private static partial Regex Short();

    static string Written(string markup) => Short().Replace(markup, m => Prefixes[m.Value]);

    /// <summary>What places a shape of a text by the corner of its page; other kinds of files take no notice of it.</summary>
    const string Placed = "s:run-through=\"foreground\" s:wrap=\"run-through\" s:horizontal-pos=\"from-left\" s:horizontal-rel=\"page\" s:vertical-pos=\"from-top\" s:vertical-rel=\"page\"";

    /// <summary>The style of a shape.</summary>
    static string Shape(string name, string look, string more = "") => $"<s:style s:name=\"{name}\" s:family=\"graphic\" {more}><s:graphic-properties {Placed} {look}/></s:style>";

    /// <summary>A file with one page of ten by eight centimeters without margins, by the ending of its name: {a} in the shapes is what anchors them in a text.</summary>
    static byte[] Flat(string kind, string shapes, string automatic = "", string common = "", string page = "", string generator = Newest, string size = "f:page-width=\"10cm\" f:page-height=\"8cm\" f:margin=\"0cm\"")
    {
        shapes = shapes.Replace("{a}", kind == "fodt" ? "x:anchor-type=\"paragraph\"" : "", StringComparison.Ordinal);
        var (type, body) = kind switch
        {
            "fodt" => ("text", $"<o:text><x:p x:style-name=\"Standard\">{shapes}</x:p></o:text>"),
            "fods" => ("spreadsheet", $"<o:spreadsheet><t:table t:name=\"S\" t:style-name=\"ta\"><t:shapes>{shapes}</t:shapes><t:table-column t:style-name=\"all\"/><t:table-row t:style-name=\"high\"><t:table-cell/></t:table-row></t:table></o:spreadsheet>"),
            "fodp" => ("presentation", $"<o:presentation><d:page d:name=\"p\" d:master-page-name=\"Standard\">{shapes}</d:page></o:presentation>"),
            _ => ("graphics", $"<o:drawing><d:page d:name=\"p\" d:master-page-name=\"Standard\">{shapes}</d:page></o:drawing>"),
        };
        return Whole(type, body, automatic, common, page, generator, size);
    }

    internal static byte[] Whole(string type, string body, string automatic = "", string common = "", string page = "", string generator = Newest, string size = "f:page-width=\"10cm\" f:page-height=\"8cm\" f:margin=\"0cm\"", string master = "") => Encoding.UTF8.GetBytes(Written(
        $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><o:document {Names} o:version=\"1.3\" o:mimetype=\"application/vnd.oasis.opendocument.{type}\"><o:meta><m:generator>{generator}</m:generator></o:meta>"
        + $"<o:font-face-decls><s:font-face s:name=\"S\" v:font-family=\"Arial\" s:font-family-generic=\"swiss\"/></o:font-face-decls><o:styles>{common}<s:style s:name=\"Standard\" s:family=\"paragraph\" s:class=\"text\"/></o:styles>"
        + $"<o:automatic-styles>{automatic}<s:style s:name=\"all\" s:family=\"table-column\"><s:table-column-properties s:column-width=\"99mm\"/></s:style><s:style s:name=\"high\" s:family=\"table-row\"><s:table-row-properties s:row-height=\"78mm\" s:use-optimal-row-height=\"false\"/></s:style><s:style s:name=\"ta\" s:family=\"table\" s:master-page-name=\"Standard\"><s:table-properties t:display=\"true\"/></s:style><s:page-layout s:name=\"PM\"><s:page-layout-properties {size} {page}/></s:page-layout></o:automatic-styles>"
        + $"<o:master-styles><s:master-page s:name=\"Standard\" s:page-layout-name=\"PM\" {master}/></o:master-styles><o:body>{body}</o:body></o:document>"));

    /// <summary>The same shapes on a slide, on a sheet and in a text.</summary>
    void Everywhere(string what, string shapes, string automatic, string common, string places, string colors, string? inText = null, int copied = 5, string? inBook = null)
    {
        foreach (var kind in new[] { "fodp", "fods", "fodt" })
        {
            var (file, wanted) = (Flat(kind, shapes, automatic, common), kind == "fodt" && inText != null ? inText : colors);
            Shows($"{what} ({kind})", kind, file, places, wanted);
            Copied($"{what} ({kind})", kind, file, places, wanted, copied, kind == "fods" ? inBook : null);
        }
    }

    static string Rect(string style, double x, double y, double w, double h, string inner = "") =>
        string.Create(CultureInfo.InvariantCulture, $"<d:rect d:style-name=\"{style}\" {{a}} v:x=\"{x}mm\" v:y=\"{y}mm\" v:width=\"{w}mm\" v:height=\"{h}mm\">{inner}</d:rect>");

    static string Gradient(string name, string kind, string more = "", string inner = "") =>
        $"<d:gradient d:name=\"{name}\" d:style=\"{kind}\" d:start-color=\"#00ff00\" d:end-color=\"#ff0000\" {more}>{inner}</d:gradient>";

    static string Filled(string name, string gradient, string more = "") => Shape(name, $"d:stroke=\"none\" d:fill=\"gradient\" d:fill-gradient-name=\"{gradient}\" {more}");

    void Gradients()
    {
        static string Even(int border = 0) => $"d:start-intensity=\"100%\" d:end-intensity=\"100%\" d:border=\"{border}%\"";
        // The six kinds, turned, with a border and about places beside the middle.
        (string Kind, string More)[] kinds = [("linear", Even() + " d:angle=\"30deg\""), ("axial", Even(20) + " d:angle=\"45deg\""), ("radial", Even() + " d:cx=\"30%\" d:cy=\"70%\""),
            ("ellipsoid", Even() + " d:cx=\"50%\" d:cy=\"50%\" d:angle=\"30deg\""), ("square", Even() + " d:cx=\"40%\" d:cy=\"40%\" d:angle=\"0deg\""), ("rectangular", Even() + " d:cx=\"50%\" d:cy=\"50%\" d:angle=\"20deg\"")];
        var common = string.Concat(kinds.Select((k, i) => Gradient("G" + i, k.Kind, k.More)));
        var automatic = string.Concat(kinds.Select((_, i) => Filled("a" + i, "G" + i)));
        var shapes = string.Concat(kinds.Select((_, i) => Rect("a" + i, 5 + i % 3 * 31, 5 + i / 3 * 35, 28, 30)));
        var places = string.Join(' ', kinds.SelectMany((_, i) => new[] { (3, 3), (14, 15), (8, 22), (25, 5), (20, 27) }.Select(p => $"{5 + i % 3 * 31 + p.Item1},{5 + i / 3 * 35 + p.Item2}")));
        Everywhere("Gradients of six kinds", shapes, automatic, common, places, "1ae500 808000 946c00 6c9400 d52a00 fc0300 00ff00 0cf300 0af500 c63900 16ea00 996700 f10e00 00ff00 5ca300 3fc000 fd0100 8a7600 40be00 669a00 669a00 cd3200 55aa00 16e900 01fd00 35ca00 fe0100 906f00 40bf00 4eb100",
            inBook: "1ae500 808000 946c00 6c9400 d52a00 ff0000 16ea00 0af500 0cf300 af5100 ffffff bb4400 c73900 0af500 817f00 3bc400 ea1500 788700 5fa000 4db300 48b700 b24d00 38c700 3bc400 00ff00 ffffff c43b00 57a800 837d00 4ab500");

        // Intensities dim the color of every stop, by its place on the way.
        const string stop = "<loext:gradient-stop v:offset=\"{0}\" loext:color-type=\"rgb\" loext:color-value=\"{1}\"/>";
        static string Stops(params (string At, string Color)[] stops) => string.Concat(stops.Select(s => string.Format(CultureInfo.InvariantCulture, stop, s.At, s.Color)));
        (string More, string Inner)[] dimmed = [("d:start-intensity=\"40%\" d:end-intensity=\"90%\"", ""), ("d:start-intensity=\"100%\" d:end-intensity=\"30%\"", Stops(("0", "#00ff00"), ("0.5", "#ffffff"), ("1", "#ff0000"))),
            ("d:start-intensity=\"50%\" d:end-intensity=\"50%\"", Stops(("0", "#00ff00"), ("1", "#ff0000"))), ("d:start-intensity=\"100%\" d:end-intensity=\"100%\"", Stops(("0", "#00ff00"), ("0.5", "#ffffff"), ("0.5", "#0000ff"), ("1", "#ff0000")))];
        common = string.Concat(dimmed.Select((d, i) => Gradient("G" + i, "linear", d.More + " d:angle=\"90deg\" d:border=\"0%\"", d.Inner)));
        shapes = string.Concat(dimmed.Select((_, i) => Rect("a" + i, 10, 5 + i * 18, 80, 15)));
        places = string.Join(' ', dimmed.SelectMany((_, i) => new[] { 14, 30, 48, 52, 70, 86 }.Select(x => $"{x},{12 + i * 18}")));
        Everywhere("Gradients whose stops are dimmed", shapes, automatic, common, places, "0c6100 3a4c00 6d3500 793100 ac1a00 da0500 11f611 53d253 9eaa9e a29e9e 7a5353 561111 067a00 206000 3d4300 433d00 602000 7a0600 1aff1a 80ff80 f3fff3 0c00f3 800080 e6001a",
            inBook: "0a6200 354e00 673800 713400 a21e00 ce0a00 0ef70e 4dd54d 94af94 a4a7a4 826161 602222 057b00 1e6200 394700 3f4100 5a2600 730d00 15ff15 77ff77 e4ffe4 fbfffb 6a0096 cb0035");
    }

    /// <summary>Fillings lie level over the box round an outline, however its shape is turned or mirrored.</summary>
    void Turned()
    {
        var picture = Convert.ToBase64String(Quarters());
        var common = Gradient("G", "linear", "d:start-intensity=\"100%\" d:end-intensity=\"100%\" d:border=\"0%\" d:angle=\"0deg\"") + $"<d:fill-image d:name=\"F\"><o:binary-data>{picture}</o:binary-data></d:fill-image>";
        var automatic = Filled("g", "G") + Shape("p", "d:stroke=\"none\" d:fill=\"bitmap\" d:fill-image-name=\"F\" s:repeat=\"stretch\"") + Shape("t", "d:stroke=\"none\" d:fill=\"bitmap\" d:fill-image-name=\"F\" s:repeat=\"repeat\" d:fill-image-width=\"8mm\" d:fill-image-height=\"8mm\" d:fill-image-ref-point=\"top-left\"");
        // Thirty degrees counterclockwise about the upper left corner, then to its place.
        static string Turn(string style, double x, double y) => string.Create(CultureInfo.InvariantCulture, $"<d:rect d:style-name=\"{style}\" {{a}} v:width=\"24mm\" v:height=\"14mm\" d:transform=\"rotate (0.523598775598299) translate ({x}mm {y}mm)\"/>");
        var shapes = Turn("g", 4, 20) + Turn("p", 36, 20) + Turn("t", 68, 20)
            // The right half of its box alone, mirrored: the left one.
            + string.Concat(new[] { "g", "p", "t" }.Select((style, i) => $"<d:custom-shape d:style-name=\"{style}\" {{a}} v:x=\"{4 + 32 * i}mm\" v:y=\"45mm\" v:width=\"28mm\" v:height=\"28mm\"><d:enhanced-geometry v:viewBox=\"0 0 100 100\" d:mirror-horizontal=\"true\" d:type=\"non-primitive\" d:enhanced-path=\"M 50 0 L 100 0 100 100 50 100 Z N\"/></d:custom-shape>"));
        var places = string.Join(' ', new[] { 0, 32, 64 }.SelectMany(x => new[] { (9, 21), (17, 17), (25, 10), (13, 29), (26, 18) }.Select(p => $"{x + p.Item1},{p.Item2}").Concat(new[] { (6, 48), (14, 48), (6, 70), (14, 60), (22, 60) }.Select(p => $"{x + p.Item1},{p.Item2}"))));
        Everywhere("Fillings of turned and mirrored shapes", shapes, automatic, common, places, "8b7500 60a000 15ea00 de2100 6b9500 1ce300 1ce300 e31c00 8a7600 ffffff 0000ff ff0000 00ff00 0000ff 00ff00 ff0000 00ff00 0000ff ffff00 ffffff ffff00 00ff00 00ff00 0000ff 00ff00 ff0000 ff0000 ff0000 0000ff ffffff",
            inBook: "916f00 669a00 1ce300 e31c00 718f00 29d600 29d600 f60900 9a6600 ffffff 0000ff ff0000 00ff00 0000ff 00ff00 ff0000 00ff00 0000ff ffff00 ffffff 0000ff ff0000 ff7878 ffffba ff0000 ffffff ffff00 ffffff 00ff00 00ff00");
    }

    void Hatches()
    {
        static string Hatch(string name, string kind, string distance, string angle = "0") => $"<d:hatch d:name=\"{name}\" d:style=\"{kind}\" d:color=\"#000000\" d:distance=\"{distance}\" d:rotation=\"{angle}\"/>";
        const string fill = "d:stroke=\"none\" d:fill=\"hatch\" d:fill-hatch-solid=\"false\" d:fill-hatch-name=";
        // Lines of a tenth of a point, as far apart as the file says, to a tenth of a point; in a text by a factor farther.
        foreach (var (kind, wanted, slanted) in new[] { ("fodp", "38 from 17.79 by 3.70", "15 from 0.66 by 8.80"), ("fods", "38 from 17.79 by 3.70", "15 from 0.66 by 8.80"), ("fodt", "21 from 20.61 by 6.50", "9 from 7.38 by 15.53") })
        {
            Ruled($"Lines of a hatch ({kind})", kind, Flat(kind, Rect("h", 10, 10, 60, 50), Shape("h", fill + "\"H\""), Hatch("H", "single", "0.13cm")), "40,5 40,65", wanted);
            Ruled($"Slanted lines of a hatch ({kind})", kind, Flat(kind, Rect("h", 10, 10, 60, 50), Shape("h", fill + "\"H\""), Hatch("H", "single", "0.3cm", "300")), "12,12 45,45", slanted);
        }
        // Their ground is a color of its own.
        Everywhere("A hatch with a ground", Rect("h", 10, 10, 60, 50), Shape("h", fill.Replace("false", "true") + "\"H\" d:fill-color=\"#ffcc00\""), Hatch("H", "triple", "1cm"), "12,12 75,40 31,34", "ffcc00 ffffff ffcc00", "ffcc00 ffffff ffcc00");
        // On the pages of a text and in its frames the first line lies at the edge itself.
        Ruled("Lines of a hatch on the pages of a text", "fodt", Flat("fodt", "", "", Hatch("H", "single", "0.2cm"), fill + "\"H\" d:background-size=\"full\""), "40,0.2 40,75", "21 from 9.45 by 10.00");
        Ruled("Lines of a hatch in a frame", "fodt", Whole("text", "<o:text><x:p><d:frame d:style-name=\"h\" x:anchor-type=\"paragraph\" v:x=\"10mm\" v:y=\"10mm\" v:width=\"60mm\" v:height=\"50mm\"><d:text-box><x:p/></d:text-box></d:frame></x:p></o:text>",
            Shape("h", fill + "\"H\" f:border=\"none\" f:padding=\"0cm\"", "s:parent-style-name=\"Frame\""), Hatch("H", "single", "0.2cm") + "<s:style s:name=\"Frame\" s:family=\"graphic\"/>"), "40,5 40,65", "15 from 14.19 by 10.00");
    }
}
