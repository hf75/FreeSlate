using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

public sealed partial class OdfPlaceSteps
{
    /// <summary>Where a line begins and ends.</summary>
    static string Ends(string style, double x1, double y1, double x2, double y2) => FormattableString.Invariant($"draw:style-name=\"{style}\" svg:x1=\"{x1}cm\" svg:y1=\"{y1}cm\" svg:x2=\"{x2}cm\" svg:y2=\"{y2}cm\"");

    /// <summary>The words of lines, which run along them, and of connectors, which stand upright in the box these span.</summary>
    void WordsOfLines()
    {
        // Every way a line can run: to the right, down, to the left, up, and between.
        (double, double, double, double)[] ways = [(2, 3, 9, 3), (12, 3, 19, 6), (26, 3, 21, 6), (2, 14, 2, 8), (6, 8, 6, 14), (15, 14, 9, 9), (27, 9, 18, 14)];
        foreach (var (what, looks, paragraphs) in new[]
        {
            ("where nothing is said", "", ""), ("in the middle", "draw:textarea-vertical-align=\"middle\"", ""), ("at the bottom", "draw:textarea-vertical-align=\"bottom\"", ""), ("at the right", "draw:textarea-horizontal-align=\"right\"", ""),
            ("centered", "", "fo:text-align=\"center\""),
        })
        {
            var style = Shape("L", "draw:stroke=\"solid\" " + looks, "standard", paragraphs);
            Stand("words of lines " + what, string.Join(", ", ways.Select((_, i) => "ab" + i)), Drawing(string.Concat(ways.Select((way, i) => $"<draw:line {Ends("L", way.Item1, way.Item2, way.Item3, way.Item4)}>{P("ab" + i)}</draw:line>")), style));
            foreach (var kind in new[] { "line", "standard", "curve" })
            {
                var shapes = string.Concat(ways.Where(way => way.Item1 != way.Item3).Select((way, i) =>
                {
                    var (x1, y1, x2, y2) = way;
                    var middle = (x1 + x2) / 2 * 1000;
                    var path = FormattableString.Invariant(kind switch
                    {
                        "line" => $"M{x1 * 1000} {y1 * 1000}L{x2 * 1000} {y2 * 1000}",
                        "curve" => $"M{x1 * 1000} {y1 * 1000}C{middle} {y1 * 1000} {middle} {y2 * 1000} {x2 * 1000} {y2 * 1000}",
                        _ => $"M{x1 * 1000} {y1 * 1000}H{middle}V{y2 * 1000}H{x2 * 1000}",
                    });
                    return FormattableString.Invariant($"<draw:connector draw:type=\"{kind}\" {Ends("L", x1, y1, x2, y2)} svg:d=\"{path}\" svg:viewBox=\"0 0 {Math.Abs(x2 - x1) * 1000 + 1} {Math.Abs(y2 - y1) * 1000 + 1}\">{P("ab" + i)}</draw:connector>");
                }));
                Stand($"words of connectors ({kind}) {what}", "ab0, ab1, ab2, ab3, ab4", Drawing(shapes, style));
            }
        }
    }

    /// <summary>Words that were typed onto a picture, beside the same in rectangles: neither grows with them, and lines do not break.</summary>
    void WordsOnPictures()
    {
        foreach (var kind in new[] { "graphics", "presentation" })
        {
            foreach (var (what, looks) in new[]
            {
                ("where nothing is said", ""), ("that break lines and grow", "fo:wrap-option=\"wrap\" draw:auto-grow-height=\"true\""), ("in the middle", "draw:textarea-horizontal-align=\"center\" draw:textarea-vertical-align=\"middle\""),
                ("at the bottom right", "draw:textarea-horizontal-align=\"right\" draw:textarea-vertical-align=\"bottom\" draw:auto-grow-height=\"true\""),
            })
            {
                var text = P("aa words that are wider than all of it") + P("bb");
                var place = (int row) => $"svg:x=\"6cm\" svg:y=\"{2 + row * 6}cm\" svg:width=\"5cm\" svg:height=\"3cm\"";
                var shapes = $"<draw:frame draw:style-name=\"g\" {place(0)}{(kind == "presentation" ? " presentation:class=\"graphic\"" : "")}>{Dot.Replace("</draw:image>", text + "</draw:image>")}</draw:frame>"
                    + $"<draw:rect draw:style-name=\"g\" {place(1)}>{text.Replace("aa", "cc").Replace("bb", "dd")}</draw:rect><draw:ellipse draw:style-name=\"g\" {place(2)}>{text.Replace("aa", "ee").Replace("bb", "ff")}</draw:ellipse>";
                Stand($"words on a picture, a rectangle and an ellipse of {kind} {what}", "aa, bb, cc, dd, ee, ff", Drawing(shapes, Shape("g", looks, "standard"), kind: kind));
            }
        }
    }

    /// <summary>What dimension lines say: how far from what they measure, on which side, along or across the line, or beside it.</summary>
    void DimensionLines()
    {
        foreach (var (what, looks) in new[]
        {
            ("where nothing is said", ""), ("further off", "draw:line-distance=\"1.5cm\""), ("on the other side", "draw:placing=\"below\""), ("below the line", "draw:measure-vertical-align=\"below\""), ("on the line", "draw:measure-vertical-align=\"center\""),
            ("across", "draw:parallel=\"true\""), ("before it", "draw:measure-align=\"left-outside\""), ("behind it", "draw:measure-align=\"right-outside\""), ("with room around", "fo:padding-left=\"1cm\" fo:padding-bottom=\"0.2cm\" fo:padding-top=\"0.5cm\""),
        })
        {
            // Read from the left or from below, whatever way the line runs; the last line is too short for its words.
            (double, double, double, double)[] ways = [(4, 4, 11, 4), (24, 4, 16, 4), (4, 10, 4, 17), (12, 17, 12, 10), (16, 10, 22, 13), (26, 16, 26.6, 16)];
            var looked = Shape("M", "draw:stroke=\"solid\" " + looks, "standard", letters: "fo:font-size=\"12pt\"");
            Stand("a dimension's words " + what, string.Join(", ", ways.Select((_, i) => "ab" + i)), Drawing(string.Concat(ways.Select((way, i) => $"<draw:measure {Ends("M", way.Item1, way.Item2, way.Item3, way.Item4)}>{P("ab" + i)}</draw:measure>")), looked));
        }
        const string place = "text:anchor-type=\"paragraph\" ", stands = "style:run-through=\"foreground\" style:wrap=\"run-through\" style:vertical-pos=\"from-top\" style:vertical-rel=\"page\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"page\" draw:stroke=\"solid\" ";
        foreach (var (what, looks) in new[] { ("where nothing is said", ""), ("further off", "draw:line-distance=\"1.5cm\""), ("on the other side", "draw:placing=\"below\"") })
            Stand("a dimension's words in a text " + what, "aa, ab", Text(P($"<draw:measure {place}{Ends("M", 4, 7, 11, 7)}>{P("ab")}</draw:measure>aa"), Shape("M", stands + looks, letters: "fo:font-size=\"14pt\"")));
    }

    /// <summary>Lines round pictures, and words on one that are changed where they stand.</summary>
    void LinesOfPictures()
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is { Length: > 0 })
            return;
        var at = Path.Combine(this.at, "picture.fodg");
        string Frame(string style, string text = "") => $"<draw:frame draw:style-name=\"{style}\" svg:x=\"6cm\" svg:y=\"2cm\" svg:width=\"5cm\" svg:height=\"3cm\">{Dot.Replace("</draw:image>", text + "</draw:image>")}</draw:frame>";
        string Lined(string style)
        {
            System.IO.File.WriteAllText(at, Drawing(Frame(style), Shape("known", "", "standard") + Shape("alone", "") + Shape("lost", "", "nosuch") + Shape("own", "draw:stroke=\"solid\"")).Replace("draw:stroke=\"none\" draw:fill=\"none\"", "draw:stroke=\"solid\" draw:fill=\"none\""),
                new UTF8Encoding(false));
            var saved = Path.ChangeExtension(at, ".pptx");
            using (var deck = PresentationDocument.Open(at))
                deck.Save(saved);
            using var package = ZipFile.OpenRead(saved);
            using var slide = package.GetEntry("ppt/slides/slide1.xml")!.Open();
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            return XDocument.Load(slide).Descendants().Single(e => e.Name.LocalName == "pic").Descendants(a + "ln").Any(line => line.Element(a + "noFill") == null) ? "a line" : "none";
        }
        // Measured: a picture has the lines of the usual style only where its own style stands on it.
        Is("a picture whose style stands on the usual one", "a line", Lined("known"));
        Is("a picture whose style stands on none", "none", Lined("alone"));
        Is("a picture whose style stands on one that is not there", "none", Lined("lost"));
        Is("a picture whose style says its line itself", "a line", Lined("own"));

        System.IO.File.WriteAllText(at, Drawing(Frame("known", P("ab words")), Shape("known", "", "standard")), new UTF8Encoding(false));
        var changed = Path.Combine(this.at, "picture-changed.fodg");
        using (var deck = PresentationDocument.Open(at))
        {
            deck.Insert(deck.Slides[0].Bodies[0].Paragraphs[0], 3, "more ");
            deck.Save(changed);
        }
        var file = Regex.Replace(System.IO.File.ReadAllText(changed), ">\\s+<", "><");
        Is("words changed on a picture of a flat file", "in its place", Regex.IsMatch(file, "</office:binary-data><text:p[^>]*>(<text:span[^>]*>)?ab more words") && Regex.Count(file, "<text:p[ >]") == 1 ? "in its place" : file[Math.Max(0, file.IndexOf("<draw:frame", StringComparison.Ordinal))..][..Math.Min(400, file.Length)]);

        // A line of any width stands where the file says, not on whole pixels.
        System.IO.File.WriteAllText(at, Drawing("<draw:rect draw:style-name=\"r\" svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"3cm\" svg:height=\"2cm\"/>", Shape("r", "draw:stroke=\"solid\" svg:stroke-width=\"0.1cm\"", "standard")), new UTF8Encoding(false));
        static IEnumerable<string> Strokes(IEnumerable<SceneItem> items) => items.SelectMany(item => (item switch { ShapePathItem path => path.Attributes, ShapeRectItem rectangle => rectangle.Attributes, _ => null } is { } attributes
            ? Regex.Matches(attributes, "stroke-width=\"([^\"]*)\"").Select(m => m.Groups[1].Value) : [])
            .Concat(item is IHoldsItems holder ? Strokes(holder.Items) : []));
        Is("the width of a line in a drawing", "3.78", string.Join(' ', Strokes(PptxConverter.ToScenes(at)[0].Items).Distinct()));
    }
}
