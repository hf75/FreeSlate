using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

/// <summary>Lines on LibreOffice's slides to the hundredth of a millimeter, and the sizes at which texts fit the shapes that shrink them.</summary>
public sealed partial class OdfPlaceSteps
{
    /// <summary>The texts of a presentation's first slide as they are drawn, from the corner of their shape in hundredths of a millimeter, with their sizes in points.</summary>
    List<(string Text, double X, double Y, double Size)> Written(string file)
    {
        var path = Path.Combine(at, "written.fodp");
        System.IO.File.WriteAllBytes(path, new UTF8Encoding(false).GetBytes(file));
        static IEnumerable<SvgTextItem> Within(IEnumerable<SceneItem> items) =>
            items.SelectMany(item => item is SvgTextItem text ? [text] : item is IHoldsItems held ? Within(held.Items) : Enumerable.Empty<SvgTextItem>());
        return [.. Within(PptxConverter.ToScenes(path)[0].Items).Select(t => (t.Text, t.Positions[0] * 2540 / 96, t.Y * 2540 / 96, t.Size * 0.75))];
    }

    /// <summary>
    /// Where the words of lists stand on slides: behind the label, which takes its room also where it is not shown, never at the margin of
    /// the lines that follow; the places the paragraph says and those of its list add up.
    /// </summary>
    void Labels()
    {
        // Lines begin with aa and the letter of their column, the next line with bb.
        static string Lists(string list, string style) => string.Concat(new[] { ("x", "item"), ("y", "header") }.Select((way, column) =>
        {
            var (letter, kind) = way;
            return $"<text:list text:style-name=\"{list}\"><text:list-{kind}>{P($"aa{letter} {new string('m', 9)} bb{letter} {new string('m', 14)}", style)}</text:list-{kind}></text:list>";
        }));
        static string List(string name, string label, string room) => $"<text:list-style style:name=\"{name}\">{label.Replace("@", $"<style:list-level-properties {room}/>")}</text:list-style>";
        const string number = "<text:list-level-style-number text:level=\"1\" style:num-format=\"1\" style:num-suffix=\".\">@<style:text-properties fo:font-size=\"100%\"/></text:list-level-style-number>";
        const string dash = "<text:list-level-style-bullet text:level=\"1\" text:bullet-char=\"\u2013\">@<style:text-properties style:font-name=\"Liberation Sans\" fo:font-family=\"Liberation Sans\" fo:font-size=\"100%\"/></text:list-level-style-bullet>";
        const string nothing = "<text:list-level-style-number text:level=\"1\" style:num-format=\"\">@<style:text-properties fo:font-size=\"100%\"/></text:list-level-style-number>";
        const string room = "text:space-before=\"0.6cm\" text:min-label-width=\"0.9cm\"";
        var lists = List("N0", number, "") + List("N1", number, room) + List("D0", dash, "") + List("D1", dash, room) + List("E0", nothing, "") + List("E1", nothing, room);
        var looks = Para("Pz", "fo:margin-left=\"0cm\" fo:text-indent=\"0cm\"", "fo:font-size=\"14pt\"", parent: null) + Para("Ph", "fo:margin-left=\"1cm\" fo:text-indent=\"-0.5cm\"", "fo:font-size=\"14pt\"", parent: null)
            + Para("Pi", "fo:margin-left=\"0.5cm\" fo:text-indent=\"0.3cm\"", "fo:font-size=\"14pt\"", parent: null) + Para("Pj", "fo:margin-left=\"0.5cm\" fo:text-indent=\"-1cm\"", "fo:font-size=\"14pt\"", parent: null);
        foreach (var (what, style) in new[] { ("without places of their own", "Pz"), ("that hang", "Ph"), ("with an indent", "Pi"), ("that hang over the edge", "Pj") })
        {
            // The words of the shapes are told apart by a letter for each.
            var shapes = string.Concat(new[] { "N0", "N1", "D0", "D1", "E0", "E1" }.Select((list, i) => TextBox("g", $"svg:x=\"{1 + 9 * (i % 3)}cm\" svg:y=\"{1 + 7 * (i / 3)}cm\" svg:width=\"8.5cm\" svg:height=\"6cm\"",
                Lists(list, style).Replace("aa", "a" + (char)('a' + i)).Replace("bb", "b" + (char)('a' + i)))));
            // Two words stand so close behind their labels that a reader of the page takes both for one.
            Stand("slides: list paragraphs " + what, string.Join(", ", Enumerable.Range(0, 6).SelectMany(i => new[] { "x", "y" }.SelectMany(l => new[] { $"a{(char)('a' + i)}{l}", $"b{(char)('a' + i)}{l}" }).Where(w => w is not ("aax" or "acx")))),
                Drawing(shapes, Shape("g", "fo:padding=\"0cm\" draw:auto-grow-height=\"false\" fo:wrap-option=\"wrap\" draw:textarea-vertical-align=\"top\"", "standard") + looks + lists, kind: "presentation"));
        }
    }

    void Shrinking()
    {
        static string Said(double number) => number.ToString("0.###", CultureInfo.InvariantCulture);
        string Boxed(string paragraphs, double height, string size, string looks, string more = "") => Drawing(
            TextBox("s", $"svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"20cm\" svg:height=\"{Said(height)}cm\"", paragraphs),
            Shape("s", "fo:padding=\"0cm\" draw:auto-grow-height=\"false\" draw:textarea-vertical-align=\"top\" fo:wrap-option=\"wrap\" " + more, "standard") + Para("P1", looks, $"fo:font-size=\"{size}pt\"", parent: null), kind: "presentation");
        // The first baseline from the top, the next line's distance, and that of one behind an empty line.
        (string Size, string Spacing, string Wanted)[] lines =
        [
            ("8.5", "", "271 335 670"), ("10.5", "", "334 411 822"), ("13.5", "", "428 530 1060"), ("12", "60%", "228 284 568"), ("12", "75%", "284 356 711"), ("12", "90%", "341 427 853"),
            ("12", "105%", "408 497 994"), ("12", "120%", "479 568 1136"),
        ];
        foreach (var (size, spacing, wanted) in lines)
        {
            var at = Written(Boxed(P("x", "P1") + P("x", "P1") + P("", "P1") + P("x", "P1"), 15, size, spacing.Length == 0 ? "" : $"fo:line-height=\"{spacing}\"")).Select(t => t.Y).ToList();
            Is($"slides: lines of {size} points{(spacing.Length == 0 ? "" : " at " + spacing)}", wanted, string.Create(CultureInfo.InvariantCulture, $"{at[0]:0} {at[1] - at[0]:0} {at[2] - at[1]:0}"));
        }
        // Letters are whole dots high, of a size in whole hundredths of a millimeter.
        foreach (var (size, wanted) in new[] { ("10.5", 10343), ("13", 12839), ("14", 13909) })
        {
            var width = 20000 - Written(Boxed(P(Words("aaaaaaaa", 6), "P1"), 3, size, "fo:text-align=\"end\""))[0].X;
            Is($"slides: the width of a line of {size} points", wanted.ToString(CultureInfo.InvariantCulture), Math.Abs(width - wanted) < 5 ? wanted.ToString(CultureInfo.InvariantCulture) : Said(width));
        }
        // t is a paragraph of text, e an empty one; a text may be a hundredth too high, and halves of points fall to either side.
        (string Pattern, string Size, double Height, string Wanted)[] sizes =
        [
            ("tteetteet", "24", 3.15, "10"), ("tteetteet", "24", 3.149, "8"), ("tt", "10", 0.576, "9"), ("tt", "30", 1.646, "25"), ("tt", "15", 0.698, "10"), ("tt", "25", 1.144, "18"), ("tt", "20", 0.636, "9"), ("tt", "44", 1.768, "28"),
        ];
        foreach (var (pattern, size, height, wanted) in sizes)
            Is($"slides: {pattern} of {size} points in {Said(height)} cm", wanted,
                Said(Math.Round(Written(Boxed(string.Concat(pattern.Select(c => P(c == 't' ? "x" : "", "P1"))), height, size, "", "style:shrink-to-fit=\"true\""))[0].Size, 2)));

        string Placed(int column, int row, string height) => $"svg:x=\"{1 + 5 * column}cm\" svg:y=\"{1 + 5 * row}cm\" svg:width=\"4.5cm\" svg:height=\"{height}\"";
        static string Fitting(string name, string anchor, string more = "style:shrink-to-fit=\"true\"") => Shape(name, $"fo:padding=\"0cm\" draw:auto-grow-height=\"false\" fo:wrap-option=\"wrap\" draw:textarea-vertical-align=\"{anchor}\" {more}", "standard");
        var none = P("", "P1");
        string Filled(string word, int count) => string.Concat(Enumerable.Repeat(P(word, "P1"), count));
        Stand("slides: shrinking texts with empty paragraphs and lines", "aa, ab, ba, bb, ca, cb, da, db, ea, eb, fa, fb, ga, gb, ha, hb, ia, ib", Drawing(
            TextBox("top", Placed(0, 0, "3.4cm"), P("aa", "P1") + none + none + P("mm", "P1") + none + P("ab", "P1") + none) + TextBox("middle", Placed(1, 0, "3.4cm"), none + P("ba", "P1") + none + P("mm", "P1") + P("bb", "P1") + none + none)
                + TextBox("bottom", Placed(2, 0, "3.4cm"), P("ca", "P1") + Filled("mm", 3) + P("cb", "P1") + none) + TextBox("middle", Placed(3, 0, "1cm"), P("da", "P1") + Filled("mm", 9) + P("db", "P1"))
                + TextBox("bottom", Placed(4, 0, "1cm"), P("ea", "P1") + none + Filled("mm", 9) + P("eb", "P1") + none) + TextBox("top", Placed(0, 1, "3.4cm"), P("fa" + Break + Break + "mm" + Break, "P1") + P("mm" + Break + " " + Break + "fb", "P1"))
                + TextBox("said", Placed(1, 1, "3.4cm"), P("ga", "P2") + Filled("mm", 3) + P("gb", "P2")) + TextBox("top", Placed(2, 1, "3.4cm"), P("", "P2") + P("ha", "P2") + P("", "P2") + P("mm", "P2") + P("hb", "P2"))
                + TextBox("still", Placed(3, 1, "3.4cm"), P("", "P2") + P("ia", "P2") + P("", "P2") + P("ib", "P2") + none),
            Fitting("top", "top") + Fitting("middle", "middle") + Fitting("bottom", "bottom") + Fitting("said", "top", "draw:fit-to-size=\"shrink-to-fit\" loext:fit-to-size-font-scale=\"40%\" loext:fit-to-size-spacing=\"80%\"") + Fitting("still", "middle", "")
                + Para("P1", "fo:margin-bottom=\"0.1cm\"", "fo:font-size=\"24pt\"", parent: null) + Para("P2", "fo:line-height=\"120%\"", "fo:font-size=\"24pt\"", parent: null), kind: "presentation"));
    }
}
