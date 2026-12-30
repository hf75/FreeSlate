using FreeSlate;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

public sealed partial class OdfPlaceSteps
{
    /// <summary>What a shape drawn in a text says of its place, and of its text.</summary>
    const string DrawnIn = "fo:padding=\"0cm\" draw:auto-grow-height=\"false\" draw:auto-grow-width=\"false\" fo:wrap-option=\"wrap\" draw:textarea-vertical-align=\"top\" ";
    const string RunThrough = "style:run-through=\"foreground\" style:wrap=\"run-through\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" ";

    /// <summary>The same texts, each in a shape 8 cm wide of its own, on a slide, in a drawing and in shapes drawn in a text.</summary>
    IEnumerable<(string Where, string File)> InShapes(string automatic, params string[] texts)
    {
        string Place(int k) => $"svg:x=\"{1 + 9 * (k % 3)}cm\" svg:y=\"{1 + 4 * (k / 3)}cm\" svg:width=\"8cm\" svg:height=\"3.5cm\"";
        foreach (var (where, kind) in new[] { ("slides", "presentation"), ("drawings", "graphics") })
            yield return (where, Drawing(string.Concat(texts.Select((text, k) => TextBox("s", Place(k), text))), Shape("s", DrawnIn, "standard") + automatic, kind: kind));
        yield return ("shapes in texts", Text(P("anchor" + string.Concat(texts.Select((text, k) => Custom("s", "text:anchor-type=\"paragraph\" " + Place(k).Replace("8cm", "7cm").Replace("svg:x=\"19cm\"", "svg:x=\"5cm\""), text)))),
            Shape("s", DrawnIn + RunThrough) + automatic));
    }

    /// <summary>Tabs in shapes: stops at the end of the line and beyond it, the usual distance, and what stands behind the last word of a line.</summary>
    void TabsOfShapes()
    {
        string Style(string name, string looks, params string[] stops) => Para(name, looks, "fo:font-size=\"14pt\"", parent: null, within: stops.Length > 0 ? TabStops(stops) : "");
        var styles = Style("P0", "") + Style("P1", "style:tab-stop-distance=\"3cm\"") + Style("P2", "loext:tab-stop-distance=\"3cm\"") + Style("P3", "", Stop("12cm")) + Style("P4", "", Stop("12cm", "right")) + Style("P5", "", Stop("7.5cm", "right"), Stop("12cm", "center"))
            + Style("P6", "fo:margin-left=\"2cm\" fo:text-indent=\"-2cm\"", Stop("3cm")) + Style("P7", "fo:text-align=\"center\"") + Style("P8", "fo:text-align=\"end\"");
        // Stops of paragraphs that begin within their shape: none lies further from its edge than the line is long.
        var set = Style("M0", "fo:margin-left=\"2cm\"", Stop("4cm"), Stop("7cm")) + Style("M1", "fo:margin-left=\"1cm\" fo:text-indent=\"1cm\"", Stop("6.5cm", "right")) + Style("M2", "fo:margin-left=\"2cm\" fo:text-indent=\"-1cm\" fo:margin-right=\"1cm\"", Stop("7cm"));
        foreach (var (where, file) in InShapes(set, P("a0" + Tab + "b0", "M0") + P("a1" + Tab + "b1", "M1"), P("a2" + Tab + "b2", "M2") + P("a3 mm" + Tab + "b3", "M2")))
            Stand($"{where}: tabs of paragraphs with margins", "a0, b0, a1, b1, a2, b2, a3, b3", file);
        foreach (var (where, file) in InShapes(styles, P("a0" + Tab + "b0", "P0") + P("a1" + Tab + "b1", "P1") + P("a2" + Tab + "b2", "P2"), P("a3" + Tab + "b3", "P3") + P("a4" + Tab + "b4", "P4"), P("a5" + Tab + "b5" + Tab + "c5", "P5") + P("a6" + Tab + "b6" + Tab + "c6", "P6"),
            P("a7" + Tab, "P7") + P("b7" + Tab + Tab, "P7") + P("c7", "P7"), P("a8" + Tab, "P8") + P("b8" + Tab + Tab, "P8") + P("c8", "P8"), P("a9 " + Words("mmmm", 2) + " mm" + Tab + "b9mmm", "P0")))
            Stand($"{where}: tabs whose stop lies at the end of the line or beyond it", "a0, b0, a1, b1, b2, b3, b4, b5, c5, b6, c6, a7, b7, c7, a8, b8, c8, a9, b9mmm", file);
    }

    /// <summary>Links and fields of slides and drawings stay together where they can.</summary>
    void LinksOfShapes()
    {
        static string Link(string text) => $"<text:a xlink:type=\"simple\" xlink:href=\"https://example.org/\">{text}</text:a>";
        var styles = Para("P0", "", "fo:font-size=\"14pt\"", parent: null) + Para("P1", "fo:text-align=\"center\"", "fo:font-size=\"14pt\"", parent: null) + Para("P2", "fo:text-align=\"end\"", "fo:font-size=\"14pt\"", parent: null);
        var texts = new[] { "start", "centered", "end" }.SelectMany((_, k) => new[]
        {
            P($"a{k} mmmm mmmm " + Link($"b{k} mmmm mmmm c{k}") + $" d{k} mm", "P" + k) + P($"e{k}" + Link("mmmm mmmm mmmm mm") + $"f{k}", "P" + k),
            P($"g{k} " + Link(Words("mmmm", 9)) + $" h{k}", "P" + k),
            P($"i{k} " + Link(Words("mmmm", 6)) + Break + $"j{k}", "P" + k),
        }).ToArray();
        foreach (var (where, file) in InShapes(styles, texts).Take(2))
            Stand($"{where}: links are one piece", string.Join(", ", Enumerable.Range(0, 3).SelectMany(k => "abcdefghij".Select(c => $"{c}{k}"))), file);
        var held = InShapes(styles, P("a0 mmmm " + "<presentation:footer/>" + " b0", "P0"), P("a1 mmmm <presentation:footer/> b1", "P1"), P("a2 mmmm <presentation:footer/> b2", "P2")).First().File
            .Replace("<office:presentation>", "<office:presentation><presentation:footer-decl presentation:name=\"f\">mmmm mmmm mmmm</presentation:footer-decl>").Replace("<draw:page ", "<draw:page presentation:use-footer-name=\"f\" ");
        Stand("a footer is one piece", "a0, b0, a1, b1, a2, b2", held);
    }

    /// <summary>Blanks before line breaks, empty paragraphs and lines, and the signs of lists beside them.</summary>
    void BreaksOfShapes()
    {
        var styles = string.Concat(new[] { "start", "center", "end", "justify" }.Select((side, k) => Para("P" + k, $"fo:text-align=\"{side}\"", "fo:font-size=\"14pt\"", parent: null)))
            + string.Concat(new[] { 60, 150 }.Select(share => Para("Q" + share, $"fo:line-height=\"{share}%\"", "fo:font-size=\"14pt\"", parent: null)));
        foreach (var (where, file) in InShapes(styles, string.Concat(Enumerable.Range(0, 4).Select(k => P($"a{k} mm b{k} " + Break + $"c{k} mm d{k}<text:s text:c=\"3\"/>" + Break + $"e{k} ", "P" + k))),
            P("", "Q60") + P("f0", "Q60") + P("", "Q60") + P("f1" + Break, "Q60") + P("f2", "Q60"), P("", "Q150") + P("g0", "Q150") + P("", "Q150") + P("g1" + Break, "Q150") + P("g2", "Q150"),
            P(Break + "h0" + Break + Break + "h1", "Q60"), P(Break + "i0" + Break + Break + "i1", "Q150")))
            Stand($"{where}: blanks before a break, and lines without words", string.Join(", ", Enumerable.Range(0, 4).SelectMany(k => "abcde".Select(c => $"{c}{k}"))) + ", f0, f1, f2, g0, g1, g2, h0, h1, i0, i1", file);
        string Signs(string name, string share, string font = "OpenSymbol") => ListStyle(name, $"<text:list-level-style-bullet text:level=\"1\" text:bullet-char=\"●\"><style:list-level-properties text:min-label-width=\"0.8cm\"/><style:text-properties fo:font-family=\"{font}\" fo:font-size=\"{share}\"/></text:list-level-style-bullet>");
        var lists = Signs("L45", "45%") + Signs("L100", "100%") + Signs("L200", "200%", "Liberation Sans");
        foreach (var (where, file) in InShapes(styles + lists, Items("L45", P("", "P0"), P("a0", "P0")), Items("L100", P("", "P0"), P("a1", "P0"), P("", "P0"), P("a2", "P0")), Items("L200", P("", "P0"), P("a3", "P0"))).Take(2))
            Stand($"{where}: empty items of lists show their sign and are as high as it", "a0, a1, a2, a3", file);
    }

    /// <summary>The numbers of lists on slides are in the letters' own font whatever their level names, and how wide letters are that shrank.</summary>
    void WidthsOfSlides()
    {
        static string Numbers(string name, string looks) => ListStyle(name, "<text:list-level-style-number text:level=\"1\" text:start-value=\"888\" style:num-format=\"1\" style:num-suffix=\")\"><style:list-level-properties text:min-label-width=\"3cm\" fo:text-align=\"end\"/>"
            + $"<style:text-properties {looks} fo:font-size=\"100%\"/></text:list-level-style-number>");
        Stand("slides: numbers in the letters' own font", "888), a0, a1", Drawing(TextBox("s", "svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"8cm\" svg:height=\"2cm\"", Items("L0", P("<text:s/>a0", "P0"))) + TextBox("s", "svg:x=\"12cm\" svg:y=\"2cm\" svg:width=\"8cm\" svg:height=\"2cm\"", Items("L1", P(S("<text:s/>a1", "T"), "P0"))),
            Shape("s", DrawnIn, "standard") + Para("P0", letters: "fo:font-size=\"24pt\"", parent: null) + Span("T", "fo:font-weight=\"bold\"") + Numbers("L0", "fo:font-family=\"DejaVu Sans\"") + Numbers("L1", "fo:font-family=\"DejaVu Sans\""), kind: "presentation"));
        // Bold letters have a bold number, but a plain bullet.
        static IEnumerable<SceneItem> All(IEnumerable<SceneItem> items) => items.SelectMany(item => item is IHoldsItems holder ? All(holder.Items) : [item]);
        var path = Path.Combine(at, "signs.fodp");
        System.IO.File.WriteAllText(path, Drawing(TextBox("s", "svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"8cm\" svg:height=\"4cm\"", Items("L0", P(S("aa", "T"), "P0")) + Items("B0", P(S("bb", "T"), "P0"))),
            Shape("s", DrawnIn, "standard") + Para("P0", letters: "fo:font-size=\"24pt\"", parent: null) + Span("T", "fo:font-weight=\"bold\"") + Numbers("L0", "fo:font-family=\"Liberation Sans\"")
                + ListStyle("B0", "<text:list-level-style-bullet text:level=\"1\" text:bullet-char=\"–\"><style:list-level-properties text:min-label-width=\"1cm\"/><style:text-properties fo:font-family=\"Liberation Sans\" fo:font-size=\"100%\"/></text:list-level-style-bullet>"), kind: "presentation"));
        Is("slides: the number of bold letters is bold, their bullet is not", "888) bold, aa bold, – plain, bb bold", string.Join(", ", PptxConverter.ToScenes(path).SelectMany(page => All(page.Items)).OfType<SvgTextItem>().Select(t => $"{t.Text} {(t.Bold ? "bold" : "plain")}")));
        // What a level says of the place of its words and what their paragraph says add up, whatever they are.
        static string Room(string name, string room) => ListStyle(name, $"<text:list-level-style-bullet text:level=\"1\" text:bullet-char=\"–\"><style:list-level-properties {room}/><style:text-properties fo:font-family=\"Liberation Sans\" fo:font-size=\"100%\"/></text:list-level-style-bullet>");
        Stand("slides: margins of paragraphs in lists", "a0, b0, c0", Drawing(TextBox("s", "svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"8cm\" svg:height=\"4cm\"", Items("L0", P("<text:s/>a0", "P0"))
                + "<text:list text:style-name=\"L1\"><text:list-header>" + P("b0", "P1") + "</text:list-header></text:list>" + Items("L1", P("<text:s/>c0", "P2"))),
            Shape("s", DrawnIn, "standard") + Para("P0", "fo:margin-left=\"1cm\"", parent: null) + Para("P1", "fo:margin-left=\"2cm\" fo:text-indent=\"-1cm\"", parent: null) + Para("P2", "fo:margin-left=\"2cm\"", parent: null)
                + Room("L0", "text:space-before=\"1cm\"") + Room("L1", "text:space-before=\"1cm\" text:min-label-width=\"1cm\""), kind: "presentation"));
        var line = "Hamburgefonstiv quick brown fox jumps over a lazy dog x";
        foreach (var lines in new[] { 8, 9, 10 })
            Stand($"slides: the widths of letters that shrink to fit, {lines} lines", "x0", Drawing(TextBox("s", "svg:x=\"1cm\" svg:y=\"2cm\" svg:width=\"26cm\" svg:height=\"70pt\"", string.Concat(Enumerable.Range(0, lines).Select(k => P(line + k, "P0")))),
                Shape("s", DrawnIn + "draw:fit-to-size=\"shrink-to-fit\" style:shrink-to-fit=\"true\"", "standard") + Para("P0", letters: "fo:font-size=\"14pt\"", parent: null), kind: "presentation"));
    }
}
