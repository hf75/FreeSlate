using System.Globalization;

namespace XlsxCheck.Checks;

public sealed partial class OdfPlaceSteps
{
    /// <summary>Shapes whose style stands on one the file does not have, and files without the usual style of shapes.</summary>
    void ShapesOfUnknownStyles()
    {
        const string place = "svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"8cm\" svg:height=\"4cm\"";
        const string look = "draw:auto-grow-height=\"false\" draw:textarea-vertical-align=\"top\" draw:textarea-horizontal-align=\"justify\"";
        foreach (var kind in new[] { "presentation", "graphics" })
        {
            string File(string looks, string parent) => Drawing(TextBox("s", place, P("aa") + P("bb")) + Custom("c", place.Replace("svg:x=\"2cm\"", "svg:x=\"14cm\""), P("cc " + Words("mmmm", 6) + " dd")),
                Shape("s", look + looks, parent) + Shape("c", look + looks, parent), kind: kind);
            Stand($"{kind}: a style that is not there is the usual one", "aa, bb, cc, dd", File("", "gone").Replace("draw:stroke=\"none\" draw:fill=\"none\"", "draw:stroke=\"none\" draw:fill=\"none\" fo:padding-left=\"1cm\" fo:padding-top=\"0.5cm\" fo:wrap-option=\"wrap\""));
            var bare = File("", "standard").Replace("style:name=\"standard\"", "style:name=\"other\"");
            Stand($"{kind}: a file without the usual style has LibreOffice's own", "aa*, bb*, cc*, dd*", bare);
            Stand($"{kind}: a shape breaks its lines where nothing says otherwise", "aa, bb, cc, dd", File(" fo:padding=\"0cm\"", "standard").Replace("<style:graphic-properties fo:wrap-option=\"no-wrap\"/>", ""));
            Stand($"{kind}: letters that no style gives a size", "aa, bb", File(" fo:padding=\"0cm\"", "standard").Replace(" fo:font-size=\"18pt\"", ""));
        }
    }

    /// <summary>Text higher or wider than its shape.</summary>
    void TextBeyondShapes()
    {
        const string look = "fo:padding=\"0cm\" draw:auto-grow-height=\"false\" draw:auto-grow-width=\"false\" ";
        var lines = P("aa") + P("bb") + P("cc");
        foreach (var packed in new[] { false, true })
        {
            var how = packed ? "of a package" : "of a flat file";
            foreach (var across in new[] { "justify", "left", "center" })
            {
                string Row(Func<string, string, string> shape, int top, string words) =>
                    string.Concat(new[] { "top", "middle", "bottom" }.Select((down, k) => shape(down[..1], $"svg:x=\"{2 + 8 * k}cm\" svg:y=\"{top}cm\" svg:width=\"6cm\" svg:height=\"0.9cm\"").Replace("aa", words[..1] + k + "a").Replace("cc", words[..1] + k + "c")));
                Stand($"text higher than its shape {how}, {across}", "f0a, f1a, f2a, f2c, s0a, s1a, s2a, s2c, w0a, w1a, w2a, w2c", Drawing(
                    Row((style, place) => TextBox(style, place, lines), 4, "f") + Row((style, place) => Custom(style, place, lines), 10, "s") + Row((style, place) => Custom("w" + style, place, lines), 16, "w"),
                    string.Concat(new[] { "top", "middle", "bottom" }.Select(down => $"draw:textarea-vertical-align=\"{down}\" draw:textarea-horizontal-align=\"{across}\"" is var stands
                        ? Shape(down[..1], look + stands, "standard") + Shape("w" + down[..1], look + "fo:wrap-option=\"wrap\" " + stands, "standard") : ""))), packed);
            }
            const string within = "style:run-through=\"foreground\" style:wrap=\"run-through\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" ";
            Stand($"text higher than a shape drawn in a text {how}", "s0a, s1a, s2a, l0a, l1a, l2a", Text(P("anchor" + string.Concat(new[] { "justify", "left" }.Select((across, row) => string.Concat(new[] { "top", "middle", "bottom" }
                .Select((down, k) => Custom(across[..1] + down[..1], $"text:anchor-type=\"paragraph\" svg:x=\"{4 * k}cm\" svg:y=\"{3 + row * 4}cm\" svg:width=\"3cm\" svg:height=\"0.9cm\"", lines.Replace("aa", (row == 0 ? "s" : "l") + k + "a"))))))),
                string.Concat(new[] { "justify", "left" }.Select(across => string.Concat(new[] { "top", "middle", "bottom" }.Select(down =>
                    Shape(across[..1] + down[..1], look + within + $"draw:textarea-vertical-align=\"{down}\" draw:textarea-horizontal-align=\"{across}\"")))))), packed);
        }

        // Lines that do not break and are wider than their shape: the widest decides where they stand.
        var wide = P("aa " + Words("mmmm", 6) + " bb") + P("cc", "C") + P("dd", "R");
        var sides = Para("C", "fo:text-align=\"center\"", parent: null) + Para("R", "fo:text-align=\"end\"", parent: null);
        const string narrow = "svg:x=\"8cm\" svg:y=\"{0}cm\" svg:width=\"3cm\" svg:height=\"3cm\"";
        Stand("words wider than a shape that does not break them", "aa, bb, cc, dd", Drawing(Custom("s", narrow.Replace("{0}", "2"), wide), Shape("s", look + "draw:textarea-vertical-align=\"top\"", "standard") + sides));
        Stand("in the middle of a shape whose own paragraphs are centered", "aa, bb, cc, dd", Drawing(Custom("s", narrow.Replace("{0}", "2") + " draw:text-style-name=\"C\"", wide), Shape("s", look + "draw:textarea-vertical-align=\"top\"", "standard") + sides));
        Stand("words wider than a shape drawn in a text", "aa, bb, cc, dd", Text(P("anchor" + Custom("s", "text:anchor-type=\"paragraph\" " + narrow.Replace("{0}", "2"), wide)),
            Shape("s", look + "style:run-through=\"foreground\" style:wrap=\"run-through\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" draw:textarea-vertical-align=\"top\"") + sides));
    }

    /// <summary>
    /// Shapes that grow with their text: the area for it is a part of the shape, whose own size decides where the text stands. Frames get no smaller,
    /// other shapes do, and where lines do not break they get wider and narrower.
    /// </summary>
    void GrowingShapes()
    {
        const string look = "fo:padding=\"0cm\" ";
        string[] stands = ["top", "middle", "bottom"], sides = ["justify", "left", "right"];
        foreach (var (what, kind) in new[] { ("which say so", "draw:auto-grow-height=\"true\" "), ("which do not say", ""), ("which do not grow", "draw:auto-grow-height=\"false\" ") })
        {
            var styles = string.Concat(stands.SelectMany(down => sides.Select(across =>
                Shape(down[..1] + across[..1], look + kind + $"fo:wrap-option=\"{(across == "justify" ? "wrap" : "no-wrap")}\" draw:textarea-vertical-align=\"{down}\" draw:textarea-horizontal-align=\"{across}\"", "standard"))));
            string Row(int top, string word, string text) => string.Concat(stands.SelectMany((down, k) => sides.Select((across, n) =>
                Custom(down[..1] + across[..1], $"svg:x=\"{2 + 9 * n}cm\" svg:y=\"{top + 6 * k}cm\" svg:width=\"5cm\" svg:height=\"3cm\"", text.Replace("aa", word + (3 * k + n)))
                    .Replace("draw:type=\"rectangle\"", "draw:text-areas=\"3163 3163 18437 10800\" draw:type=\"mso-spt100\""))));
            var words = string.Join(", ", Enumerable.Range(0, 9).Select(n => "a" + n));
            Stand("shapes with little text, " + what, words, Drawing(Row(2, "a", P("aa")), styles));
            Stand("shapes with much text, " + what, words, Drawing(Row(2, "a", P("aa " + Words("mmm", 3)) + P("bb") + P("cc")), styles, kind: "presentation"));
        }
        Stand("frames that grow to both sides of their lines", "aa, bb, cc", Drawing(string.Concat(sides.Select((across, n) => TextBox(across[..1], $"svg:x=\"12cm\" svg:y=\"{2 + 4 * n}cm\" svg:width=\"3cm\" svg:height=\"1cm\"", P($"{"abc"[n]}{"abc"[n]} " + Words("mmm", 4))))),
            string.Concat(sides.Select(across => Shape(across[..1], look + $"draw:auto-grow-height=\"true\" draw:auto-grow-width=\"true\" draw:textarea-horizontal-align=\"{across}\"", "standard")))));
    }

    /// <summary>Titles and texts of slides whose styles are not there, or stand on none: they look as the master page's styles for their kind say.</summary>
    void PlaceholdersOfUnknownStyles()
    {
        static string Held(string name, string looks = "", string paragraphs = "", string letters = "", string parent = "") =>
            Shape(name, looks, null, paragraphs, letters).Replace("style:family=\"graphic\"", "style:family=\"presentation\"" + (parent.Length > 0 ? $" style:parent-style-name=\"{parent}\"" : ""));
        const string bare = "fo:padding=\"0cm\" draw:auto-grow-height=\"false\" ";
        var common = Held("Default-title", bare + "draw:textarea-vertical-align=\"middle\"", "fo:text-align=\"center\"", "fo:font-size=\"30pt\" fo:color=\"#c00000\"")
            + Held("Default-subtitle", bare + "draw:textarea-vertical-align=\"bottom\"", "fo:text-align=\"center\"", "fo:font-size=\"26pt\" fo:color=\"#0000c0\"")
            + Held("Default-outline1", bare, "fo:text-align=\"end\"", "fo:font-size=\"20pt\" fo:color=\"#00a000\"");
        var kinds = new[] { "title", "subtitle", "outline", "text" };
        foreach (var (what, style) in new[] { ("no parent", "none"), ("a parent that is not there", "gone"), ("no style that is there", "nowhere"), ("the usual parent", "known") })
            Stand("texts of a slide that name " + what, string.Join(", ", kinds.Select((_, n) => $"x{n}*")), Drawing(string.Concat(kinds.Select((kind, n) =>
                TextBox("", $"svg:x=\"{10 + 65 * n}mm\" svg:y=\"2cm\" svg:width=\"6cm\" svg:height=\"4cm\"", P("x" + n)).Replace("draw:style-name=\"\"", $"presentation:style-name=\"{(style == "known" ? "k" + n : style)}\" presentation:class=\"{kind}\"").Replace(" text:style-name=\"Standard\"", ""))),
                Held("none", "draw:stroke=\"none\"") + Held("gone", "draw:stroke=\"none\"", parent: "Other-title") + string.Concat(kinds.Select((kind, n) => Held("k" + n, "draw:stroke=\"none\"", parent: "Default-" + (kind == "text" ? "title" : kind == "outline" ? "outline1" : kind)))),
                common, "presentation"));
        Stand("a slide with several titles", "x0*, x1*, x2*", Drawing(string.Concat(Enumerable.Range(0, 3).Select(n =>
            TextBox("", $"svg:x=\"{1 + n}cm\" svg:y=\"{2 + 5 * n}cm\" svg:width=\"12cm\" svg:height=\"3cm\"", P("x" + n)).Replace("draw:style-name=\"\"", "presentation:style-name=\"t\" presentation:class=\"title\"").Replace(" text:style-name=\"Standard\"", ""))),
            Held("t", "draw:stroke=\"none\"", parent: "Default-title"), common, "presentation"));
    }

    /// <summary>How text shrinks to its shape, and where close and empty lines stand.</summary>
    void ShrunkTexts()
    {
        const string look = "fo:padding=\"0cm\" draw:auto-grow-height=\"false\" draw:auto-grow-width=\"false\" fo:wrap-option=\"wrap\" ";
        const string shrinks = "style:shrink-to-fit=\"true\" ";
        string Row(string style, IEnumerable<string> texts, string height = "3cm") => string.Concat(texts.Select((text, k) => TextBox(style, $"svg:x=\"{1 + 5 * k}cm\" svg:y=\"2cm\" svg:width=\"4.5cm\" svg:height=\"{height}\"", text)));
        string Lines(string word, int count) => string.Concat(Enumerable.Range(0, count).Select(n => P(word + n)));
        foreach (var down in new[] { "top", "middle", "bottom" })
        {
            var file = Drawing(Row("s", [Lines("a", 5), Lines("b", 5) + P("") + P(""), Lines("c", 5) + P(S("", "T")), Lines("d", 5) + P("<text:s/>"), P("") + Lines("e", 5)]), Shape("s", look + shrinks + $"draw:textarea-vertical-align=\"{down}\"", "standard") + Span("T", "fo:font-size=\"30pt\""), kind: "presentation");
            Stand($"empty paragraphs at the end do not make text smaller, {down}", "a0, a4, b0, b4, c0, c4, d0, d4, e0, e4", file);
            Stand($"lines closer than single ones, {down}", "a0, a1, b0, b1", Drawing(Row("s", [Lines("a", 2).Replace("<text:p>", "<text:p text:style-name=\"P\">"), Lines("b", 2).Replace("<text:p>", "<text:p text:style-name=\"Q\">")]),
                Shape("s", look + $"draw:textarea-vertical-align=\"{down}\"", "standard") + Para("P", "fo:line-height=\"60%\"", parent: null) + Para("Q", "fo:line-height=\"85%\"", parent: null), kind: "presentation"));
        }
        var sizes = new[] { 60, 44, 35, 30, 20 };
        foreach (var (what, share) in new[] { ("a little", 0.78), ("much", 0.53), ("very much", 0.3) })
            Stand($"the sizes that text shrinks to, {what}", string.Join(", ", sizes.Select((_, k) => "x" + k)), Drawing(string.Concat(sizes.Select((size, k) =>
                TextBox("s", string.Create(CultureInfo.InvariantCulture, $"svg:x=\"1cm\" svg:y=\"{1 + 4 * k}cm\" svg:width=\"26cm\" svg:height=\"{size * 2.234 * share:0.0}pt\""), P("mmmm x" + k, "P" + size) + P("mm", "P" + size)))),
                Shape("s", look + shrinks + "draw:textarea-vertical-align=\"top\"", "standard") + string.Concat(sizes.Select(size => Para("P" + size, letters: $"fo:font-size=\"{size}pt\"", parent: null)))));
        // The empty line behind a last break is as high as the break's letters, and so is a line that ends with a tab.
        var ends = new[] { S("a0", "T") + Break, S("b0" + Break, "T"), "c0" + S(Break, "T"), "d0" + Break + S("", "T"), "e0" + S(Tab, "T"), "f0" + S("<text:s/>", "T") + Break };
        const string empty = "the empty line behind a last break and the letters of tabs";
        Stand("slides: " + empty, "a0, b0, c0, d0, e0, f0", Drawing(string.Concat(ends.Select((text, k) => TextBox("s", $"svg:x=\"{1 + 4 * k}cm\" svg:y=\"2cm\" svg:width=\"3.5cm\" svg:height=\"5cm\"", P(text)))),
            Shape("s", look + "draw:textarea-vertical-align=\"bottom\"", "standard") + Span("T", "fo:font-size=\"30pt\""), kind: "presentation"));
        Stand("shapes drawn in a text: " + empty, "a0, b0, c0, d0, e0, f0", Text(P("anchor" + string.Concat(ends.Select((text, k) => Custom("s", $"text:anchor-type=\"paragraph\" svg:x=\"{28 * k}mm\" svg:y=\"2cm\" svg:width=\"2.5cm\" svg:height=\"5cm\"", P(text))))),
            Shape("s", look + "style:run-through=\"foreground\" style:wrap=\"run-through\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" draw:textarea-vertical-align=\"bottom\"") + Span("T", "fo:font-size=\"30pt\"")));
    }
}
