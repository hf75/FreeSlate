namespace XlsxCheck.Checks;

public sealed partial class OdfPlaceSteps
{
    /// <summary>The letters of the parts of the world, each of a font and a size of its own, so that places tell which of them blanks, digits and signs have.</summary>
    const string Scripts = "fo:font-family=\"'Times New Roman'\" fo:font-size=\"12pt\" style:font-family-asian=\"'MS UI Gothic'\" style:font-size-asian=\"18pt\" style:font-family-complex=\"Tahoma\" style:font-size-complex=\"24pt\"";

    /// <summary>Digits, blanks and signs beside letters of several scripts, in both directions, in texts and on slides.</summary>
    void LettersOfScripts()
    {
        foreach (var (what, words, text) in new[]
        {
            ("digits between letters from right to left", "\u05D0, 11, \u05D1, 22, c, 33, \u05D2, ee", "\u05D0 11 \u05D1 22 c 33 \u05D2 ee"), ("digits before letters from right to left", "11, \u05D0, 22, \u05D1", "11 \u05D0 22 \u05D1"),
            ("brackets around both", "\u05D0, b, \u05D1, \u05D2, d, \u05D3, e", "\u05D0 [ b \u05D1 ] \u05D2 ( d \u05D3 ) e"), ("signs between both", "\u05D0, \u2022, b, \u20AC, \u05D1, +, c, \u05D2", "\u05D0 \u2022 b \u20AC \u05D1 + c \u05D2"),
            ("blanks in a row", "\u05D0, \u05D1, c, \u05D2, d", "\u05D0 <text:s text:c=\"3\"/>\u05D1 <text:s text:c=\"4\"/>c <text:s text:c=\"2\"/>\u05D2 <text:s text:c=\"5\"/>d"),
            ("digits and signs beside letters of Asia", "a, 11, \u6F22, 22, \u5B57, \u2022, b, \u20AC, c", "a 11 \u6F22 22 \u5B57 \u2022 b \u20AC c"), ("signs beside Thai letters", "a, 11, \u0E01, 22, \u0E02, \u2022, b", "a 11 \u0E01 22 \u0E02 \u2022 b"),
        })
        {
            foreach (var (way, mode) in new[] { ("", "lr-tb"), (" from right to left", "rl-tb") })
            {
                Stand($"{what}{way}", words + ", zz", Text(P(text, "W") + P("zz"), Para("W", $"style:writing-mode=\"{mode}\"", Scripts)));
                // Between letters of Asia and others LibreOffice leaves room on slides, which this engine does not.
                if (what.EndsWith("Asia", StringComparison.Ordinal))
                    continue;
                Stand($"{what}{way} on a slide", words, Drawing(TextBox("f", "svg:x=\"2cm\" svg:y=\"2cm\" svg:width=\"20cm\" svg:height=\"3cm\"", P(text, "W")),
                    Shape("f", "draw:stroke=\"none\" draw:fill=\"none\" fo:padding=\"0cm\"", "standard") + Para("W", $"style:writing-mode=\"{mode}\"", Scripts, null), kind: "presentation"));
            }
        }

        // The last blank of a line stands at its end, whatever its last letters are cut into.
        Stand("lines of letters from left to right in a paragraph from right to left", "aa, bb, cc", Text(P("aa " + Words("mm", 26) + "<text:bookmark text:name=\"b\"/> bb " + Words("nn", 9) + " " + Words("mm", 26) + " cc", "W"),
            Para("W", "style:writing-mode=\"rl-tb\"", "fo:font-family=\"'Times New Roman'\"")));
    }

    /// <summary>Labels of lists in paragraphs from right to left: which side their alignment means by the setting, or by the program that wrote the file.</summary>
    void LabelsFromTheRight()
    {
        const string former = "LibreOffice/7.6.4.1$Linux_X86_64 LibreOffice_project/60$Build-1";
        string Styled(string name, int start, string looks, string label) =>
            $"<text:list-style style:name=\"{name}\"><text:list-level-style-number text:level=\"1\" style:num-format=\"1\" text:start-value=\"{start}\"><style:list-level-properties {looks}>{label}</style:list-level-properties></text:list-level-style-number></text:list-style>";
        const string newer = "text:list-level-position-and-space-mode=\"label-alignment\"";
        var styles = Styled("A", 11, newer, Aligned("3cm", "-1.5cm", stop: "3cm")) + Styled("B", 22, newer + " fo:text-align=\"end\"", Aligned("3cm", "-1.5cm", stop: "3cm")) + Styled("C", 33, newer + " fo:text-align=\"center\"", Aligned("3cm", "-1.5cm", stop: "3cm"))
            + Styled("D", 44, newer, Aligned("3cm", "-1.5cm", "nothing")) + Styled("E", 55, newer, Aligned("3cm", "-1.5cm", "space")) + Styled("F", 66, "text:space-before=\"1cm\" text:min-label-width=\"2cm\"", "")
            + Styled("G", 77, "text:space-before=\"1cm\" text:min-label-width=\"2cm\" fo:text-align=\"end\"", "");
        var body = string.Concat("ABCDEFG".Select(name => Items(name.ToString(), P(new string(char.ToLowerInvariant(name), 2), "R"))));
        const string words = "11, aa, 22, bb, 33, cc, 44, dd, 55, ee, 66, ff, 77, gg";
        foreach (var (what, settings, generator) in new[]
        {
            ("that go by the page", "ListLabelAlignmentIgnoresDirection=true", LibreOffice), ("that go by the lines", "ListLabelAlignmentIgnoresDirection=false", former),
            ("of LibreOffice 7", "", former), ("of a program nobody knows", "", "Other/1.0"), ("of a file without settings", null, former),
        })
        {
            Stand("labels from right to left " + what, words, Text(body, Para("R", "style:writing-mode=\"rl-tb\"", "fo:font-family=\"'Times New Roman'\" style:font-family-complex=\"'Times New Roman'\" style:font-size-complex=\"12pt\"") + styles, settings: settings, generator: generator));
        }
    }

    /// <summary>Frames and shapes at a paragraph from right to left count their places from the right, unless the text says otherwise.</summary>
    void FramesFromTheRight()
    {
        foreach (var (what, settings) in new[] { ("", ""), (" that count from the left", "DoNotMirrorRtlDrawObjs=true") })
        {
            foreach (var kind in new[] { "own", "lone", "shape" })
            {
                (string Pos, string Rel)[] places = [("from-left", "paragraph"), ("from-left", "page"), ("from-left", "page-content"), ("from-left", "page-start-margin"), ("from-left", "page-end-margin"), ("left", "paragraph"), ("right", "page-content")];
                var styles = string.Concat(places.Select((place, i) => Shape("f" + i, $"{Bare} fo:wrap-option=\"wrap\" style:horizontal-pos=\"{place.Pos}\" style:horizontal-rel=\"{place.Rel}\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:wrap=\"run-through\" style:run-through=\"foreground\"", kind == "own" ? "Frame" : null)));
                var body = string.Concat(places.Select((place, i) =>
                {
                    var stands = $"text:anchor-type=\"paragraph\" {(place.Pos == "from-left" ? "svg:x=\"1cm\" " : "")}svg:y=\"0cm\" svg:width=\"3cm\" svg:height=\"0.9cm\" draw:z-index=\"{i}\"";
                    return P((kind == "shape" ? Custom("f" + i, stands, P("ab" + i)) : TextBox("f" + i, stands, P("ab" + i))) + "cd" + i, "R");
                }));
                Stand($"places of {kind} frames from right to left{what}", string.Join(", ", places.Select((_, i) => $"ab{i}, cd{i}")), Text(body, Para("R", "style:writing-mode=\"rl-tb\" fo:margin-left=\"1.5cm\" fo:margin-right=\"0.5cm\" fo:margin-bottom=\"1.2cm\"") + styles,
                    Shape("Frame", "style:wrap=\"run-through\""), settings: settings));
            }
        }
    }

    /// <summary>Paragraphs of slides: their labels stay beside the words, a common style tells the direction, and older files mean the left by "start".</summary>
    void DirectionsOnSlides()
    {
        const string label = "<text:list-style style:name=\"L\"><text:list-level-style-number text:level=\"1\" style:num-format=\"1\"><style:list-level-properties text:space-before=\"0.5cm\" text:min-label-width=\"1cm\"/></text:list-level-style-number></text:list-style>";
        const string looks = "draw:stroke=\"none\" draw:fill=\"none\" draw:auto-grow-height=\"false\" fo:padding=\"0cm\"";
        string[] sides = ["", "start", "end", "left", "right", "center"];
        string Side(int i) => sides[i].Length > 0 ? $"fo:text-align=\"{sides[i]}\"" : "";
        string Placed(int i) => FormattableString.Invariant($"svg:x=\"2cm\" svg:y=\"{1 + i * 1.5}cm\" svg:width=\"20cm\" svg:height=\"1.2cm\"");
        foreach (var (what, generator) in new[] { ("", LibreOffice), (" in a file of LibreOffice 7", "LibreOffice/7.6.4.1$Linux_X86_64 LibreOffice_project/60$Build-1") })
        {
            Stand("sides of paragraphs from right to left on a slide" + what, string.Join(", ", sides.Select((_, i) => $"ab{i}, {i + 1}")),
                Drawing(string.Concat(sides.Select((_, i) => TextBox("f", Placed(i), $"<text:list text:style-name=\"L\"><text:list-item text:start-value=\"{i + 1}\">{P("ab" + i, "R" + i)}</text:list-item></text:list>"))),
                    label + Shape("f", looks, "standard") + string.Concat(sides.Select((_, i) => Para("R" + i, "style:writing-mode=\"rl-tb\" " + Side(i), parent: null))), kind: "presentation", generator: generator));
        }
        foreach (var (what, common, own) in new[] { ("its common style", "style:writing-mode=\"rl-tb\"", ""), ("its own style", "", "style:writing-mode=\"rl-tb\""), ("another style than the common one", "style:writing-mode=\"rl-tb\"", "style:writing-mode=\"lr-tb\"") })
        {
            Stand("a shape that has its direction from " + what, "ab0, ab1, ab2, ab3, ab4, ab5", Drawing(string.Concat(sides.Select((_, i) => TextBox("f", Placed(i), P("ab" + i, "R" + i)))),
                Shape("f", looks, "back", own) + string.Concat(sides.Select((_, i) => Para("R" + i, Side(i), parent: null))), Shape("back", "", "standard", common), "presentation"));
        }
    }

    /// <summary>What says nothing of its direction runs as what holds it: frames and tables as their paragraph or page, cells as their table; what is drawn from the left.</summary>
    void DirectionsOfHolders()
    {
        string[] modes = ["", "page", "lr-tb", "rl-tb"], kinds = ["own", "lone", "shape", "held"];
        static string Mode(string mode) => mode.Length > 0 ? $"style:writing-mode=\"{mode}\"" : "";
        var turned = Masters(Master("Standard", "pr"));
        var layout = Layout("pr", "2cm", "2cm", height: "29.7cm").Replace("<style:page-layout-properties ", "<style:page-layout-properties style:writing-mode=\"rl-tb\" ", StringComparison.Ordinal);
        foreach (var (what, way) in new[] { ("", "lr-tb"), (" from right to left", "rl-tb") })
        {
            var looks = string.Concat(kinds.SelectMany((kind, k) => modes.Select((mode, m) => Shape($"f{k}{m}", $"{Bare} fo:wrap-option=\"wrap\" draw:auto-grow-height=\"false\" style:horizontal-pos=\"from-left\" "
                + $"style:horizontal-rel=\"paragraph\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:wrap=\"run-through\" {Mode(mode)}", kind is "own" or "held" ? "Frame" : null))));
            var body = string.Concat(kinds.SelectMany((kind, k) => modes.Select((_, m) =>
            {
                var place = $"text:anchor-type=\"paragraph\" svg:x=\"1cm\" svg:y=\"0cm\" svg:width=\"5cm\" svg:height=\"0.9cm\" draw:z-index=\"{k * 4 + m}\"";
                return P(kind is "own" or "lone" ? TextBox($"f{k}{m}", place, P($"ab{k}{m} cd{k}{m}")) : Custom($"f{k}{m}", place, P($"ab{k}{m} cd{k}{m}")), "R");
            })));
            Stand("words of frames in paragraphs" + what, string.Join(", ", kinds.SelectMany((_, k) => modes.Select((_, m) => $"ab{k}{m}, cd{k}{m}"))),
                Text(body, Para("R", $"style:writing-mode=\"{way}\" fo:margin-bottom=\"0.6cm\"") + looks, Shape("Frame", "style:wrap=\"run-through\"")));

            var tables = string.Concat(modes.Select((_, m) => Cells("t" + m, "c", $"aa{m} bb{m}", $"cc{m} dd{m}") + P("zz")));
            var columns = "<style:style style:name=\"a\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"4cm\"/></style:style><style:style style:name=\"b\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"6cm\"/></style:style>"
                + Celled("c", "");
            string Laid(string name, string more) => $"<style:style style:name=\"{name}\" style:family=\"table\"><style:table-properties style:width=\"10cm\" {more}/></style:style>";
            Stand("columns and words of tables on a page" + what, string.Join(", ", modes.Select((_, m) => $"aa{m}, bb{m}, cc{m}, dd{m}")),
                Text(tables, columns + layout + string.Concat(modes.Select((mode, m) => Laid("t" + m, "table:align=\"left\" " + Mode(mode)))), masters: way == "rl-tb" ? turned : null));
            string[] sides = ["left", "right", "center", "margins"];
            Stand("places of tables" + what, string.Join(", ", sides.Select((_, i) => $"aa{i}, bb{i}")), Text(string.Concat(sides.Select((_, i) => Cells("t" + i, "c", "aa" + i, "bb" + i) + P("zz"))),
                columns + string.Concat(sides.Select((side, i) => Laid("t" + i, $"table:align=\"{side}\" fo:margin-left=\"1cm\" fo:margin-right=\"2.5cm\" style:writing-mode=\"{way}\"")))));
        }
        const string alone = "<style:style style:name=\"a\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"4cm\"/></style:style><style:style style:name=\"b\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"6cm\"/></style:style>"
            + "<style:style style:name=\"t\" style:family=\"table\"><style:table-properties style:width=\"10cm\" table:align=\"left\"/></style:style>";
        Stand("a table runs as its cells", "aa0, bb0, cc0, dd0", Text(Cells("t", "r", "aa0 bb0", "cc0 dd0"), alone + Celled("r", "style:writing-mode=\"rl-tb\"")));
        Stand("a table in a cell runs as that does", "aa0, bb0, cc0, dd0, ee, ff", Text($"<table:table table:name=\"o\" table:style-name=\"o\"><table:table-column/><table:table-row><table:table-cell table:style-name=\"r\">{P("ee ff")}{Cells("t", "c", "aa0 bb0", "cc0 dd0")}{P("")}</table:table-cell></table:table-row></table:table>",
            alone + Celled("r", "style:writing-mode=\"rl-tb\"") + Celled("c", "") + "<style:style style:name=\"o\" style:family=\"table\"><style:table-properties style:width=\"17cm\" table:align=\"margins\"/></style:style>"));

        static string Celled(string name, string more) => $"<style:style style:name=\"{name}\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"0.1cm\" fo:border=\"none\" {more}/></style:style>";
        static string Cells(string name, string look, string first, string second) => $"<table:table table:name=\"{name}\" table:style-name=\"{name}\"><table:table-column table:style-name=\"a\"/><table:table-column table:style-name=\"b\"/><table:table-row>"
            + $"<table:table-cell table:style-name=\"{look}\">{P(first)}</table:table-cell><table:table-cell table:style-name=\"{look}\">{P(second)}</table:table-cell></table:table-row></table:table>";
    }

    /// <summary>
    /// Frames and shapes that belong to a page: on one from right to left a place counts from its right side, and what is drawn may reach beyond
    /// the edges, which a frame may only at the top. A drawn shape as narrow as its words keeps the side it stands at.
    /// </summary>
    void HeldByPages()
    {
        (string Pos, string Rel)[] places = [("from-left", "page"), ("from-left", "page-content"), ("from-left", "page-start-margin"), ("left", "page-content"), ("right", "page-content"), ("center", "page"), ("from-inside", "page"), ("inside", "page-content")];
        static string Look(string name, string pos, string rel, string? parent) => Shape(name, $"{Bare} fo:wrap-option=\"wrap\" draw:auto-grow-height=\"false\" draw:textarea-vertical-align=\"middle\" style:horizontal-pos=\"{pos}\" "
            + $"style:horizontal-rel=\"{rel}\" style:vertical-pos=\"from-top\" style:vertical-rel=\"page\" style:wrap=\"run-through\"", parent);
        foreach (var (kind, parent) in new[] { ("own", "Frame"), ("drawn", null) })
        {
            string Holding(string style, string place, string word) => kind == "own" ? TextBox(style, place, P(word)) : Custom(style, place, P(word));
            var held = string.Concat(places.Select((_, i) => Holding("f" + i, $"text:anchor-type=\"page\" text:anchor-page-number=\"1\" svg:x=\"1cm\" svg:y=\"{3 + i * 2}cm\" svg:width=\"3cm\" svg:height=\"1cm\" draw:z-index=\"{i}\"", "ab" + i)));
            foreach (var (what, setting) in new[] { ("", ""), (" that says places count from the left", "DoNotMirrorRtlDrawObjs=true") })
            {
                Stand($"{kind} frames of a page from right to left{what}", string.Join(", ", places.Select((_, i) => "ab" + i)) + ", zz", Text(held + P("zz"), string.Concat(places.Select((place, i) => Look("f" + i, place.Pos, place.Rel, parent)))
                    + Layout("pr", "2.5cm", "3.5cm", height: "29.7cm").Replace("<style:page-layout-properties ", "<style:page-layout-properties style:writing-mode=\"rl-tb\" ", StringComparison.Ordinal),
                    Shape("Frame", "style:wrap=\"run-through\""), settings: setting, masters: Masters(Master("Standard", "pr"))));
            }
            (string X, string Y)[] edges = [("19.5cm", "3cm"), ("-1cm", "6cm"), ("8cm", "-0.4cm"), ("12cm", "28.6cm")];
            Stand($"{kind} frames at the edges of their page", string.Join(", ", edges.Select((_, i) => "ab" + i)) + ", zz", Text(string.Concat(edges.Select((edge, i) =>
                Holding("f", $"text:anchor-type=\"page\" text:anchor-page-number=\"1\" svg:x=\"{edge.X}\" svg:y=\"{edge.Y}\" svg:width=\"4cm\" svg:height=\"1.5cm\" draw:z-index=\"{i}\"", "ab" + i))) + P("zz"),
                Look("f", "from-left", "page", parent), Shape("Frame", "style:wrap=\"run-through\"")));
        }

        string[] sides = ["left", "right", "center", "from-left"];
        Stand("shapes as narrow as their words keep their side", string.Join(", ", sides.Select((_, i) => $"ab{i}, cd{i}")), Text(string.Concat(sides.Select((_, i) =>
            P(Custom("f" + i, $"text:anchor-type=\"paragraph\" svg:x=\"3cm\" svg:y=\"0cm\" svg:width=\"5cm\" svg:height=\"1cm\" draw:z-index=\"{i}\"", P("ab" + i)) + (i is 0 or 3 ? Words("mm", 9) + " " : "") + "cd" + i, "R"))),
            Para("R", "fo:margin-bottom=\"1cm\"") + string.Concat(sides.Select((side, i) => Shape("f" + i, $"{Bare} style:horizontal-pos=\"{side}\" style:horizontal-rel=\"paragraph\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" style:wrap=\"run-through\"")))));
    }
}
