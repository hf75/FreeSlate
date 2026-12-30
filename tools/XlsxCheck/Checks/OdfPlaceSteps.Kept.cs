using FreeSlate;

namespace XlsxCheck.Checks;

/// <summary>
/// What stays together where a page ends in <see cref="OdfPlaceSteps"/>: tables, rows, and the lines within them; and where frames stand that
/// count from their paragraph, how lists of the first programs go on, and tables within tables whose lines are thick.
/// </summary>
public sealed partial class OdfPlaceSteps
{
    /// <summary>Paragraphs of a word a line, numbered on: <paramref name="count"/> lines, <paramref name="each"/> of them in every paragraph.</summary>
    static string Many(char name, int count, int each = 1, string style = "Standard", int from = 0) =>
        string.Concat(Enumerable.Range(0, count / each).Select(p => P(string.Join(Break, Enumerable.Range(from + p * each, each).Select(i => $"{name}{i}")), style)));

    /// <summary>A table of one column: what each of its rows holds, the first <paramref name="heads"/> of them its head.</summary>
    static string Column(IEnumerable<string> rows, int heads = 0)
    {
        var all = rows.Select(r => $"<table:table-row table:style-name=\"R\"><table:table-cell>{r}</table:table-cell></table:table-row>").ToList();
        return "<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column/>" + (heads > 0 ? $"<table:table-header-rows>{string.Concat(all.Take(heads))}</table:table-header-rows>" : "")
            + string.Concat(all.Skip(heads)) + "</table:table>";
    }

    /// <summary>A text on pages of 16 lines whose table and rows say what is given.</summary>
    static string OnLowPages(string body, string table = "", string row = "", string settings = "", string automatic = "") =>
        Text(body, $"<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"17cm\" table:align=\"margins\" {table}/></style:style><style:style style:name=\"R\" style:family=\"table-row\">"
            + $"<style:table-row-properties {row}/></style:style>{Para("Kept", "fo:keep-with-next=\"always\"")}{Para("Whole", "fo:keep-together=\"always\"")}{Para("Two", "fo:orphans=\"2\" fo:widows=\"2\"")}{automatic}{Layout("low", "2cm", "2cm")}",
            masters: Masters(Master("Standard", "low")), settings: settings);

    /// <summary>Tables that may not break or keep with what follows, and rows that may not split.</summary>
    void WholeTables()
    {
        const string whole = "style:may-break-between-rows=\"false\"", kept = "fo:keep-with-next=\"always\"", one = "fo:keep-together=\"always\"";
        string[] four = [Many('a', 4), Many('b', 4), Many('c', 4), Many('d', 6)];
        Stand("a table that may break", "x4, a0, c2, 2:c3, 2:d5, 2:zz", OnLowPages(Many('x', 5) + Column(four) + P("zz")));
        Stand("a table that may not", "x4, 2:a0, 2:d3, 3:d4, 3:zz", OnLowPages(Many('x', 5) + Column(four) + P("zz"), whole));
        Stand("a table that may not and fits the next page", "x4, 2:a0, 2:c3, 2:zz", OnLowPages(Many('x', 5) + Column(four[..3]) + P("zz"), whole));
        Stand("a table that may not, a paragraph kept with it", "x4, 2:xx, 2:a0, 2:c3, 2:zz", OnLowPages(Many('x', 5) + P("xx", "Kept") + Column(four[..3]) + P("zz"), whole));
        Stand("a table that may break, a paragraph kept with it", "x4, xx, a0, c1, 2:c2, 2:zz", OnLowPages(Many('x', 5) + P("xx", "Kept") + Column(four[..3]) + P("zz")));
        foreach (var above in new[] { 4, 5 })
        {
            Stand($"a table kept with the next paragraph, {above} lines above", above == 4 ? "x3, 2:a0, 2:c3, 2:zz" : "x4, a0, c2, 2:c3, 2:zz", OnLowPages(Many('x', above) + Column(four[..3]) + P("zz"), kept));
            Stand($"a table kept with the next paragraph that may not break, {above} lines above", "x3, 2:a0, 2:c3, 2:zz", OnLowPages(Many('x', above) + Column(four[..3]) + P("zz"), kept + " " + whole));
        }

        Stand("a row higher than a page that may not split", "x4, 2:a0, 2:a15, 3:a16, 3:zz", OnLowPages(Many('x', 5) + Column([Many('a', 30)]) + P("zz"), row: one));
        Stand("such a row below a head", "x4, 2:h0, 2:a0, 2:a14, 3:h0, 3:a15, 4:zz", OnLowPages(Many('x', 5) + Column([Many('h', 1), Many('a', 30)], 1) + P("zz"), row: one));
        Stand("such a row below another", "x4, b1, 2:a0, 2:a15, 3:a16, 3:zz", OnLowPages(Many('x', 5) + Column([Many('b', 2), Many('a', 30)]) + P("zz"), row: one));
        // Where a row higher than a page begins: only what ends behind the first paragraph that does not fit there decides.
        foreach (var (each, above, words) in new[] { (1, 1, "x0, a0, a14, 2:a15"), (1, 2, "x1, 2:a0, 2:a15, 3:a16"), (3, 4, "x3, a0, a11, 2:a12"), (3, 5, "x4, 2:a0"),
            (6, 10, "x9, a0, a5, 2:a6"), (6, 11, "x10, 2:a0, 2:a15") })
            Stand($"such a row of paragraphs of {each} lines, {above} lines above", words, OnLowPages(Many('x', above) + Column([Many('a', 36, each)]) + P("zz"), row: one));
        Stand("such a row of a table that moved on", "x14, 2:b0, 2:b1, 2:a0, 2:a13, 3:a14", OnLowPages(Many('x', 15) + Column([Many('b', 2), Many('a', 30)]) + P("zz"), row: one));
        // A table within such a row counts as one piece there, whatever rows it has; its own rows are divided where they are higher than a page.
        static string Inner(params string[] rows) => Column(rows).Replace(" table:style-name=\"R\"", "").Replace("\"t\"", "\"i\"");
        string[] lines = [.. Enumerable.Range(0, 30).Select(k => Many('a', 1, from: k))];
        foreach (var (what, words, row) in new[] { ("a table of 18 rows", "x2, a0, a12, 2:a13, 2:a17", Inner(lines[..18])), ("a table of rows of 5 lines", "x2, a0, a12, 2:a13, 2:a28, 3:a29", Inner([.. Enumerable.Range(0, 6).Select(k => Many('a', 5, from: 5 * k))])),
            ("a table between lines", "x2, a0, a12, 2:a13, 2:a21", Many('a', 4) + Inner(lines[4..18]) + Many('a', 4, from: 18)), ("a table above lines", "x2, 2:a0, 2:a15, 3:a16", Inner(lines[..14]) + Many('a', 4, from: 14)),
            ("a table of a row that may not split", "x2, a0, a12, 2:a13, 2:a17", Column([Many('a', 18)]).Replace("\"t\"", "\"i\"")) })
            Stand("a row that may not split with " + what, words, OnLowPages(Many('x', 3) + Column([row]) + P("zz"), row: one));
        Stand("a paragraph kept with a table of one row that is kept with the next", "x4, xx, a0, a9, 2:a10, 2:zz",
            OnLowPages(Many('x', 5) + P("xx", "Kept") + Column([Many('a', 14)]) + P("zz"), kept));
        foreach (var keep in new[] { "true", "false" })
            Stand("rows whose paragraphs keep with the next, as in Word: " + keep, keep == "true" ? "x7, 2:a0, 2:b0, 2:c3, 2:zz" : "x7, a0, b0, b3, 2:c0, 2:zz",
                OnLowPages(Many('x', 8) + Column([Many('a', 4, style: "Kept"), Many('b', 4, style: "Kept"), Many('c', 4)]) + P("zz"), settings: "TableRowKeep=" + keep));

        // A table's distance from the one above it falls away where it begins a page.
        static string Apart(string text) => text.Replace("table:align=\"margins\"", "table:align=\"margins\" fo:margin-top=\"0.6cm\" fo:margin-bottom=\"0.4cm\"");
        foreach (var above in new[] { 4, 9 })
            Stand($"two tables with a distance, {above} lines above", above == 4 ? "x3, a0, a5, b0, zz" : "x8, a0, a5, 2:b0, 2:zz", Apart(OnLowPages(Many('x', above) + Column([Many('a', 6)]) + Column([P("b0")]).Replace("\"t\"", "\"u\"") + P("zz"))));
    }

    /// <summary>Which lines of a row stay on a page where it is cut: where rows may split, nothing keeps lines or paragraphs together.</summary>
    void CutRows()
    {
        Stand("a paragraph's last line alone behind a row's cut", "x12, a0, a2, 2:a3, 2:zz", OnLowPages(Many('x', 13) + Column([Many('a', 4, 4, "Two")]) + P("zz")));
        Stand("a paragraph's first line alone before a row's cut", "x14, a0, 2:a1, 2:zz", OnLowPages(Many('x', 15) + Column([Many('a', 3, 3, "Two")]) + P("zz")));
        foreach (var style in new[] { "Two", "Kept", "Whole" })
            Stand("lines of a row over a cut, " + style, "a0, a15, 2:a16, 2:a28, 2:zz", OnLowPages(Column([Many('a', 14, style: "Two") + Many('a', 3, 3, style, 14) + Many('a', 12, 3, "Two", 17)]) + P("zz")));
        Stand("lines of a row that may not split and is higher than a page", "a0, a14, 2:a15, 2:a28, 2:zz", OnLowPages(Column([Many('a', 14, style: "Two") + Many('a', 3, 3, "Two", 14) + Many('a', 12, 3, "Two", 17)]) + P("zz"), row: "fo:keep-together=\"always\""));
        Stand("a paragraph's first line may stand alone in such a row", "a0, a15, 2:a16, 2:a29, 2:zz", OnLowPages(Column([Many('a', 15, style: "Two") + Many('a', 15, 3, "Two", 15)]) + P("zz"), row: "fo:keep-together=\"always\""));
    }

    /// <summary>What frames at a paragraph count from: its distances, those of the paragraph before, its letters.</summary>
    void FramesAtParagraphs()
    {
        static string Frame(string style, string at, string text) => TextBox(style, $"text:anchor-type=\"paragraph\" svg:x=\"{at}\" svg:y=\"{(style == "low" ? "0.3cm" : "0cm")}\" svg:width=\"2cm\" svg:height=\"0.6cm\"", P(text));
        static string Looks(string name, string place, string from) =>
            Shape(name, $"fo:margin=\"0cm\" {Bare} style:wrap=\"run-through\" style:run-through=\"foreground\" style:vertical-pos=\"{place}\" style:vertical-rel=\"{from}\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\"", "Frame");
        var looks = Looks("whole", "top", "paragraph") + Looks("words", "top", "paragraph-content") + Looks("low", "from-top", "paragraph");
        foreach (var (what, settings) in new[] { ("", ""), (", the wider distance alone", "AddParaTableSpacing=false AddParaSpacingToTableCells=false"), (", the former way", "UseFormerObjectPositioning=true"),
            (", the former way and the wider distance alone", "UseFormerObjectPositioning=true AddParaTableSpacing=false AddParaSpacingToTableCells=false") })
        {
            foreach (var (below, above) in new[] { ("0.5", "0.3"), ("0.3", "0.5") })
            {
                static string Pair(char last) => P("a" + last, "A") + P(Frame("whole", "5cm", "e" + last) + Frame("words", "8cm", "f" + last) + Frame("low", "11cm", "g" + last) + "b" + last, "B");
                Stand($"frames at a paragraph with {above} cm above behind one with {below} cm below" + what, "a0, b0, e0, f0, g0, cc, a1, b1, e1, f1, g1, dd",
                    Text(Pair('0') + P("cc") + $"<table:table table:name=\"t\"><table:table-column/><table:table-row><table:table-cell>{Pair('1')}</table:table-cell></table:table-row></table:table>" + P("dd"),
                        looks + Para("A", $"fo:margin-bottom=\"{below}cm\"") + Para("B", $"fo:margin-top=\"{above}cm\""), "<style:style style:name=\"Frame\" style:family=\"graphic\"/>", settings: settings));
            }
        }
    }

    /// <summary>Lists of a style that go on behind another list: in the files of the first programs they do, in others not.</summary>
    void FormerPrograms()
    {
        var lists = ListStyle("L", Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("1cm", "-1cm")))
            + ListStyle("M", Level(1, "text:list-level-position-and-space-mode=\"label-alignment\"", Aligned("1cm", "-1cm"), ")"));
        var body = Items("L", P("aa"), P("bb")) + Items("M", P("cc")) + Items("L", P("dd", "Next")).Replace("<text:list ", "<text:list text:continue-numbering=\"true\" ") + Items("L", P("ee"));
        lists += Para("Next", "fo:break-before=\"page\"");
        foreach (var program in new[] { LibreOffice, "OpenOffice.org/3.0$Win32 OpenOffice.org_project/300m9$Build-9358", "StarOffice/8$Win32 OpenOffice.org_project/680m9$Build-9238", "OpenOffice.org/2.0$Linux OpenOffice.org_project/680m5$Build-9000" })
            Stand("a list that goes on behind another, by " + program.Split('$')[0], program.Contains("680m", StringComparison.Ordinal) ? "1., 2., 1), 2:3., 2:dd, 2:1., 2:ee" : "1., 2., 1), 2:1., 2:dd, 2:ee", Text(body, lists, generator: program));
    }

    /// <summary>Tables that fill a cell of another table, with thick lines at their edges.</summary>
    void Nested()
    {
        static string Cell(string text, string style) => $"<table:table-cell table:style-name=\"{style}\">{(text.StartsWith('<') ? text : P(text))}</table:table-cell>";
        static string Row(params string[] cells) => $"<table:table-row>{string.Concat(cells)}</table:table-row>";
        static string Wide(string name, string width) => $"<style:style style:name=\"{name}\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"{width}\"/></style:style>";
        static string Style(string name, params string[] sides) =>
            $"<style:style style:name=\"{name}\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"0.05cm\" {string.Join(' ', new[] { "left", "right", "top", "bottom" }.Select(s => $"fo:border-{s}=\"{(sides.Contains(s) ? "5pt solid #888888" : "none")}\""))}/></style:style>";
        static string Columns(params string[] names) => string.Concat(names.Select(n => $"<table:table-column table:style-name=\"{n}\"/>"));
        const string covered = "<table:covered-table-cell/>";
        foreach (var model in new[] { "collapsing", "separating" })
        {
            foreach (var sides in new[] { "left", "top", "left top", "right bottom" })
            {
                string Of(string name, params string[] at) => Style(name, sides.Split(' ').Intersect(at).ToArray());
                var inner = $"<table:table table:name=\"i\" table:style-name=\"T\" table:is-sub-table=\"true\">{Columns("c1", "c2")}{Row(Cell("aa", "A"), Cell("bb", "B"))}{Row(Cell("cc", "C"), Cell("dd", "D"))}</table:table>";
                var outer = $"<table:table table:name=\"o\" table:style-name=\"T\">{Columns("c1", "c2", "c3", "c6")}{Row(Cell("ee", "N"), Cell("ff", "N"), Cell("gg", "N"), Cell("hh", "N"))}"
                    + Row(Cell(inner, "N").Replace("<table:table-cell table:style-name=\"N\"><table", "<table:table-cell table:style-name=\"N\" table:number-columns-spanned=\"2\"><table"), covered, Cell("ii", "N"), Cell("jj", "N")) + Row(Cell("kk", "N"), Cell("ll", "N"), Cell("mm", "N"), Cell("nn", "N")) + "</table:table>";
                Stand($"a table within a cell, thick lines {sides}, {model}", "aa, bb, cc, dd, ee, kk, zz", Text(outer + P("zz"),
                    $"<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"12cm\" table:align=\"left\" table:border-model=\"{model}\"/></style:style>" + Wide("c1", "1cm") + Wide("c2", "2cm") + Wide("c3", "3cm") + Wide("c6", "6cm")
                    + Style("N") + Of("A", "left", "top") + Of("B", "right", "top") + Of("C", "left", "bottom") + Of("D", "right", "bottom")));
            }
        }
    }
}
