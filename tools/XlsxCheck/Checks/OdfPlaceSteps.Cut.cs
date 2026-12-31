namespace XlsxCheck.Checks;

/// <summary>What finds no room and is not seen: lines of cells in rows of an exact height, spaces that end a line; what is not to be printed; heads of tables within cells on each page.</summary>
public sealed partial class OdfPlaceSteps
{
    /// <summary>A table of two columns whose rows are as high as said and no higher.</summary>
    static string LowRows(string first, string cell = "", string more = "", params string[] heights)
    {
        var styles = string.Concat(heights.Select((h, i) => $"<style:style style:name=\"R{i}\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"{h}\"/></style:style>"))
            + "<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"6cm\" table:align=\"left\"/></style:style>"
            + $"<style:style style:name=\"C\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"0.1cm\" fo:border=\"0.5pt solid #000000\" {cell}/></style:style>";
        var rows = heights.Select((_, i) => $"<table:table-row table:style-name=\"R{i}\">{(i == 0 ? first : first.Contains("rows-spanned") ? "<table:covered-table-cell/>" : $"<table:table-cell table:style-name=\"C\">{P("n" + i)}</table:table-cell>")}"
            + $"<table:table-cell table:style-name=\"C\">{P("r" + i)}</table:table-cell></table:table-row>");
        return Text(P("aa") + $"<table:table table:name=\"t\" table:style-name=\"T\"><table:table-column table:number-columns-repeated=\"2\"/>{string.Concat(rows)}</table:table>" + P("zz"), styles + more);
    }

    void CutLines()
    {
        static string Cell(string inner, string more = "") => $"<table:table-cell table:style-name=\"C\"{more}>{inner}</table:table-cell>";
        var five = Many('a', 5);
        Stand("a low row holds its first line", "aa, a0, !a1, !a4, r0, zz", LowRows(Cell(five), heights: ["0.5cm"]));
        Stand("a row lower than the distances of its cells", "aa, !a0, !a4, !r0, zz", LowRows(Cell(five), heights: ["0.15cm"]));
        foreach (var align in new[] { "top", "middle", "bottom" })
            Stand($"a row of an exact height, its cells aligned to the {align}", "aa, a0, a1, !a3, !a4, r0, zz", LowRows(Cell(five), $"style:vertical-align=\"{align}\"", heights: ["1.1cm"]));
        Stand("one paragraph in a row of an exact height", "aa, b1, b7, !b19, r0, n1, zz", LowRows(Cell(P(string.Join(' ', Enumerable.Range(1, 40).Select(i => $"b{i}")))), heights: ["1.1cm", "0.8cm"]));
        Stand("a cell over two rows of an exact height", "aa, a0, a2, !a4, r0, r1, zz", LowRows(Cell(five, " table:number-rows-spanned=\"2\""), heights: ["0.8cm", "0.9cm"]));
        Stand("a cell over a low and a higher row", "aa, a0, a4, r0, r1, zz", LowRows(Cell(five, " table:number-rows-spanned=\"2\""), heights: ["0.6cm", "2.4cm"]));
        Stand("a table in a row of an exact height", "aa, a0, a1, !a3, r0, zz",
            LowRows(Cell(Column([.. Enumerable.Range(0, 5).Select(k => Many('a', 1, from: k))]).Replace("\"R\"", "\"In\"").Replace("\"t\" table:style-name=\"T\"", "\"i\"") + P("bb")), more: "<style:style style:name=\"In\" style:family=\"table-row\"/>", heights: ["1.1cm"]));
    }

    /// <summary>Spaces at the end of lines: which of them count where the line is centered or right aligned.</summary>
    void SpacesAtLineEnds()
    {
        var styles = Para("End", "fo:text-align=\"end\"") + Para("Middle", "fo:text-align=\"center\"") + Para("Spread", "fo:text-align=\"justify\" fo:text-align-last=\"justify\"") + Span("U", "style:text-underline-style=\"solid\"");
        static string Spaces(int count, string before = "", string? style = null) => before + "<text:s text:c=\"" + count + "\"/>" is var text && style != null ? S(text, style) : before + "<text:s text:c=\"" + count + "\"/>";
        var body = string.Concat(new[] { "End", "Middle" }.SelectMany((style, i) => new[] { P("a" + i + Spaces(5), style), P("b" + i + Spaces(300), style), P("c" + i + Spaces(300, style: "U"), style), P("d" + i + Spaces(5) + Break + "e" + i, style),
            P("f" + i + Spaces(300) + Break + "g" + i, style), P(Words("mmmm", 13) + " h" + i + Spaces(3, style: "U") + "mmmmmm i" + i, style), P(Words("mmmm", 13) + " j" + i + Spaces(300) + "mmmmmm k" + i, style) }));
        const string words = "a0, b0, c0, d0, e0, f0, g0, h0, i0, j0, k0, a1, b1, c1, d1, e1, f1, g1, h1, i1, j1, k1";
        Stand("spaces that end lines", words, Text(body, styles, settings: null));
        Stand("spaces that end lines and hang as Word's do", words, Text(body, styles, settings: "MsWordCompTrailingBlanks=true"));
        Stand("spaces that end spread lines", "a0, b0, c0, d0, e0, f0", Text(P("a0 b0" + Spaces(5) + Break + "c0 d0" + Spaces(300) + Break + "e0 f0" + Spaces(7), "Spread"), styles));
    }

    /// <summary>What a file says is not to be printed is not on the pages; the room it takes stays.</summary>
    void NotPrinted()
    {
        const string around = "style:wrap=\"none\" " + AtParagraph;
        static string Frames(string style) => P(High(40, "fra", style: style) + "bb") + P("cc" + TextBox("line", "text:anchor-type=\"as-char\" svg:width=\"2cm\" svg:height=\"30pt\"", P("frb")) + "dd");
        var styles = Shape("no", "style:print-content=\"false\" " + around, "Frame") + Shape("yes", "style:print-content=\"true\" " + around, "Frame") + Shape("line", "style:print-content=\"false\" style:vertical-pos=\"top\" style:vertical-rel=\"baseline\" " + Bare, "Frame");
        Stand("a frame that is not to be printed", "aa, bb, cc, dd, !fra, !frb", Text(P("aa") + Frames("no"), styles, Shape("Frame", "")));
        Stand("a frame that is to be printed", "aa, bb, cc, dd, fra, !frb", Text(P("aa") + Frames("yes"), styles, Shape("Frame", "")));
        static string Forms(string printable) => "<office:forms xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\"><form:form form:name=\"f\"><form:fixed-text xml:id=\"c1\" form:id=\"c1\" form:control-implementation=\"ooo:com.sun.star.form.component.FixedText\" form:label=\"lab\""
            + $"{printable}/></form:form></office:forms>";
        foreach (var (what, printable, words) in new[] { ("a control that is not to be printed", " form:printable=\"false\"", "aa, bb, !lab"), ("a control that is to be printed", "", "aa, bb, lab") })
            Stand(what, words, Text(Forms(printable) + P("aa") + P("<draw:control text:anchor-type=\"paragraph\" draw:z-index=\"0\" draw:style-name=\"ctl\" svg:width=\"3cm\" svg:height=\"0.8cm\" svg:x=\"5cm\" svg:y=\"1cm\" draw:control=\"c1\"/>bb"), Shape("ctl", "style:wrap=\"run-through\" " + AtParagraph)));
    }

    /// <summary>The heads of a table in a cell stand on each page it goes on to, whether those of the table around it do or not.</summary>
    void HeadsWithin()
    {
        static string Inner(int heads, int rows) => Column([.. Enumerable.Range(0, heads).Select(k => Many('h', 1, from: k)), .. Enumerable.Range(0, rows).Select(k => Many('a', 1, from: k))], heads).Replace(" table:style-name=\"R\"", "").Replace("\"t\" table:style-name=\"T\"", "\"i\"");
        Stand("the head of a table in a cell", "x2, h0, a0, a11, 2:h0, 2:a12, 2:a19, 2:zz", OnLowPages(Many('x', 3) + Column([Inner(1, 20)]) + P("zz")));
        Stand("two heads of a table in a cell", "x2, h0, h1, a0, 2:h0, 2:h1, 2:a11, 3:h0, 3:h1, 3:a25, 3:a29", OnLowPages(Many('x', 3) + Column([Inner(2, 30)]) + P("zz")));
        Stand("the heads of a table and of one within it", "x2, k0, h0, a0, 2:k0, 2:h0, 2:a11", OnLowPages(Many('x', 3) + Column([Many('k', 1), Inner(1, 20)], 1) + P("zz")));
        Stand("a table in a cell that begins with its head at the end of a page", "x13, h0, a0, 2:h0, 2:a1", OnLowPages(Many('x', 14) + Column([Inner(1, 6)]) + P("zz")));
        Stand("a table in a cell below lines of the cell", "x2, a0, a4, h0, 2:h0", OnLowPages(Many('x', 3) + Column([Many('b', 5) + Inner(1, 20) + Many('c', 2)]) + P("zz")).Replace(">b", ">a"));
    }
}
