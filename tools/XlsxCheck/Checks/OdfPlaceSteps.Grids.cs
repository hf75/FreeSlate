namespace XlsxCheck.Checks;

public sealed partial class OdfPlaceSteps
{
    /// <summary>A text whose pages have a text grid: lines of 20 pt and 10 pt for ruby above each, 24 of them at most, unless said otherwise.</summary>
    static string OnGrid(string file, string grid = "style:layout-grid-base-height=\"20pt\" style:layout-grid-ruby-height=\"10pt\" style:layout-grid-lines=\"24\"") =>
        file.Replace("<style:page-layout-properties ", $"<style:page-layout-properties style:writing-mode=\"lr-tb\" style:layout-grid-mode=\"line\" style:layout-grid-print=\"false\" style:layout-grid-display=\"false\" {grid} ");

    /// <summary>Lines, frames, objects and tables on pages with a text grid, and how much text such a page takes.</summary>
    void TextGrids()
    {
        var looks = Para("Big", "", "fo:font-size=\"24pt\"") + Para("Huge", "", "fo:font-size=\"48pt\"") + Para("Wide", "fo:line-height=\"150%\"") + Para("Close", "fo:line-height=\"80%\"") + Para("Exact", "fo:line-height=\"25pt\"")
            + Para("Least", "style:line-height-at-least=\"45pt\"") + Para("Nothing", "style:line-height-at-least=\"0cm\"") + Para("Off", "style:snap-to-layout-grid=\"false\"") + Para("Apart", "fo:margin-top=\"5pt\" fo:margin-bottom=\"8pt\"")
            + Para("New", "fo:margin-top=\"5pt\" fo:break-before=\"page\"") + Span("T", "fo:font-size=\"24pt\"");
        static string Filled(string first, string last, string style) => P($"{first} {Words("mm", 34)} {last}", style);
        foreach (var style in new[] { "Big", "Huge", "Wide", "Close", "Exact", "Least", "Nothing", "Off", "Apart" })
        {
            var body = P("aa") + Filled("bb", "cc", style) + P("dd", style) + P("ee");
            Stand($"lines on a text grid, {style.ToLowerInvariant()}", "aa, bb, cc, dd, ee", OnGrid(Text(body, looks)));
            Stand($"with the room for ruby below, {style.ToLowerInvariant()}", "aa, bb, cc, dd, ee",
                OnGrid(Text(body, looks), "style:layout-grid-base-height=\"20pt\" style:layout-grid-ruby-height=\"10pt\" style:layout-grid-lines=\"24\" style:layout-grid-ruby-below=\"true\""));
        }
        Stand("letters of two sizes in a line of a text grid", "aa, bb, cc, dd", OnGrid(Text(P("aa " + S("bb", "T") + " cc") + P("dd"), looks)));
        Stand("the distance above what begins a page with a text grid", "aa, 2:bb, 2:cc", OnGrid(Text(P("aa") + P("bb", "New") + P("cc"), looks)));
        var many = string.Concat(Enumerable.Range(0, 25).Select(n => P("a" + n)));
        const string few = "style:layout-grid-base-height=\"20pt\" style:layout-grid-ruby-height=\"10pt\" style:layout-grid-lines=\"10\"";
        Stand("a page has no more lines than its text grid", "a0, a9, 2:a10, 3:a20, 3:a24", OnGrid(Text(many), few));
        Stand("nor below notes, where it begins at the top", "a0, a9, 2:a10, 2:a19", OnGrid(Text(many.Replace("a3<", "a3" + Note("footnote", "1", P("nn")) + "<")), few));
        Stand("but in texts that go by Word", "a0, a10, a20, a23, 2:a24", OnGrid(Text(many, settings: "MsWordCompGridMetrics=true"), few));
        Stand("between a header and a footer", "head, a0, a9, foot, 2:a10", OnGrid(Text(many, master: $"<style:header>{P("head")}</style:header><style:footer>{P("foot")}</style:footer>", areas: Areas), few));
        Stand("a text grid that says no heights", "a0, a9, a19, 2:a20", OnGrid(Text(many), "style:layout-grid-lines=\"20\""));

        static string Frame(string width) => $"<draw:frame draw:style-name=\"fr\" text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"4pt\" svg:width=\"{width}\" svg:height=\"40pt\"><draw:text-box>{P("ff")}</draw:text-box></draw:frame>";
        foreach (var (what, width, wrap) in new[] { ("beside a frame", "5cm", "right"), ("below a frame", "17cm", "none") })
        {
            Stand($"lines of a text grid {what}", "ff, aa, bb, cc", OnGrid(Text(P(Frame(width) + "aa") + P("bb") + P("cc"),
                Shape("fr", $"style:wrap=\"{wrap}\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"paragraph\" style:vertical-pos=\"from-top\" style:vertical-rel=\"paragraph\" fo:padding=\"0cm\" fo:border=\"none\"", "Frame"), Shape("Frame", ""))));
        }
        static string Object(string height) => $"<draw:frame draw:style-name=\"ob\" text:anchor-type=\"as-char\" svg:width=\"1cm\" svg:height=\"{height}\">{Dot}</draw:frame>";
        Stand("objects in lines of a text grid", "aa, bb, cc, dd", OnGrid(Text(P("aa " + Object("16pt") + " bb") + P(Object("45pt") + " cc") + P("dd"), Shape("ob", "style:vertical-pos=\"top\" style:vertical-rel=\"baseline\"", "Graphics"), Shape("Graphics", ""))));

        static string Table(int rows, string style) => "<table:table table:name=\"t\" table:style-name=\"Ta\"><table:table-column table:number-columns-repeated=\"2\"/>"
            + string.Concat(Enumerable.Range(0, rows).Select(n => $"<table:table-row><table:table-cell table:style-name=\"Ce\">{P("c" + n, style)}</table:table-cell><table:table-cell table:style-name=\"Ce\">{P("d" + n) + P("e" + n)}</table:table-cell></table:table-row>")) + "</table:table>";
        var cells = "<style:style style:name=\"Ta\" style:family=\"table\"><style:table-properties style:width=\"17cm\" table:align=\"margins\"/></style:style>"
            + "<style:style style:name=\"Ce\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"4pt\" fo:border=\"1pt solid #000000\"/></style:style>";
        foreach (var (what, settings) in new[] { ("", ""), (" with lines as high as their letters", "AdjustTableLineHeightsToGridHeight=false") })
        {
            Stand("a table on a text grid" + what, "aa, c0, d0, e0, c1, e1, bb", OnGrid(Text(P("aa") + Table(2, "Big") + P("bb"), looks + cells, settings: settings)));
            Stand("a table over pages with a text grid" + what, "aa, c0, e0, c3, 2:c13, 2:e13, 2:bb", OnGrid(Text(P("aa") + Table(14, "Standard") + P("bb"), looks + cells, settings: settings)));
        }
    }
}
