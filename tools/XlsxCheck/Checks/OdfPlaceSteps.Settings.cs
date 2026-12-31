namespace XlsxCheck.Checks;

/// <summary>
/// What single settings of a text change in <see cref="OdfPlaceSteps"/>: how high the empty paragraph behind a table within a cell is, what follows labels
/// that show nothing, labels longer than their line, breaks of columns in texts without any; and columns whose widths make more than their table's.
/// </summary>
public sealed partial class OdfPlaceSteps
{
    const string InCells = "<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"10cm\" table:align=\"left\"/></style:style>"
        + "<style:style style:name=\"N\" style:family=\"table\"><style:table-properties style:width=\"5cm\" table:align=\"left\"/></style:style>"
        + "<style:style style:name=\"Tc\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"10cm\"/></style:style>"
        + "<style:style style:name=\"Nc\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"5cm\"/></style:style>"
        + "<style:style style:name=\"C\" style:family=\"table-cell\"><style:table-cell-properties fo:padding=\"0.1cm\" fo:border=\"0.5pt solid #000000\"/></style:style>";

    /// <summary>The empty paragraph a cell ends with behind a table within it: without any height where the text came from Word or says no settings.</summary>
    void EndsOfCells()
    {
        var number = 0;
        string Table(string name, params string[] cells) => $"<table:table table:name=\"{name}{number++}\" table:style-name=\"{name}\"><table:table-column table:style-name=\"{name}c\"/>"
            + string.Concat(cells.Select(c => $"<table:table-row><table:table-cell table:style-name=\"C\" office:value-type=\"string\">{c}</table:table-cell></table:table-row>")) + "</table:table>";
        string Nested(string word) => Table("N", P(word));
        var body = Table("T", P("aa") + Nested("n1") + P(""), P("r1"), Nested("n2") + P(""), P("r2"), Nested("n3") + P("") + P(""), P("r3"), Nested("n4") + P("") + Nested("n5") + P("xx"), P("r4"), Nested("n6") + P("", "Large"), P("r5"), P("bb") + P(""), P("r6"),
            Nested("n7") + P("", "Below"), P("r7"), Nested("n8") + P("<text:bookmark text:name=\"b\"/>"), P("r8")) + P("zz");
        foreach (var (what, settings) in new[] { ("a text that came from Word", "CollapseEmptyCellPara=true"), ("any other", "CollapseEmptyCellPara=false"), ("a text that says no settings", null) })
            Stand("empty ends of cells in " + what, "r1, r2, r3, r4, r5, r6, r7, r8, zz", Text(body, InCells + Para("Large", "fo:margin-top=\"0.5cm\"", "fo:font-size=\"30pt\"") + Para("Below", "fo:margin-bottom=\"1cm\""), settings: settings));
    }

    /// <summary>Labels that show nothing: what follows them counts in texts that came from Word only; and labels longer than their line, which go on in the next one or do not.</summary>
    void LabelsAndTheirRoom()
    {
        const string placed = "text:list-level-position-and-space-mode=\"label-alignment\"";
        static string Numbered(string format, string before, string after, string label) => $"<text:list-level-style-number text:level=\"1\" style:num-format=\"{format}\" style:num-prefix=\"{before}\" style:num-suffix=\"{after}\">"
            + $"<style:list-level-properties {placed}>{label}</style:list-level-properties></text:list-level-style-number>";
        foreach (var follows in new[] { "true", "false" })
            Stand($"labels that show nothing, with what follows them: {follows}", "aa, bb, cc, dd, ee, zz", Text(Items("L1", P("aa", "One")) + Items("L2", P("bb", "One")) + Items("L3", P("cc", "One")) + Items("L4", P("dd", "One")) + Items("L5", P("ee", "One")) + P("zz"),
                Para("One", "") + ListStyle("L1", Numbered("", "", "", Aligned("2cm", "-1cm", "listtab", "2cm"))) + ListStyle("L2", Numbered("", "", "", Aligned("2cm", "-1cm", "space", ""))) + ListStyle("L3", Numbered("", "", "", Aligned("2cm", "-1cm", "nothing", "")))
                + ListStyle("L4", Numbered("", "", "", Aligned("2cm", "1cm", "listtab", "5cm"))) + ListStyle("L5", Numbered("", "xx", "", Aligned("2cm", "-1cm", "listtab", "2cm"))), settings: "NoNumberingShowFollowBy=" + follows));

        foreach (var whole in new[] { "true", "false" })
        {
            Stand($"labels longer than their line, kept whole: {whole}", "Part, uu, Sect, aaa, xx, yy, zz", Text(
                Items("L1", P("uu uuu uuu")) + Items("L2", P("vv vvv vvv")) + Items("L3", P("ww www www")) + P("xx") + Items("L4", P("yy")) + P("zz"),
                ListStyle("L1", Numbered("1", "Part one two three four ", ".", Aligned("14cm", "0cm", "listtab", "15cm"))) + ListStyle("L2", Numbered("1", "Sect one two three four ", ".", Aligned("14cm", "-0.5cm", "space", "")))
                + ListStyle("L3", Numbered("1", "aaa bbb ccc ddd ", " eee fff ggg ", Aligned("12cm", "1cm", "nothing", ""))) + ListStyle("L4", Numbered("1", "Short ", ".", Aligned("2cm", "-1cm", "listtab", "2cm"))), settings: "UnbreakableNumberings=" + whole));
        }
    }

    /// <summary>A break of columns in a text without any: passed over, but where the text came from Word one before a paragraph begins a page.</summary>
    void BreaksWithoutColumns()
    {
        foreach (var pages in new[] { "true", "false" })
            Stand($"a break of columns where there are none, as one of pages: {pages}", pages == "true" ? "aa, 2:bb, 2:cc, 2:dd" : "aa, bb, cc, dd", Text(P("aa") + P("bb", "Column") + P("cc", "Behind") + P("dd"),
                Para("Column", "fo:break-before=\"column\"") + Para("Behind", "fo:break-after=\"column\""), settings: "TreatSingleColumnBreakAsPageBreak=" + pages));
    }

    /// <summary>Columns whose widths make more than the table's: shared out anew, so that narrow ones get wider; those that make less all get wider alike.</summary>
    void ColumnsTooWide()
    {
        foreach (var (what, align) in new[] { ("at the left", "left"), ("in the middle", "center"), ("from margin to margin", "margins") })
        {
            foreach (var (less, width) in new[] { ("just as wide", "16cm"), ("a hair less", "15.999cm"), ("less", "15cm"), ("more", "16.8cm") })
            {
                double[] columns = [0.8, 1.1, 2, 3.1, 9];
                Stand($"columns of 16 cm in a table {what}: {less}", string.Join(", ", columns.Select((_, i) => "co" + i)), Text(
                    $"<table:table table:name=\"t\" table:style-name=\"T\">{string.Concat(columns.Select((_, i) => $"<table:table-column table:style-name=\"T{i}\"/>"))}<table:table-row>"
                    + string.Concat(columns.Select((_, i) => $"<table:table-cell>{P("co" + i)}</table:table-cell>")) + "</table:table-row></table:table>" + P("zz"),
                    $"<style:style style:name=\"T\" style:family=\"table\"><style:table-properties style:width=\"{width}\" table:align=\"{align}\"/></style:style>"
                    + string.Concat(columns.Select((c, i) => FormattableString.Invariant($"<style:style style:name=\"T{i}\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"{c}cm\"/></style:style>")))));
            }
        }
    }
}
