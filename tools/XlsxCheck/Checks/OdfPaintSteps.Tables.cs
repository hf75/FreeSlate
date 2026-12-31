using System.Text;

namespace XlsxCheck.Checks;

/// <summary>The lines with which tables of texts begin and end on each page, which of two lines shows where cells meet, what cells cut off, and lines under spaces that end a line.</summary>
public sealed partial class OdfPaintSteps
{
    const string OnPages = "f:page-width=\"10cm\" f:page-height=\"8cm\" f:margin=\"1cm\"", Downwards = "50,0 50,79.9";
    const string Red = "1.5mm solid #ff0000", Blue = "1.5mm solid #0000ff", Green = "1.5mm solid #00cc00", Pink = "1.5mm solid #ff00ff";

    readonly Dictionary<string, string> printed = Printed.Split('\n').Select(l => l.TrimEnd('\r').Split(" = ")).ToDictionary(l => l[0], l => l[^1]);

    /// <summary>The colors LibreOffice prints on ways over the pages of a text.</summary>
    void Striped(string what, byte[] file, string ways) => Striped(what, "fodt", file, ways, printed.GetValueOrDefault(what, ""));

    /// <summary>A table on low pages, 80 mm wide and of one column: each row's line above and below, and how many paragraphs of four millimeters it holds.</summary>
    static byte[] OverPages(string model, int heads, params (string Above, string Below, int Lines)[] rows)
    {
        var all = rows.Select((r, i) => Row($"c{i}", Lines(r.Lines))).ToList();
        var table = $"<t:table t:name=\"t\" t:style-name=\"T\"><t:table-column/>{(heads > 0 ? $"<t:table-header-rows>{string.Concat(all.Take(heads))}</t:table-header-rows>" : "")}{string.Concat(all.Skip(heads))}</t:table>";
        return Tabled(table, model, string.Concat(rows.Select((r, i) => Cell($"c{i}", $"{Edge("top", r.Above)} {Edge("bottom", r.Below)}"))));
    }

    static string Edge(string side, string line) => line.Length == 0 ? "" : $"f:border-{side}=\"{line}\"" + (line.Contains("double") ? $" s:border-line-width-{side}=\"0.5mm 0.5mm 0.5mm\"" : "");

    static string Cell(string name, string look) => $"<s:style s:name=\"{name}\" s:family=\"table-cell\"><s:table-cell-properties f:padding=\"0cm\" {look}/></s:style>";

    static string Row(string cell, string content, string row = "") => $"<t:table-row{(row.Length > 0 ? $" t:style-name=\"{row}\"" : "")}><t:table-cell t:style-name=\"{cell}\">{content}</t:table-cell></t:table-row>";

    static string Lines(int count, string style = "p") => string.Concat(Enumerable.Repeat($"<x:p x:style-name=\"{style}\"/>", count));

    static byte[] Tabled(string body, string model, string styles) => Whole("text", $"<o:text>{body}</o:text>", $"<s:style s:name=\"T\" s:family=\"table\"><s:table-properties s:width=\"80mm\" t:align=\"left\" t:border-model=\"{model}\"/></s:style>"
        + $"{Beneath("p", "Standard", "f:line-height=\"4mm\" f:orphans=\"0\" f:widows=\"0\"")}{styles}", "", "", Newest, OnPages);

    static string Beneath(string name, string parent, string look) => $"<s:style s:name=\"{name}\" s:family=\"paragraph\" s:parent-style-name=\"{parent}\"><s:paragraph-properties {look}/><s:text-properties f:font-size=\"6pt\"/></s:style>";

    /// <summary>Lines at the edges of pages: a table's first line is lent to its first part's end, its last one to its last part's beginning, or a row shows its own there.</summary>
    void TablesOverPages()
    {
        static (string, string, int)[] Rows(int count, Func<int, (string Above, string Below)> lines) => [.. Enumerable.Range(0, count).Select(i => (lines(i).Above, lines(i).Below, 3))];
        foreach (var model in new[] { "collapsing", "separating" })
        {
            Striped($"A table's first and last line on its pages, {model}", OverPages(model, 0, Rows(11, i => (i == 0 ? Red : "", i == 10 ? Blue : ""))), Downwards);
            Striped($"Rows with a line below on their pages, {model}", OverPages(model, 0, Rows(11, i => (i == 0 ? Red : "", Green))), Downwards);
            Striped($"Rows with a line above on their pages, {model}", OverPages(model, 0, Rows(11, i => (Pink, i == 10 ? Blue : ""))), Downwards);
            Striped($"Rows below a head on their pages, {model}", OverPages(model, 1, Rows(11, i => i == 0 ? (Red, "1mm solid #00cc00") : (i % 2 == 0 ? Pink : "", i == 10 ? Blue : ""))), Downwards);
            Striped($"A first row of several pages, {model}", OverPages(model, 0, (Red, Green, 22), ("", "", 2), ("", Blue, 2)), Downwards);
            Striped($"A row of several pages, {model}", OverPages(model, 0, (Red, Green, 2), (Pink, Blue, 30), (Red, "", 2)), Downwards);
            Striped($"A last row of several pages, {model}", OverPages(model, 0, (Red, "", 2), ("", Blue, 30)), Downwards);
            Striped($"Rows alone on their pages, {model}", OverPages(model, 0, (Red, "", 12), ("", "", 12), ("", Blue, 12)), Downwards);
        }

        // Where a row's line below meets the line above the next one, the wider one shows, the double one, else the lower row's.
        const string wide = "2mm solid #00cc00", twofold = "1.5mm double #00cc00", dashed = "1.5mm dashed #00cc00";
        Striped("Which of two lines shows between rows", OverPages("collapsing", 0, ("", Red, 1), (Blue, wide, 1), (Red, twofold, 1), (Red, Red, 1), (twofold, wide, 1), (Red, dashed, 1), (Red, "", 1), (Blue, "", 1)), Downwards);
    }

    /// <summary>
    /// The lines of a table within a cell are seen beyond the cell's edge by half their width, and a paragraph's go on as far as it does; grounds end at the edge,
    /// and nothing is seen below a row of an exact height.
    /// </summary>
    void BeyondCells()
    {
        var styles = "<s:style s:name=\"I\" s:family=\"table\"><s:table-properties s:width=\"60mm\" t:align=\"left\"/></s:style>" + Cell("i", "f:border=\"2mm solid #ff0000\" f:background-color=\"#ffff00\"") + Cell("o", "")
            + Beneath("b", "p", "f:margin-left=\"-6mm\" f:margin-right=\"-4mm\" f:padding=\"1mm\" f:border=\"1mm solid #0000ff\" f:background-color=\"#ffff00\"") + "<s:style s:name=\"low\" s:family=\"table-row\"><s:table-row-properties s:row-height=\"9mm\"/></s:style>";
        var body = $"{Lines(1)}<t:table t:name=\"t\" t:style-name=\"T\"><t:table-column/>{Row("o", $"<t:table t:name=\"i\" t:style-name=\"I\"><t:table-column/>{Row("i", Lines(2))}</t:table>{Lines(1)}")}{Row("o", Lines(2, "b") + Lines(1))}{Row("o", Lines(4, "b"), "low")}</t:table>";
        Striped("Lines and grounds beyond their cell", Tabled(body, "collapsing", styles), "0,20 99.9,20;30,0 30,79.9;0,33 99.9,33;4.5,0 4.5,79.9;7,0 7,79.9;0,49 99.9,49");
    }

    /// <summary>Lines under and grounds behind the spaces that end a line: all of them where they find room, else one or two.</summary>
    void SpacesAtLineEnds()
    {
        const string look = "s:font-name=\"S\" f:font-size=\"36pt\" f:background-color=\"#ffff00\" f:color=\"#ff0000\" s:text-underline-style=\"solid\" s:text-underline-width=\"auto\" s:text-underline-color=\"font-color\"";
        var styles = $"<s:style s:name=\"u\" s:family=\"text\"><s:text-properties {look}/></s:style><s:style s:name=\"p\" s:family=\"paragraph\" s:parent-style-name=\"Standard\"><s:paragraph-properties f:line-height=\"15mm\"/><s:text-properties s:font-name=\"S\"/></s:style>"
            + "<s:style s:name=\"e\" s:family=\"paragraph\" s:parent-style-name=\"p\"><s:paragraph-properties f:text-align=\"end\"/></s:style>";
        static string Line(string style, int spaces, string word = "") => $"<x:p x:style-name=\"{style}\"><x:span x:style-name=\"u\">{word}<x:s x:c=\"{spaces}\"/></x:span></x:p>";
        // Through the grounds above the letters and through the lines.
        const string ways = "18,0 18,79.9;0,13.5 99.9,13.5;0,23.8 99.9,23.8;0,28.5 99.9,28.5;0,38.8 99.9,38.8;0,43.5 99.9,43.5;0,53.8 99.9,53.8;0,58.5 99.9,58.5;0,68.8 99.9,68.8";
        const string hanging = "<o:settings><config:config-item-set xmlns:config=\"urn:oasis:names:tc:opendocument:xmlns:config:1.0\" xmlns:ooo=\"http://openoffice.org/2004/office\" config:name=\"ooo:configuration-settings\">"
            + "<config:config-item config:name=\"MsWordCompTrailingBlanks\" config:type=\"boolean\">true</config:config-item></config:config-item-set></o:settings>";
        foreach (var (what, settings) in new[] { ("", ""), (" that hang as Word's do", hanging) })
        {
            var file = Encoding.UTF8.GetString(Whole("text", $"<o:text>{Line("p", 5)}{Line("p", 60, "il")}{Line("p", 60)}{Line("e", 60, "il")}</o:text>", styles, "", "", Newest, OnPages));
            Striped("Spaces at the end of lines" + what, Encoding.UTF8.GetBytes(file.Replace("<office:font-face-decls>", Written(settings) + "<office:font-face-decls>", StringComparison.Ordinal)), ways);
        }
    }

    /// <summary>Grounds behind letters are as high as their own font, not as the line; less so in closer lines, and one alone fills a line of an exact height.</summary>
    void GroundsOfLetters()
    {
        static string Letters(string name, int size, string color, string more = "") => $"<s:style s:name=\"{name}\" s:family=\"text\"><s:text-properties s:font-name=\"S\" f:font-size=\"{size}pt\" f:background-color=\"{color}\" f:color=\"{color}\" {more}/></s:style>";
        static string Line(string style, params string[] runs) => $"<x:p x:style-name=\"{style}\">{string.Concat(runs.Select(r => $"<x:span x:style-name=\"{r}\">nnnnn</x:span>"))}</x:p>";
        static string Spaced(string name, string spacing) => $"<s:style s:name=\"{name}\" s:family=\"paragraph\" s:parent-style-name=\"Standard\"><s:paragraph-properties {spacing}/><s:text-properties s:font-name=\"S\"/></s:style>";
        var styles = Letters("a", 20, "#ff0000") + Letters("b", 10, "#0000ff") + Letters("c", 30, "#00ff00") + Letters("u", 20, "#0000ff", "s:text-position=\"super 58%\"") + Spaced("p", "") + Spaced("q", "f:line-height=\"80%\"") + Spaced("e", "f:line-height=\"8mm\"") + Spaced("h", "f:line-height=\"12mm\"");
        Striped("Grounds behind letters of several sizes", Whole("text", $"<o:text>{Line("p", "c", "a", "b")}{Line("p", "a", "u")}{Line("q", "c", "a", "b")}{Line("e", "c", "a", "b")}{Line("h", "a")}</o:text>", styles, "", "", Newest, OnPages),
            "12,0 12,79.9;34,0 34,79.9;48,0 48,79.9;60,0 60,79.9");
    }

    /// <summary>A turned picture that is as wide as a share of the text: the share is that of the picture before it turns.</summary>
    void SharesOfTurned()
    {
        const string look = "<s:style s:name=\"p\" s:family=\"graphic\" s:parent-style-name=\"Graphics\"><s:graphic-properties s:wrap=\"none\" s:horizontal-pos=\"from-left\" s:horizontal-rel=\"paragraph\" s:vertical-pos=\"from-top\" s:vertical-rel=\"paragraph\"/></s:style>";
        foreach (var (what, turn, places, colors) in new[] { ("a quarter", "rotate (1.5707963) translate (0cm 3cm)", "13,14 22,14 37,14 46,14 22,1.5 22,34 37,34 22,45", "ffffff 00ff00 ffff00 ffffff ffffff ff0000 0000ff ffffff"),
            ("a half", "rotate (3.1415926) translate (3cm 2cm)", "7,14 20,14 40,14 53,14 20,7 20,30 40,30 20,39", "ffffff ffff00 0000ff ffffff ffffff 00ff00 ff0000 ffffff") })
        {
            var picture = $"<d:frame d:style-name=\"p\" x:anchor-type=\"paragraph\" s:rel-width=\"50%\" s:rel-height=\"scale\" v:width=\"3cm\" v:height=\"2cm\" d:transform=\"{turn}\"><d:image><o:binary-data>{Convert.ToBase64String(Quarters())}</o:binary-data></d:image></d:frame>";
            Shows($"A picture turned by {what}, half as wide as the text", "fodt", Whole("text", $"<o:text><x:p x:style-name=\"Standard\">{picture}</x:p></o:text>", look, "<s:style s:name=\"Graphics\" s:family=\"graphic\"/>", "", Newest, OnPages),
                places, colors);
        }
    }
}
