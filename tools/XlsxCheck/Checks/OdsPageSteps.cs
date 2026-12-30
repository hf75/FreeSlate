using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// What files of other programs than Excel look like on paper: sizes as the file says them, rows as high as what they hold
/// needs, which sheets, cells and pages print, how numbers, dates and lines are shown. What is wanted was read from the
/// pages LibreOffice prints of the same files.
/// </summary>
public sealed partial class OdsPageSteps : SmallSteps
{
    public override string Name => "odfpages";

    public override void Run(string folder)
    {
        Places();
        Heights();
        Turned();
        Printed();
        Shown();
        Kept();
        Saved();
        Lines();
        Blanks();
        Drawings();
        LetterColors();
        Beyond();
        Paper();
        Wrapped();
        Conditioned();
        Substituted();
        Noted();
        Traced();
        Axes();
    }

    const string Open = "urn:oasis:names:tc:opendocument:xmlns:";
    const string Names = $"xmlns:office=\"{Open}office:1.0\" xmlns:style=\"{Open}style:1.0\" xmlns:text=\"{Open}text:1.0\" xmlns:table=\"{Open}table:1.0\" xmlns:fo=\"{Open}xsl-fo-compatible:1.0\" xmlns:svg=\"{Open}svg-compatible:1.0\" "
        + $"xmlns:number=\"{Open}datastyle:1.0\" xmlns:meta=\"{Open}meta:1.0\" xmlns:of=\"{Open}of:1.2\" xmlns:draw=\"{Open}drawing:1.0\" xmlns:form=\"{Open}form:1.0\" xmlns:calcext=\"urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0\" xmlns:ooo=\"http://openoffice.org/2004/office\" "
        + $"xmlns:chart=\"{Open}chart:1.0\" xmlns:chartooo=\"http://openoffice.org/2010/chart\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\"";

    static readonly Dictionary<string, string> Prefixes = new() { ["o"] = "office", ["s"] = "style", ["x"] = "text", ["t"] = "table", ["f"] = "fo", ["v"] = "svg", ["n"] = "number", ["m"] = "meta", ["d"] = "draw", ["c"] = "chart" };

    [GeneratedRegex("(?<=[<\\s/])[osxtfvnmdc](?=:)")]
    private static partial Regex Short();

    /// <summary>A workbook of another program: its own styles, what its page says beside its size and margins, its tables.</summary>
    static byte[] Flat(string tables, string styles = "", string page = "", string master = "<s:header s:display=\"false\"/><s:footer s:display=\"false\"/>", string bands = "", string generator = "Other/1.0", string size = "f:page-width=\"21cm\" f:page-height=\"29.7cm\"", string font = "s:name=\"Arial1\" v:font-family=\"Arial\" s:font-family-generic=\"swiss\"") => Encoding.UTF8.GetBytes(Short().Replace($"""
        <?xml version="1.0" encoding="UTF-8"?>
        <o:document {Names} o:version="1.3" o:mimetype="application/vnd.oasis.opendocument.spreadsheet"><o:meta><m:generator>{generator}</m:generator></o:meta>
        <o:font-face-decls><s:font-face {font}/></o:font-face-decls>
        <o:styles><s:default-style s:family="table-cell"><s:text-properties s:font-name="{Regex.Match(font, "name=\"([^\"]*)").Groups[1].Value}" f:font-size="10pt" f:language="en" f:country="US"/></s:default-style><s:style s:name="Default" s:family="table-cell"/></o:styles>
        <o:automatic-styles>{styles}<s:style s:name="ta" s:family="table" s:master-page-name="M"><s:table-properties t:display="true"/></s:style><s:style s:name="th" s:family="table" s:master-page-name="M"><s:table-properties t:display="false"/></s:style>
        <s:page-layout s:name="P"><s:page-layout-properties {size} f:margin="2cm" {page}/>{bands}</s:page-layout></o:automatic-styles>
        <o:master-styles><s:master-page s:name="M" s:page-layout-name="P">{master}</s:master-page></o:master-styles><o:body><o:spreadsheet>{tables}</o:spreadsheet></o:body></o:document>
        """, m => Prefixes[m.Value]));

    static string Table(string rows, string columns = "<t:table-column/>", string name = "S", string more = "t:style-name=\"ta\"") => $"<t:table t:name=\"{name}\" {more}>{columns}{rows}</t:table>";

    static string Column(string name, string width) => $"<s:style s:name=\"{name}\" s:family=\"table-column\"><s:table-column-properties s:column-width=\"{width}\"/></s:style>";

    static string Height(string name, string height, bool fitted = false) =>
        $"<s:style s:name=\"{name}\" s:family=\"table-row\"><s:table-row-properties s:row-height=\"{height}\" s:use-optimal-row-height=\"{(fitted ? "true" : "false")}\"/></s:style>";

    static string Look(string name, string cell = "", string paragraph = "", string text = "", string more = "") =>
        $"<s:style s:name=\"{name}\" s:family=\"table-cell\" s:parent-style-name=\"Default\" {more}><s:table-cell-properties {cell}/><s:paragraph-properties {paragraph}/><s:text-properties {text}/></s:style>";

    static string Row(string? style, params string[] cells) => $"<t:table-row{(style == null ? "" : $" t:style-name=\"{style}\"")}>{string.Concat(cells)}</t:table-row>";

    static string Text(string text, string? look = null) =>
        $"<t:table-cell{(look == null ? "" : $" t:style-name=\"{look}\"")} o:value-type=\"string\">{string.Concat(text.Split('\n').Select(p => $"<x:p>{p}</x:p>"))}</t:table-cell>";

    static string Value(double value, string? look = null) =>
        $"<t:table-cell{(look == null ? "" : $" t:style-name=\"{look}\"")} o:value-type=\"float\" o:value=\"{value.ToString("R", CultureInfo.InvariantCulture)}\"/>";

    /// <summary>The texts of a page with the places their first letters have on it, but for those of which what they are cut to shows nothing.</summary>
    internal static IEnumerable<(string Text, double X, double Y)> Texts(List<SceneItem> items, Matrix? turned = null, ClipItem? cut = null) => items.SelectMany(item =>
    {
        if (item is SvgTextItem written)
            return written.Text.Trim() is { Length: > 0 } words && (turned ?? Matrix.Identity).Map((written.Positions[written.Text.Length - written.Text.TrimStart().Length], written.Y)) is var at ? [(words, at.X * 0.75, at.Y * 0.75)] : [];
        if (item is not TextItem text)
        {
            var moved = (item switch { TransformItem t => t.Transform, BoxItem b => b.Transform, SvgGroupItem g => g.Transform, _ => null }) is { } move ? move.Then(turned ?? Matrix.Identity) : turned;
            return item is IHoldsItems held ? Texts(held.Items, moved, item as ClipItem ?? cut) : [];
        }
        var shown = text.Text.Trim();
        if (shown.Length == 0 || turned == null && cut != null && (text.Y + 0.21 * text.Size <= cut.Y || text.Y - 0.9 * text.Size >= cut.Y + cut.Height))
            return [];
        var (x, y) = (text.X + text.Positions[text.Text.Length - text.Text.TrimStart().Length], text.Y);
        if (turned is { } matrix)
        {
            // Scenes turn in pixels of 1/96 of an inch.
            (x, y) = matrix.Map((x / 0.75, y / 0.75));
            (x, y) = (x * 0.75, y * 0.75);
        }
        return cut != null && x >= cut.X + cut.Width ? [] : new[] { (shown, x, y) };
    });

    /// <summary>What a workbook of another program prints for a German reader: each page's texts with their places in points, line by line.</summary>
    static List<List<(string Text, double X, double Y)>> Pages(Workbook book) => [.. book.Pages().Select(p => Texts(p.Items).OrderBy(t => Math.Round(t.Y)).ThenBy(t => t.X).ToList())];

    /// <summary>
    /// Holds the pages against LibreOffice's: pages stand between |, their texts between ;, each with the place of its first letter on
    /// its baseline, which may be off by less than half a point.
    /// </summary>
    /// <param name="ends">Whether only the first and the last text of each page are looked at.</param>
    void Prints(string what, byte[] file, string wanted, bool ends = false)
    {
        if (Asked(what, file, wanted, ends))
            return;
        using var book = Workbook.Open(file);
        book.Culture = Culture.Get("de-DE");
        var got = Pages(book);
        if (ends)
            got = got.ConvertAll(p => p.Count > 2 ? [p[0], p[^1]] : p);
        Placed(what, got, wanted);
    }

    int number;

    /// <summary>Whether the file is only written into the folder FREESLATE_PLACES names, for LibreOffice to print it.</summary>
    bool Asked(string what, byte[] file, string wanted, bool ends = false)
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is not { Length: > 0 } folder)
            return false;
        var path = Path.Combine(folder, $"page{++number:000}.fods");
        System.IO.File.WriteAllBytes(path, file);
        System.IO.File.AppendAllText(Path.Combine(folder, "pages.txt"), $"{path}\t{what}\t{(ends ? "ends" : "all")}\t{wanted}\n");
        return true;
    }

    void Placed(string what, List<List<(string Text, double X, double Y)>> got, string wanted)
    {
        var pages = wanted.Split('|').Select(p => p.Split(';', StringSplitOptions.RemoveEmptyEntries).Select(t => t.Split('@') is [var text, var place] && place.Split(' ') is [var x, var y]
            ? (Text: text.Trim(), X: double.Parse(x, CultureInfo.InvariantCulture), Y: double.Parse(y, CultureInfo.InvariantCulture)) : default).ToList()).ToList();
        var same = got.Count == pages.Count && got.Zip(pages).All(p => p.First.Count == p.Second.Count && p.First.All(t => p.Second.Exists(w => w.Text == t.Text && Math.Abs(t.X - w.X) < 0.45 && Math.Abs(t.Y - w.Y) < 0.45)));
        Is(what, same ? "" : wanted, same ? "" : string.Join('|', got.Select(p => string.Join(';', p.Select(t => FormattableString.Invariant($"{t.Text}@{t.X:0.0} {t.Y:0.0}"))))));
    }

    static string Default(int count, string? look = null, string? cells = null) => $"<t:table-column{(look == null ? "" : $" t:style-name=\"{look}\"")}{(cells == null ? "" : $" t:default-cell-style-name=\"{cells}\"")} t:number-columns-repeated=\"{count}\"/>";

    static string Words(int row, int columns) => string.Concat(Enumerable.Range(0, columns).Select(c => Text($"r{row}c{c}")));

    void Places()
    {
        var aligned = Look("top", "s:vertical-align=\"top\"") + Look("mid", "s:vertical-align=\"middle\" s:text-align-source=\"fix\"", "f:text-align=\"center\"")
            + Look("end", "s:vertical-align=\"bottom\" s:text-align-source=\"fix\"", "f:text-align=\"end\"") + Look("pad", "f:padding=\"0.1in\"") + Look("ind", "s:text-align-source=\"fix\"", "f:text-align=\"start\" f:margin-left=\"0.3cm\"")
            + Look("s8", "", "", "f:font-size=\"8pt\"") + Look("s14", "", "", "f:font-size=\"14pt\"") + Look("s24", "s:vertical-align=\"middle\"", "", "f:font-size=\"24pt\"") + Look("w", "f:wrap-option=\"wrap\" s:vertical-align=\"top\"");
        var rows = Row("r", Text("plain"), Text("above", "top"), Text("between", "mid"), Text("right", "end"), Text("padded", "pad"), Text("indented", "ind"), Value(12.5))
            + Row("r", Text("small", "s8"), Text("larger", "s14"), Text("big", "s24"), Text("one two three four", "w"));
        Prints("places in cells", Flat(Table(rows, Default(7, "c")), Column("c", "0.889in") + Height("r", "0.5in") + aligned), "above@121.7 66.7;between@197.8 78.1;padded@319.9 83.4;plain@57.7 89.6;right@292.3 89.6;indented@386.2 89.6;12,5@484.2 89.6;one two three@249.6 102.7;four@249.6 113.9;big@185.6 119.2;larger@121.7 124.8;small@57.7 126.1");
        Prints("places in cells at 70 percent", Flat(Table(rows, Default(7, "c")), Column("c", "0.889in") + Height("r", "0.5in") + aligned, "s:scale-to=\"70%\""), "above@102.2 63.8;between@155.4 71.9;padded@241.0 75.5;plain@57.5 79.8;right@221.6 79.8;indented@287.4 79.8;12,5@355.8 79.8;one two three@191.9 89.0;four@191.9 96.8;big@147.0 100.4;larger@102.2 104.4;small@57.5 105.2");
        // Columns the file says nothing of are 64 points wide.
        Prints("columns nobody gives", Flat(Table(Row("r", Text("a"), Text("b"), Text("c"), Text("d")), "<t:table-column/><t:table-column t:style-name=\"c\"/>"), Column("c", "1.23cm") + Height("r", "0.452cm")), "a@57.7 66.5;b@121.7 66.5;c@156.5 66.5;d@220.6 66.5");
        Prints("rows and columns with their names", Flat(Table(Row("r", Text("a"), Text("b")) + Row("r", Text("c"), Text("d")), Default(2, "c")), Column("c", "2.5cm") + Height("r", "0.6cm"), "s:print=\"objects grid headers\""), "A@117.2 66.6;B@188.0 66.6;1@68.2 81.5;a@86.0 83.4;b@156.8 83.4;2@68.2 98.5;c@86.0 100.4;d@156.8 100.4");
        const string bands = "<s:header-style><s:header-footer-properties f:min-height=\"0.75cm\" f:margin-left=\"0cm\" f:margin-right=\"0cm\" f:margin-bottom=\"0.25cm\"/></s:header-style>"
            + "<s:footer-style><s:header-footer-properties v:height=\"1.2cm\" f:margin-left=\"1cm\" f:margin-right=\"1cm\" f:margin-top=\"0.3cm\"/></s:footer-style>";
        Prints("header, footer and the middle of the page", Flat(Table(Row("r", Text("a"), Text("b")) + Row("r", Text("c"), Text("d")), Default(2, "c")), Column("c", "2.5cm") + Height("r", "0.6cm"), "s:table-centering=\"both\"",
            "<s:header><x:p>Above all</x:p></s:header><s:footer><s:region-left><x:p>left</x:p></s:region-left><s:region-center><x:p>middle</x:p></s:region-center><s:region-right><x:p>right</x:p></s:region-right></s:footer>", bands), "Above all@277.1 67.3;a@227.8 411.4;b@298.6 411.4;c@227.8 428.4;d@298.6 428.4;left@85.1 775.9;middle@283.0 775.9;right@490.8 775.9");
        // A table whose style names no master page has the page of the program, with room for a header and a footer (whose texts LibreOffice makes up: not ours).
        Prints("a table without a page", Flat(Table(Row("r", Text("a"), Text("b")), more: "")), "a@57.7 87.7;b@121.7 87.7");
        Prints("a paper of no usual size", Flat(Table(Row("r", Text("a"), Text("b")), Default(2, "c")), Column("c", "2.5cm") + Height("r", "0.6cm"), "s:table-centering=\"both\"", size: "f:page-width=\"40cm\" f:page-height=\"13cm\""), "a@497.0 189.5;b@567.8 189.5");
    }

    void Heights()
    {
        var looks = Look("s24", "", "", "f:font-size=\"24pt\"") + Look("w", "f:wrap-option=\"wrap\"") + Look("pad", "f:padding=\"0.1in\"") + Look("tall", "f:padding-top=\"0.2in\"")
            + Look("up", "s:rotation-angle=\"90\"") + "<s:style s:name=\"T\" s:family=\"text\"><s:text-properties f:font-weight=\"normal\"/></s:style><s:style s:name=\"B\" s:family=\"text\"><s:text-properties f:font-size=\"16pt\"/></s:style>";
        string Spans(string style) => $"<t:table-cell o:value-type=\"string\"><x:p>in <x:span x:style-name=\"{style}\">spans</x:span></x:p></t:table-cell>";
        Prints("rows as high as their cells", Flat(Table(Row("n", Text("one")) + Row("n", Text("two", "s24")) + Row("n", Text("three four five six seven", "w")) + Row("n", Text("eight\nnine")) + Row("n", Text("ten", "pad")) + Row("n", Text("eleven", "tall"))
            + Row("n", Text("twelve", "up")) + Row("n", Spans("T")) + Row("n", Spans("B")) + Row("n", "<t:table-cell/>") + Row("n", Text("last")), Default(1, "c")), Column("c", "0.889in") + Height("n", "0.6in", true) + looks), "one@57.7 66.5;two@57.7 92.6;three four five@57.7 108.2;six seven@57.7 119.4;eight@57.7 132.1;nine@57.7 143.3;ten@64.0 162.0;eleven@57.7 194.3;twelve@66.8 225.4;in spans@57.7 236.2;in@57.7 253.6;spans@68.3 253.6;last@57.7 280.3");
        Prints("rows with a height of their own", Flat(Table(Row("f", Text("one")) + Row("f", Text("two", "s24")) + Row("f", Text("three four five six seven", "w")) + Row("f", Text("last")), Default(1, "c")), Column("c", "0.889in") + Height("f", "0.3in") + looks), "one@57.7 75.2;two@57.7 94.0;three four five@57.7 107.3;six seven@57.7 118.4;last@57.7 140.0");
        // Heights that are right to the pixel of a screen stand; of others all neighbours are found anew.
        Prints("heights that are right", Flat(Table(string.Concat(Enumerable.Range(0, 12).Select(r => Row("n", Text("r" + r)))), Default(1, "c")), Column("c", "0.889in") + Height("n", "12.81pt", true)), "r0@57.7 66.5;r1@57.7 79.2;r2@57.7 92.0;r3@57.7 104.8;r4@57.7 117.6;r5@57.7 130.3;r6@57.7 143.2;r7@57.7 155.9;r8@57.7 168.7;r9@57.7 181.4;r10@57.7 194.3;r11@57.7 207.0");
        // Only the first 201 rows are found anew, and no run of rows that reaches beyond them.
        Prints("rows far down", Flat(Table($"<t:table-row t:style-name=\"n\" t:number-rows-repeated=\"198\"><t:table-cell/></t:table-row>" + string.Concat(Enumerable.Range(199, 6).Select(r => Row("n", Text("r" + r)))), Default(1, "c")),
            Column("c", "0.889in") + Height("n", "20pt", true)), "r199@57.7 450.0;r200@57.7 462.7;r201@57.7 475.6;r202@57.7 495.5;r203@57.7 515.5;r204@57.7 535.4");
        Prints("a run of rows that goes far", Flat(Table("<t:table-row t:style-name=\"n\" t:number-rows-repeated=\"3\"><t:table-cell o:value-type=\"string\"><x:p>in a run</x:p></t:table-cell></t:table-row>"
            + $"<t:table-row t:style-name=\"n\" t:number-rows-repeated=\"300\"><t:table-cell/></t:table-row>" + Row("n", Text("after it")), Default(1, "c")), Column("c", "0.889in") + Height("n", "20pt", true)), "in a run@57.7 66.5;in a run@57.7 79.2;in a run@57.7 92.0|after it@57.7 353.4");
        // Cells a row does not name need what the sheet's cells do, and not their column's; those alike to the end of the sheet do not count.
        static string Empty(int count, string? look = null) => $"<t:table-cell{(look == null ? "" : $" t:style-name=\"{look}\"")} t:number-columns-repeated=\"{count}\"/>";
        var named = Default(1, "c") + Default(3, "c", "tall");
        Prints("cells rows name", Flat(Table(Row("n", Text("one")) + Row("n", Text("two")), named, "A") + Table(Row("n", Text("one"), Empty(1)) + Row("n", Text("two")), named, "B")
            + Table(Row("n", Text("one"), Empty(16383)) + Row("n", Text("two"), Empty(16383)), named, "C") + Table(Row("n", Text("one"), Empty(2, "tall"), Empty(16381)) + Row("n", Text("two")), Default(16384, "c", "Default"), "D"),
            Column("c", "0.889in") + Height("n", "0.6in", true) + looks), "one@57.7 66.5;two@57.7 79.2|one@57.7 79.7;two@57.7 92.4|one@57.7 66.5;two@57.7 79.2|one@57.7 79.7;two@57.7 92.4");
    }

    void Turned()
    {
        var sizes = Column("c", "2.5cm") + Height("r", "2.1cm") + Height("n", "1cm", true);
        int[] angles = [90, 270, 45, 315, 30, 75];
        (string Cell, string Paragraph)[] ways =
        [
            ("", ""), ("s:vertical-align=\"top\" s:text-align-source=\"fix\"", "f:text-align=\"end\""),
            ("s:vertical-align=\"middle\" s:text-align-source=\"fix\"", "f:text-align=\"center\""), ("s:text-align-source=\"fix\"", "f:text-align=\"start\" f:margin-left=\"0.2cm\""),
        ];
        string Slanted(string more) => string.Concat(angles.SelectMany(a => ways.Select((w, k) => Look($"a{a}k{k}", $"s:rotation-angle=\"{a}\" {more} {w.Cell}", w.Paragraph))));
        string Table6(Func<int, int, string> cell) => Table(string.Concat(ways.Select((_, k) => Row("r", [.. angles.Select(a => cell(a, k))]))), Default(6, "c"));
        // Slanted texts move with the edge of the cell they are said to go with, the lower one where nothing is said.
        foreach (var (edge, wanted) in new[]
        {
            ("", "t270k0@130.7 85.3;t315k0@275.1 92.5;t30k0@385.6 113.4;t45k0@240.2 113.8;t90k0@66.8 115.3;t75k0@450.1 114.7;270@188.5 117.3;315@273.2 123.6;90@124.4 128.4;45@308.5 131.5;t270k2@159.6 190.6;t315k2@260.9 197.4;t30k2@416.5 214.6;t45k2@256.4 216.6;t90k2@95.6 217.8;t75k2@454.2 218.3;t270k3@136.4 263.8;t315k3@254.3 271.1;t45k3@219.4 292.3;t30k3@368.0 292.0;t75k3@427.1 293.3;t90k3@72.4 293.8|75@65.4 130.4"),
            ("none", "t270k0@130.7 85.3;t315k0@291.7 92.5;t30k0@366.6 113.4;t45k0@227.6 113.8;t90k0@66.8 115.3;t75k0@446.5 114.7;t270k1@188.5 117.3;t315k1@311.5 123.6;t30k1@387.7 137.3;t45k1@249.5 140.9;t90k1@124.4 141.8;t75k1@472.4 143.2;t270k2@159.6 190.6;t315k2@291.7 197.4;t30k2@366.6 214.6;t45k2@227.6 216.6;t90k2@95.6 217.8;t75k2@446.5 218.3;t270k3@136.4 263.8;t315k3@277.5 271.1;t45k3@211.5 292.3;t30k3@351.2 292.0;t75k3@426.4 293.3;t90k3@72.4 293.8"),
            ("top", "t270k0@130.7 85.3;t315k0@334.6 92.5;t30k0@282.5 113.4;t45k0@180.7 113.8;t90k0@66.8 115.3;t75k0@434.1 114.7;t270k1@188.5 117.3;t315k1@332.7 123.6;t30k1@367.6 137.3;t45k1@239.6 140.9;t90k1@124.4 141.8;t75k1@471.1 143.2;t270k2@159.6 190.6;t315k2@320.4 197.4;t30k2@313.4 214.6;t45k2@196.9 216.6;t90k2@95.6 217.8;t75k2@438.3 218.3;t270k3@136.4 263.8;t315k3@313.8 271.1;t45k3@159.9 292.3;t30k3@264.9 292.0;t75k3@411.2 293.3;t90k3@72.4 293.8"),
            ("center", "t270k0@130.7 85.3;t315k0@304.9 92.5;t30k0@334.1 113.4;t45k0@210.5 113.8;t90k0@66.8 115.3;t75k0@442.1 114.7;t270k1@188.5 117.3;t315k1@303.0 123.6;t30k1@419.1 137.3;t45k1@269.3 140.9;t90k1@124.4 141.8;t75k1@479.1 143.2;t270k2@159.6 190.6;t315k2@290.7 197.4;t30k2@364.9 214.6;t45k2@226.7 216.6;t90k2@95.6 217.8;t75k2@446.3 218.3;t270k3@136.4 263.8;t315k3@284.0 271.1;t45k3@189.6 292.3;t30k3@316.4 292.0;t75k3@419.2 293.3;t90k3@72.4 293.8"),
        })
            Prints(edge.Length == 0 ? "turned texts" : "turned texts with " + edge, Flat(Table6((a, k) => k == 1 && edge.Length == 0 ? Value(a, $"a{a}k{k}") : Text($"t{a}k{k}", $"a{a}k{k}")), sizes + Slanted(edge.Length == 0 ? "" : $"s:rotation-align=\"{edge}\"")), wanted);
        Prints("turned texts that wrap", Flat(Table6((a, k) => Text($"one two three four {a}", $"a{a}k{k}")), sizes + Slanted("f:wrap-option=\"wrap\"")), "one two three@234.9 63.0;four 315@227.0 70.9;three four@141.9 72.4;one two@153.0 80.2;270@130.7 98.6;one two three@221.6 105.9;one two@422.2 111.8;one two three four 30@362.3 113.4;four 45@229.5 113.8;one two@66.8 115.3;three four 90@77.9 115.3;three four 75@433.0 114.7;270@166.2 117.3;three four@177.3 117.3;one two@188.5 117.3;one two three@236.0 123.6;four 315@228.1 131.5;one two@113.2 152.3;one two three@220.5 166.5;one two three four 30@363.3 172.3;three four 90@124.4 174.0;four 45@228.4 174.4;one two@421.4 174.4;three four 75@432.2 177.3;one two three@235.4 182.6;three four@159.6 184.1;one two@170.8 188.0;four 315@227.5 190.5;270@148.4 197.2;one two@90.0 223.1;one two three@221.1 225.5;one two three four 30@362.8 232.2;one two@421.8 232.4;four 45@229.0 233.3;three four 90@101.2 233.9;three four 75@432.6 235.3;one two three@240.5 241.6;four 315@232.6 249.5;three four@147.5 251.0;one two@158.7 258.8;270@136.4 277.2;one two three@227.3 284.4;one two@427.9 290.4;four 45@235.2 292.3;one two three four 30@368.0 292.0;three four 75@438.7 293.3;one two@72.4 293.8;three four 90@83.6 293.8");
        Prints("turned texts of several lines", Flat(Table6((a, k) => Text($"one\nto\n{a}", $"a{a}k{k}")), sizes + Slanted("s:rotation-align=\"none\"")), "one@304.3 86.2;to@296.4 94.1;one@364.4 94.1;one@222.5 98.0;270@130.7 98.6;one@153.0 98.6;315@288.5 102.0;to@370.0 103.8;to@230.4 105.9;to@141.9 106.9;one@436.8 109.0;to@447.5 111.8;30@375.6 113.4;45@238.3 113.8;one@66.8 115.3;to@77.9 115.3;90@89.1 115.3;75@458.3 114.7;270@164.2 117.3;to@175.3 117.3;one@186.5 117.3;one@320.9 123.6;to@111.3 125.7;90@122.4 128.3;to@313.0 131.5;one@383.3 133.4;one@100.1 134.0;one@239.2 135.4;one@452.8 135.7;315@305.1 139.4;to@463.6 138.6;75@474.4 141.5;to@247.1 143.3;to@388.9 143.1;45@255.0 151.2;30@394.5 152.7;one@304.3 194.2;270@147.4 197.2;one@169.8 197.2;to@158.6 201.4;to@296.4 202.1;one@364.4 203.0;one@222.5 206.0;to@94.6 209.8;315@288.5 210.0;90@105.7 211.1;one@436.8 211.6;to@370.0 212.7;one@83.4 213.9;to@230.4 213.9;to@447.5 214.5;75@458.3 217.4;45@238.3 221.8;30@375.6 222.4;one@293.3 264.7;to@285.4 272.6;one@351.2 272.6;270@136.4 277.2;one@158.7 277.2;one@211.5 276.5;315@277.5 280.5;to@356.8 282.3;to@219.4 284.4;to@147.5 285.4;one@426.4 287.5;to@437.1 290.4;45@227.3 292.3;30@362.4 292.0;75@447.9 293.3;one@72.4 293.8;to@83.6 293.8;90@94.7 293.8");
        Prints("rows as high as turned texts", Flat(Table(string.Concat(angles.Select(a => Row("n", Text("a text turned by " + a, $"a{a}k0"), Text("under it")) + Row("n", Text("three\nlines\nof it", $"a{a}k0"), Text("and it")))), Default(2, "c")), sizes + Slanted("")), "under it@128.5 136.4;a text turned by 90@66.8 138.6;and it@128.5 160.3;a text turned by 270@59.9 162.0;three@66.8 162.4;lines@77.9 162.4;of it@89.1 162.4;under it@128.5 248.3;three@82.2 251.5;lines@71.1 253.8;of it@59.9 258.1;and it@128.5 272.2;a text turned by 45@98.5 339.1;under it@128.5 338.5;three@98.5 364.4;lines@106.4 372.3;of it@114.3 380.2;and it@128.5 379.6;a text turned by 315@21.3 387.7;under it@128.5 449.6;three@67.7 459.3;lines@59.8 467.1;of it@51.9 475.0;and it@128.5 490.6;a text turned by 30@102.2 542.3;under it@128.5 542.0;three@113.4 564.7;lines@119.0 574.4;of it@124.6 584.1;and it@128.5 583.8;under it@128.5 666.6;a text turned by 75@95.9 668.2;three@85.8 693.7;lines@96.6 696.6;and it@128.5 697.9;of it@107.4 699.5");
    }

    void Printed()
    {
        var sizes = Column("c", "2.258cm") + Height("r", "0.6cm") + Look("fill", "f:background-color=\"#ffff00\"") + Look("line", "f:border=\"0.05pt solid #000000\"");
        const string gap = "<t:table-row t:style-name=\"r\" t:number-rows-repeated=\"{0}\"><t:table-cell/></t:table-row>";
        string Gap(int rows) => gap.Replace("{0}", rows.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal);
        var tables = Table(Row("r", Text("first")), Default(1, "c"), "A") + Table(Row("r", Text("not printed")), Default(1, "c"), "B", "t:style-name=\"ta\" t:print=\"false\"") + Table(Row("r", Text("hidden")), Default(1, "c"), "C", "t:style-name=\"th\"")
            + Table(Row("r", Text("no"), Text("given")), Default(2, "c"), "D", "t:style-name=\"th\" t:print-ranges=\"D.B1:D.B1\"") + Table(Row("r", Text("no"), Text("one")) + Row("r", Text("two")), Default(2, "c"), "E", "t:style-name=\"ta\" t:print=\"false\" t:print-ranges=\"E.B1:E.B1 E.A2:E.A2\"");
        Prints("tables that print", Flat(tables, sizes), "first@57.7 70.6|given@57.7 70.6|one@57.7 70.6|two@57.7 70.7");
        Prints("tables that all say they do not print", Flat(Table(Row("r", Text("first")), Default(1, "c"), "A", "t:style-name=\"ta\" t:print=\"false\"") + Table(Row("r", Text("second")), Default(1, "c"), "B", "t:style-name=\"ta\" t:print=\"false\""), sizes), "first@57.7 70.6|second@57.7 70.6");
        // An empty page is left out and does not count; one with a line is not empty, one with a fill is.
        Prints("empty pages", Flat(Table(Row("r", Text("first")) + Gap(90) + Row("r", Text("third")) + Gap(45) + Row("r", "<t:table-cell t:style-name=\"line\"/>") + Gap(45) + Row("r", "<t:table-cell t:style-name=\"fill\"/>") + Gap(45) + Row("r", Text("last")), Default(1, "c")), sizes,
            bands: "<s:footer-style><s:header-footer-properties f:min-height=\"0.75cm\" f:margin-top=\"0.25cm\"/></s:footer-style>", master: "<s:header s:display=\"false\"/><s:footer><x:p><x:page-number>1</x:page-number> of <x:page-count>1</x:page-count></x:p></s:footer>"), "first@57.7 70.6;1 of 4@285.2 781.5|third@57.7 223.4;2 of 4@285.2 781.5|3 of 4@285.2 781.5|last@57.7 478.1;4 of 4@285.2 781.5");
        const string control = "<d:control d:control=\"{0}\" v:x=\"{1}cm\" v:y=\"2cm\" v:width=\"3cm\" v:height=\"1cm\" d:z-index=\"0\"/>";
        string Button(string name, string label, string more = "") => $"<form:button form:name=\"{name}\" xml:id=\"{name}\" form:id=\"{name}\" form:label=\"{label}\" {more} form:control-implementation=\"ooo:com.sun.star.form.component.CommandButton\"/>";
        // Buttons print, too, unless they say they do not (LibreOffice sets the label of one without a style in the system's font).
        Prints("controls that print", Flat(Table(Row("r", Text("above")), "<o:forms><form:form form:name=\"F\">" + Button("c1", "Press") + Button("c2", "Not on paper", "form:printable=\"false\"") + "</form:form></o:forms><t:shapes>"
            + string.Format(CultureInfo.InvariantCulture, control, "c1", 1) + string.Format(CultureInfo.InvariantCulture, control, "c2", 6) + "</t:shapes>" + Default(3, "c")), sizes), "above@57.7 70.6;Press@118.4 130.8");
        // LibreOffice leaves the second page empty; here the text goes on there.
        Prints("a text over the edge of its page", Flat(Table(Row("r", "<t:table-cell t:number-columns-repeated=\"6\"/>", Text("a text that is much longer than the column it stands in")), Default(8, "c")), sizes), "a text that is much longer than the column it stands in@441.6 70.6|a text that is much longer than the column it stands in@-6.2 70.6");
        Prints("text in a hidden row", Flat(Table(Row("r", Text("shown")) + Gap(60) + "<t:table-row t:style-name=\"r\" t:visibility=\"collapse\">" + Text("hidden") + "</t:table-row>", Default(1, "c")), sizes), "shown@57.7 70.6|");
        var many = string.Concat(Enumerable.Range(0, 50).Select(r => Row("r", Words(r, r % 7 == 0 ? 9 : 1))));
        Prints("as many pages as there are", Flat(Table(many, Default(9, "c")), sizes), "r0c0@57.7 70.6;r41c0@57.7 766.8|r42c0@57.7 70.6;r49c6@441.6 189.5|r0c7@57.7 70.6;r35c8@121.7 664.9|r42c7@57.7 70.6;r49c8@121.7 189.5", true);
        Prints("on one page", Flat(Table(many, Default(9, "c")), sizes, "s:scale-to-pages=\"1\""), "r0c0@57.6 68.2;r49c8@482.4 758.8", true);
        // The largest whole percentage at which it fits, but 6 where that is less than 12, enough or not; and it fits by whole twentieths of a point.
        string Broad(string name, int columns) => Table(Row("r", Text("first"), $"<t:table-cell t:number-columns-repeated=\"{columns - 2}\"/>", Text("last")), Default(columns, "broad"), name);
        Prints("sheets that would need less than 12 percent", Flat(Broad("A", 28) + Broad("C", 60), sizes + Column("broad", "5cm"), "s:scale-to-pages=\"1\""), "first@56.8 58.3;last@516.0 58.3|first@56.8 57.6|last@82.3 57.6", true);
        // LibreOffice prints an empty page behind such a sheet where 6 percent are enough; here is none.
        using (var book = Opened(Flat(Broad("B", 29), sizes + Column("broad", "5cm"), "s:scale-to-pages=\"1\"")))
            Placed("a sheet that would need 11 percent", Pages(book), "first@56.8 57.6;last@294.9 57.6");
        foreach (var (width, last) in new[] { ("38.001cm", "972.4"), ("37.999cm", "918.5") })
            Prints("a sheet that just fits a paper of " + width, Flat(Table(Row("r", Text("first"), "<t:table-cell t:number-columns-repeated=\"18\"/>", Text("last")), Default(20, "broad")), sizes + Column("broad", "10cm"), "s:scale-to-pages=\"1\"", size: $"f:page-width=\"{width}\" f:page-height=\"29.7cm\""), $"first@56.9 59.0;last@{last} 59.0", true);
        Prints("columns that differ by less than a pixel", Flat(Table(Row("r", [.. Enumerable.Range(0, 9).Select(c => Text("c" + c))]), Default(4, "a") + Default(5, "b")), sizes + Column("a", "1.601cm") + Column("b", "1.622cm")), "c0@57.7 70.6;c1@103.1 70.6;c2@148.4 70.6;c3@193.8 70.6;c4@239.2 70.6;c5@285.2 70.6;c6@331.2 70.6;c7@377.1 70.6;c8@423.1 70.6");
        Prints("as wide as a page", Flat(Table(many, Default(9, "c")), sizes, "s:scale-to-X=\"1\" s:scale-to-Y=\"0\""), "r0c0@57.6 68.2;r49c8@482.4 758.8", true);
        Prints("where pages end at 130 percent", Flat(Table(many, Default(9, "c")), sizes, "s:scale-to=\"130%\""), "r0c0@58.1 74.8;r31c0@58.1 759.0|r32c0@58.1 74.8;r49c4@390.7 450.0|r0c5@58.1 74.8;r28c8@307.7 692.8|r35c5@58.1 141.0;r49c8@307.7 450.0", true);
    }

    void Shown()
    {
        var sizes = Column("c", "1.8cm") + Column("wide", "4cm") + Height("r", "0.6cm") + Look("w", "f:wrap-option=\"wrap\"") + Look("wb", "f:wrap-option=\"wrap\" s:vertical-align=\"bottom\"") + Look("s", "s:shrink-to-fit=\"true\"") + Look("f", "", "", "", "s:data-style-name=\"N1\"")
            + "<n:number-style s:name=\"N1\"><n:number n:decimal-places=\"2\" n:min-integer-digits=\"1\" n:grouping=\"true\"/></n:number-style>";
        double[] numbers = [0.1, 1.0 / 3, -2.0 / 3, 123456.789, 1234567890, 12345678901234, 1e15, 0.00012345, 0.0000123456, 1.5e-10, 1.23456789e20, 99999.99999, -0.00001];
        Prints("numbers in narrow and wide columns", Flat(Table(string.Concat(numbers.Select(n => Row("r", Value(n), Value(n), Value(n, "f")))), Default(1, "c") + Default(1, "wide") + Default(1, "c")), sizes), "0,1@92.9 70.6;0,1@206.3 70.6;0,10@251.8 70.6;0,3333333@59.5 87.6;0,333333333333333@128.4 87.6;0,33@251.8 87.6;-0,666667@61.8 104.5;-0,666666666666667@125.2 104.5;-0,67@248.4 104.5;123456,79@59.5 121.6;123456,789@167.4 121.6;###@254.5 121.6;1,235E+09@58.2 138.5;1234567890@164.6 138.5;###@254.5 138.5;1,235E+13@58.2 155.5;12345678901234@142.3 155.5;###@254.5 155.5;1E+15@77.6 172.4;1000000000000000@131.2 172.4;###@254.5 172.4;0,0001235@59.5 189.5;0,00012345@167.4 189.5;0,00@251.8 189.5;1,235E-05@60.6 206.4;0,0000123456@156.2 206.4;0,00@251.8 206.4;1,5E-10@71.8 223.4;1,5E-10@185.2 223.4;0,00@251.8 223.4;1,235E+20@58.2 240.4;1,23456789E+020@138.1 240.4;###@254.5 240.4;100000@73.4 257.4;99999,99999@161.8 257.4;###@254.5 257.4;-0,00001@67.3 274.3;-0,00001@180.7 274.3;0,00@251.8 274.3");
        // An array's empty cells and what a lookup finds in one show nothing, unlike what any other formula makes of them.
        string Zero(string formula, int rows = 0) => $"<t:table-cell t:formula=\"of:={formula}\"{(rows == 0 ? "" : $" t:number-matrix-columns-spanned=\"1\" t:number-matrix-rows-spanned=\"{rows}\"")} o:value-type=\"float\" o:value=\"0\"><x:p/></t:table-cell>";
        const string inArray = "<t:table-cell o:value-type=\"float\" o:value=\"0\"><x:p/></t:table-cell>", nothing = "<t:table-cell/>";
        Prints("formulas that give nothing", Flat(Table(Row("r", Value(1), nothing, Text("a")) + Row("r", Value(2), Value(7), Text("b")) + Row("r", Zero("[.B1:.B2]", 2), Zero("[.B1:.B1]+0", 1).Replace("<x:p/>", "<x:p>0</x:p>"), Text("c"))
            + Row("r", inArray.Replace("\"0\"><x:p/>", "\"7\"><x:p>7</x:p>"), Zero("VLOOKUP(1;[.A1:.B2];2;0)"), Text("d")) + Row("r", Zero("[.B1]"), Zero("LOG10([.A1])"), Text("e"))
            + Row("r", Zero("COM.MICROSOFT.CHOOSECOLS([.A1:.B2];2)", 2), Zero("LOOKUP(1;[.A1:.A2];[.B1:.B2])"), Text("f")) + Row("r", inArray.Replace("\"0\"><x:p/>", "\"7\"><x:p>7</x:p>"), Zero("IF([.A1]=1;[.B1])"), Text("g")) + Row("r", Zero("[.A1]+1").Replace("\"0\"><x:p/>", "\"2\"><x:p>2</x:p>")), Default(3, "c")), sizes), "1@101.1 70.6;a@159.7 70.6;2@101.1 87.6;7@152.1 87.6;b@159.7 87.6;0@152.1 104.5;c@159.7 104.5;7@101.1 121.5;d@159.7 121.5;0@101.1 138.5;0@152.1 138.5;e@159.7 138.5;f@159.7 155.5;7@101.1 172.5;0@152.1 172.5;g@159.7 172.5;2@101.1 189.4");
        // Days before 1900, whose numbers Excel does not have, and times before midnight.
        string Day(string look, string value, string type = "date") => $"<t:table-cell t:style-name=\"{look}\" o:value-type=\"{type}\" o:{(type == "float" ? "value" : type + "-value")}=\"{value}\"/>";
        var days = Look("day", "", "", "", "s:data-style-name=\"DD\"") + "<n:date-style s:name=\"DD\"><n:day-of-week n:style=\"long\"/><n:text> </n:text><n:day n:style=\"long\"/><n:text>.</n:text><n:month n:style=\"long\"/><n:text>.</n:text><n:year n:style=\"long\"/><n:text> </n:text><n:hours n:style=\"long\"/><n:text>:</n:text><n:minutes n:style=\"long\"/></n:date-style>"
            + Look("time", "", "", "", "s:data-style-name=\"TT\"") + "<n:time-style s:name=\"TT\"><n:hours n:style=\"long\"/><n:text>:</n:text><n:minutes n:style=\"long\"/></n:time-style>"
            + Look("hours", "", "", "", "s:data-style-name=\"TH\"") + "<n:time-style s:name=\"TH\" n:truncate-on-overflow=\"false\"><n:hours/><n:text>:</n:text><n:minutes n:style=\"long\"/></n:time-style>" + Column("broad", "6cm");
        string[] old = ["1899-12-30", "1899-12-30T18:00:00", "1899-12-29", "1899-12-29T06:30:00", "1850-02-28", "1582-10-15", "1582-10-04", "0800-12-25", "1900-01-01", "1900-02-28T12:00:00", "1900-03-01"];
        Prints("days before 1900", Flat(Table(string.Concat(old.Select(d => Row("r", Day("day", d), Day("time", d)))) + Row("r", Day("hours", "-PT12H00M00S", "time"), Day("time", "-PT06H00M00S", "time")) + Row("r", Day("day", "-0.5", "float"), Day("hours", "-2.25", "float")), Default(2, "broad")), sizes + days), "Samstag 30.12.1899 00:00@105.6 70.6;00:00@370.8 70.6;Samstag 30.12.1899 18:00@105.6 87.6;18:00@370.8 87.6;Freitag 29.12.1899 00:00@114.0 104.5;00:00@370.8 104.5;Freitag 29.12.1899 06:30@114.0 121.5;06:30@370.8 121.5;Donnerstag 28.02.1850 00:00@93.4 138.5;00:00@370.8 138.5;Freitag 15.10.1582 00:00@114.0 155.5;00:00@370.8 155.5;Montag 24.09.1582 00:00@111.8 172.5;00:00@370.8 172.5;Montag 21.12.0800 00:00@111.8 189.4;00:00@370.8 189.4;Montag 01.01.1900 00:00@111.8 206.4;00:00@370.8 206.4;Mittwoch 28.02.1900 12:00@105.7 223.4;12:00@370.8 223.4;Donnerstag 01.03.1900 00:00@93.4 240.4;00:00@370.8 240.4;-12:00@197.4 257.4;18:00@370.8 257.4;Freitag 29.12.1899 12:00@114.0 274.3;-54:00@367.5 274.3");
        Prints("logical values and errors", Flat(Table(Row("r", "<t:table-cell o:value-type=\"boolean\" o:boolean-value=\"true\"/>", "<t:table-cell t:formula=\"of:=NA()\" o:value-type=\"string\" o:string-value=\"\" calcext:value-type=\"error\"><x:p>#N/A</x:p></t:table-cell>", Text("a text")), Default(3, "wide")), sizes), "WAHR@138.6 70.6;#NV@263.2 70.6;a text@284.5 70.6");
        Prints("texts of several lines", Flat(Table(Row("r", Text("one\ntwo\nthree")) + Row("r", Text("four\nfive", "s")) + Row("r", Text("six seven eight nine ten eleven", "w")) + Row("r", Text("six seven eight nine ten eleven", "wb")) + Row("r", Text("last")), Default(1, "c")), sizes), "two@57.7 59.4;three@57.7 70.6;four@57.7 76.4;five@57.7 87.6;eight nine@57.7 93.4;ten eleven@57.7 104.5;eight nine@57.7 110.4;ten eleven@57.7 121.6;last@57.7 138.5");
        static string Date(string name, string parts, string more = "") => $"<n:date-style s:name=\"{name}\" {more}>{parts}</n:date-style>";
        const string day = "<n:day n:style=\"long\"/>", month = "<n:month n:style=\"long\"/>", year = "<n:year/>", full = "<n:year n:style=\"long\"/>", dash = "<n:text>/</n:text>", time = "<n:text> </n:text><n:hours/><n:text>:</n:text><n:minutes n:style=\"long\"/>";
        const string own = "n:automatic-order=\"true\"", system = "n:automatic-order=\"true\" n:format-source=\"language\"", word = "<n:month n:textual=\"true\"/>", weekday = "<n:day-of-week n:style=\"long\"/><n:text>, </n:text>";
        (string Name, string Style)[] dates =
        [
            ("literal", Date("D0", month + dash + day + dash + full)), ("own", Date("D1", month + dash + day + dash + year, own)), ("own, long", Date("D2", month + dash + day + dash + full, own)),
            ("system", Date("D3", month + dash + day + dash + year, system)), ("system, time", Date("D4", month + dash + day + dash + year + time, system)), ("in words", Date("D5", word + "<n:text> </n:text><n:day/><n:text>, </n:text>" + year, own)),
            ("weekday", Date("D6", weekday + word + "<n:text> </n:text><n:day/><n:text>, </n:text>" + full, own)), ("system, weekday", Date("D7", weekday + word + "<n:text> </n:text><n:day/><n:text>, </n:text>" + full, system)),
            ("English", Date("D8", month + dash + day + dash + year, system + " n:language=\"en\" n:country=\"US\"")), ("French", Date("D9", day + dash + month + dash + full, own + " n:language=\"fr\" n:country=\"FR\"")),
        ];
        // Those of the system have two digits for the year in LibreOffice's German; here they are the short date of the reader's language.
        Prints("dates", Flat(Table(string.Concat(dates.Select((d, i) => Row("r", Text(d.Name), $"<t:table-cell t:style-name=\"L{i}\" o:value-type=\"date\" o:date-value=\"2023-05-04T15:07:09\"/>"))), Default(2, "wide")),
            sizes + string.Concat(dates.Select(d => d.Style)) + string.Concat(dates.Select((_, i) => Look($"L{i}", "", "", "", $"s:data-style-name=\"D{i}\"")))), "literal@57.7 70.6;05/04/2023@232.6 70.6;own@57.7 87.6;04.05.23@243.7 87.6;own, long@57.7 104.5;04.05.2023@232.6 104.5;system@57.7 121.6;04.05.2023@232.6 121.6;system, time@57.7 138.5;04.05.2023 15:07@204.7 138.5;in words@57.7 155.5;4. Mai 23@241.4 155.5;weekday@57.7 172.4;Donnerstag, Mai 4, 2023@173.0 172.4;system, weekday@57.7 189.5;Donnerstag, 4. Mai 2023@173.0 189.5;English@57.7 206.4;5/4/23@254.8 206.4;French@57.7 223.4;04/05/2023@232.6 223.4");
        // Only dates whose parts are as long as in one of a language's own forms stand in its order.
        const string shortDay = "<n:day/>", shortMonth = "<n:month/>", name = "<n:month n:style=\"long\" n:textual=\"true\"/>";
        string[] forms = [shortMonth + dash + shortDay + dash + year, name + shortDay + full, name + day + full, word + shortDay + full, word + day, word + shortDay, month + dash + year, shortMonth + dash + year,
            "<n:day-of-week/>" + word + shortDay + year, "<n:day-of-week/>" + name + shortDay + full, "<n:day-of-week n:style=\"long\"/>" + name + shortDay + full, "<n:day-of-week/>" + word + shortDay + full,
            word + shortDay + full + time, month + dash + day + dash + year + time, shortMonth + dash + shortDay + dash + year + time + "<n:text>:</n:text><n:seconds n:style=\"long\"/>"];
        Prints("dates in one of the forms of a language", Flat(Table(string.Concat(forms.Select((_, i) => Row("r", $"<t:table-cell t:style-name=\"L{i}\" o:value-type=\"date\" o:date-value=\"2023-05-04T15:07:09\"/>"))), Default(1, "wide")),
            sizes + string.Concat(forms.Select((f, i) => Date($"D{i}", f, own))) + string.Concat(forms.Select((_, i) => Look($"L{i}", "", "", "", $"s:data-style-name=\"D{i}\"")))), "5/4/23@141.4 70.6;4. Mai 2023@117.0 87.6;Mai042023@119.8 104.5;4. Mai 2023@117.0 121.6;04.Mai@139.2 138.5;Mai4@147.5 155.5;05.23@144.1 172.4;5/23@149.8 189.5;Do, 4. Mai 23@109.7 206.4;Do, 4. Mai 2023@98.6 223.4;Donnerstag, 4. Mai 2023@59.6 240.4;DoMai42023@112.4 257.4;04.05.2023 15:07@91.3 274.3;05/04/23 15:07@102.5 291.4;04.05.2023 15:07:09@77.4 308.3");
        Prints("zeros that do not print", Flat(Table(Row("r", Value(0), Value(1), Value(0)), Default(3, "c")), sizes, "s:print=\"objects charts drawings\""), "1@152.3 70.6");
    }

    static Workbook Opened(byte[] file)
    {
        var book = Workbook.Open(file);
        book.Culture = Culture.Get("de-DE");
        return book;
    }

    static string Shows(Worksheet sheet, int row, int columns) => string.Join(' ', Enumerable.Range(0, columns).Select(c => sheet.Text(row, c, 100) is { Length: > 0 } text ? text : "-"));

    static string Said(Workbook book) => string.Join('|', Pages(book).Select(p => string.Join(';', p.Select(t => FormattableString.Invariant($"{t.Text}@{t.X:0} {t.Y:0}")))));

    /// <summary>The values a file gives stand until something changes, those it does not give are found when it is opened.</summary>
    void Kept()
    {
        static string Formula(string formula, string? value = null) => $"<t:table-cell t:formula=\"of:={formula}\"{(value == null ? "" : $" o:value-type=\"float\" o:value=\"{value}\"")}/>";
        const string rule = "<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address=\"S.A1:S.C1\"><calcext:condition calcext:apply-style-name=\"Default\" calcext:value=\"&gt;[.$A$1]\" calcext:base-cell-address=\"S.A1\"/></calcext:conditional-format></calcext:conditional-formats>";
        var kept = Table(Row(null, Value(1), Formula("[.A1]+1", "7"), Formula("[.B1]*2")) + rule, Default(3));
        using (var book = Opened(Flat(kept)))
        {
            Is("values of the file", "1 7 14", Shows(book.Sheets[0], 0, 3));
            Is("pages with a conditional format", 1, book.Pages().Count);
            Is("values after drawing", "1 7 14", Shows(book.Sheets[0], 0, 3));
            book.Sheets[0].SetValue(0, 0, 10);
            book.Calculate();
            Is("values after a change", "10 11 22", Shows(book.Sheets[0], 0, 3));
        }
        using (var book = Opened(Flat(Table(Row(null, Value(3), Formula("[.A1]*2", "0"), Formula("[.A1]*3", "0")), Default(3)))))
            Is("formulas that all say 0", "3 6 9", Shows(book.Sheets[0], 0, 3));
        using (var book = Opened(Flat(Table(Row(null, Value(3), Formula("[.A1]*2", "0")), Default(2)))))
            Is("one formula that says 0", "3 0", Shows(book.Sheets[0], 0, 2));
        // In a file of this engine a formula without a value is one nobody has calculated, and stays so when the file is saved again.
        using (var book = Opened(Flat(kept, generator: "FreeSlate")))
        {
            Is("a formula nobody calculated", "1 7 -", Shows(book.Sheets[0], 0, 3));
            book.CalculationMode = CalculationMode.Manual;
            book.Sheets[0].SetValue(1, 0, 5);
            using var again = Opened(book.ToArray(WorkbookFormat.OpenDocument));
            Is("a formula nobody calculated, saved again", "1 7 -", Shows(again.Sheets[0], 0, 3));
        }
        // Fonts are the families their declarations name; Excel takes the declaration's own name for one.
        foreach (var (generator, font) in new[] { ("Other/1.0", "Arial"), ("MicrosoftOffice/16.0 MicrosoftExcel", "Arial1") })
        {
            using var book = Opened(Flat(Table(Row(null, Text("a"))), generator: generator));
            Is("the font of a file by " + generator, font, book.Sheets[0].Style(0, 0).Font.Name);
        }
        // A column counts the digits of the default font also where only its kind tells how wide they are.
        using (var book = Opened(Flat(Table(Row(null, Text("a")), Default(1, "c")), Column("c", "0.889in"), font: "s:name=\"F\" v:font-family=\"No Such Font\" s:font-family-generic=\"modern\" s:font-pitch=\"fixed\"")))
            Is("digits in a column", 10, (int)Math.Round(book.Sheets[0].ColumnWidth(0)));
    }

    /// <summary>What is said of paper and of how cells look comes back from files saved again, and Excel's files keep Excel's rules.</summary>
    void Saved()
    {
        var sizes = Column("c", "2.5cm") + Height("r", "0.6cm") + Look("L", "", "", "", "s:data-style-name=\"D\"")
            + "<n:date-style s:name=\"D\" n:automatic-order=\"true\"><n:month n:textual=\"true\"/><n:text> </n:text><n:day/><n:text>, </n:text><n:year/></n:date-style>";
        const string date = "<t:table-cell t:style-name=\"L\" o:value-type=\"date\" o:date-value=\"2023-05-04\"/>";
        var file = Flat(Table(Row("r", Text("a"), date, Value(0)), Default(3, "c"), "A") + Table(Row("r", Text("b")), Default(1, "c"), "B", "t:style-name=\"ta\" t:print=\"false\""), sizes,
            page: "s:print=\"objects\" s:table-centering=\"both\"", size: "f:page-width=\"40cm\" f:page-height=\"13cm\"");
        using (var book = Opened(file))
        {
            var (before, size) = (Said(book), book.Pages()[0].Width);
            Is("what prints of it", "a@462 189;4. Mai 23@560 189", before);
            Is("paper of 40 centimeters", 1133.9, Math.Round(size, 1));
            Is("sheets that print", "True False", string.Join(' ', book.Sheets.Select(s => s.IsPrinted)));
            Is("cells in the window", "a 4. Mai 23 0", Shows(book.Sheets[0], 0, 3));
            // Changed and saved in the file it came from, and written anew.
            book.Sheets[0].SetValue(3, 0, "more");
            using (var again = Opened(book.ToArray(WorkbookFormat.OpenDocument)))
            {
                Is("saved again", Said(book), Said(again));
                Is("sheets that print, saved again", "True False", string.Join(' ', again.Sheets.Select(s => s.IsPrinted)));
            }
            using (var other = Opened(book.ToArray(WorkbookFormat.OpenXml)))
            using (var back = Opened(other.ToArray(WorkbookFormat.OpenDocument)))
            {
                foreach (var (what, one) in new[] { ("as .xlsx", other), ("back from .xlsx", back) })
                {
                    Is("sheets that print, " + what, "True False", string.Join(' ', one.Sheets.Select(s => s.IsPrinted)));
                    Is("paper of 40 centimeters, " + what, 1133.9, Math.Round(one.Pages()[0].Width, 1));
                }
            }
            Is("a copy of a sheet that does not print", false, book.CopySheet(book.Sheets[1]).IsPrinted);
            book.Sheets[1].IsPrinted = true;
            Is("a sheet that prints after all", "True True False", string.Join(' ', book.Sheets.Select(s => s.IsPrinted)));
        }
        // Zeros that are hidden in one sheet alone.
        using (var book = Workbook.Create("One", "Two"))
        {
            book.Sheets[0].SetValue(0, 0, 0);
            book.Sheets[1].SetValue(0, 0, 0);
            book.Sheets[0].View = book.Sheets[0].View with { Zeros = false };
            using var again = Opened(book.ToArray(WorkbookFormat.OpenDocument));
            Is("zeros in the first sheet and in the second", "- 0", Shows(again.Sheets[0], 0, 1) + " " + Shows(again.Sheets[1], 0, 1));
        }
        // Notes that show are printed where they stand, also where the file says nothing of the page.
        using (var book = Opened(Flat(Table(Row("r", Text("a")), Default(1, "c"), more: ""), sizes)))
        {
            Is("notes of a table without a page", PrintedNotes.AsDisplayed, book.Sheets[0].PageSetup.Notes);
            book.Sheets[0].PageSetup = book.Sheets[0].PageSetup with { Header = new PageText(Center: "Head") };
            using var again = Opened(book.ToArray(WorkbookFormat.OpenDocument));
            Is("notes of a table without a page, saved with a header", "AsDisplayed Head", $"{again.Sheets[0].PageSetup.Notes} {again.Sheets[0].PageSetup.Header.Center}");
        }
        // Files of Excel and of this engine print as the same workbook does that comes from Excel's own format.
        foreach (var generator in new[] { "MicrosoftOffice/16.0 MicrosoftExcel", "FreeSlate" })
        {
            using var book = Opened(Flat(Table(Row("r", Text("a"), Value(1234567.891), Text("up", "up")), Default(3, "c")), sizes + Look("up", "s:rotation-angle=\"45\""), generator: generator));
            using var same = Opened(book.ToArray(WorkbookFormat.OpenXml));
            Is("pages of a file by " + generator, Said(same), Said(book));
        }
    }
}
