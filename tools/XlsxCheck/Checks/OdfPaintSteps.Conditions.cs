using System.Globalization;
using System.Net;

namespace XlsxCheck.Checks;

public sealed partial class OdfPaintSteps
{
    const string Empty = "<t:table-cell/>", Error = "<t:table-cell t:formula=\"of:=NA()\" o:value-type=\"string\" o:string-value=\"\" calcext:value-type=\"error\"><x:p>#N/A</x:p></t:table-cell>",
        True = "<t:table-cell o:value-type=\"boolean\" o:boolean-value=\"true\"/>", Nothing = "<t:table-cell t:formula=\"of:=&quot;&quot;\" o:value-type=\"string\" o:string-value=\"\"><x:p/></t:table-cell>";

    static string Counted(double value) => string.Create(CultureInfo.InvariantCulture, $"<t:table-cell o:value-type=\"float\" o:value=\"{value}\"/>");

    static string Text(string text) => $"<t:table-cell o:value-type=\"string\"><x:p>{text}</x:p></t:table-cell>";

    static string Sized(string name, double mm, bool row = false) => string.Create(CultureInfo.InvariantCulture, $"<s:style s:name=\"{name}\" s:family=\"table-{(row ? "row" : "column")}\"><s:table-{(row ? "row" : "column")}-properties ")
        + string.Create(CultureInfo.InvariantCulture, $"{(row ? $"s:row-height=\"{mm}mm\" s:use-optimal-row-height=\"false\"" : $"s:column-width=\"{mm}mm\"")}/></s:style>");

    static string Column(int column) => ((char)('A' + column)).ToString();

    /// <summary>A sheet whose columns each hold the same cells under a rule of their own, five millimeters high; cells behind them for the rules to read.</summary>
    static byte[] Ruled(IReadOnlyList<string> rules, IReadOnlyList<string[]> cells, double width, string styles = "", string common = "", string beside = "")
    {
        var rows = Enumerable.Range(0, cells.Max(c => c.Length)).Select(r => $"<t:table-row t:style-name=\"r\">{string.Concat(rules.Select((_, c) => cells[c % cells.Count][r]))}{(r == 0 ? beside : "")}</t:table-row>");
        var told = string.Concat(rules.Select((rule, c) => $"<calcext:conditional-format calcext:target-range-address=\"S.{Column(c)}1:S.{Column(c)}{cells[c % cells.Count].Length}\">{rule.Replace("@", $"S.{Column(c)}1", StringComparison.Ordinal)}</calcext:conditional-format>"));
        return Whole("spreadsheet", $"<o:spreadsheet><t:table t:name=\"S\" t:style-name=\"ta\"><t:table-column t:style-name=\"c\" t:number-columns-repeated=\"{rules.Count + 3}\"/>{string.Concat(rows)}<calcext:conditional-formats>{told}</calcext:conditional-formats></t:table></o:spreadsheet>",
            Sized("c", width) + Sized("r", 5, row: true) + styles, "<s:default-style s:family=\"table-cell\"/><s:style s:name=\"Default\" s:family=\"table-cell\"/><s:style s:name=\"Hit\" s:family=\"table-cell\" s:parent-style-name=\"Default\"><s:table-cell-properties f:background-color=\"#99ff99\"/></s:style>" + common);
    }

    static string When(string condition, string style = "Hit") => $"<calcext:condition calcext:apply-style-name=\"{style}\" calcext:value=\"{WebUtility.HtmlEncode(condition)}\" calcext:base-cell-address=\"@\"/>";

    static string Middles(int columns, int rows, double width, double at = 0.5) => string.Join(' ', Enumerable.Range(0, rows).SelectMany(r => Enumerable.Range(0, columns).Select(c => string.Create(CultureInfo.InvariantCulture, $"{(c + at) * width:0.##},{r * 5 + 1}"))));

    /// <summary>Which cells the rules of conditional formats pick, and what colors, bars and scales give them, in the sheets of LibreOffice.</summary>
    void Conditions()
    {
        // Numbers are held against numbers, texts against texts; empty cells and errors are 0, and only "is not" picks what is of another kind.
        string[] kinds = [Counted(5), Counted(0), Text("abc"), Empty, True, Error, Nothing];
        Shows("Cells picked by a number", "fods", Ruled([.. new[] { ">1", "<1", "=0", "!=5", "between(6,0)", "not-between(1,6)", "=[.$L$1]", "=[.$M$1]", "<=TRUE()" }.Select(c => When("cell-content()" + c).Replace("cell-content()between", "cell-content-is-between").Replace("cell-content()not-between", "cell-content-is-not-between"))],
            [kinds], 8, beside: Empty + Empty + Error), Middles(9, 7, 8), "ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff");
        Shows("Cells picked by a text or their place among others", "fods", Ruled([.. new[] { "=\"abc\"", "!=\"abc\"", ">\"abb\"", "=\"\"", "top-elements(2)", "bottom-percent(30)", "above-average", "below-equal-average", "duplicate", "unique" }.Select(c => When(c is ['=' or '!' or '>', ..] ? "cell-content()" + c : c))],
            [kinds], 8), Middles(10, 7, 8), "ffffff ffffff ffffff ffffff 99ff99 ffffff 99ff99 ffffff ffffff 99ff99 ffffff ffffff ffffff ffffff ffffff 99ff99 ffffff 99ff99 99ff99 ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff 99ff99 ffffff ffffff ffffff ffffff ffffff 99ff99 ffffff 99ff99 99ff99 ffffff ffffff ffffff ffffff ffffff 99ff99 ffffff ffffff 99ff99 ffffff 99ff99 ffffff ffffff ffffff ffffff ffffff 99ff99 ffffff 99ff99 99ff99 ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff");

        // Of several formats for a cell the first counts whose rule holds; a scale goes before a ground.
        var scale = "<calcext:color-scale><calcext:color-scale-entry calcext:value=\"0\" calcext:type=\"minimum\" calcext:color=\"#ff0000\"/><calcext:color-scale-entry calcext:value=\"0\" calcext:type=\"maximum\" calcext:color=\"#0000ff\"/></calcext:color-scale>";
        string[] numbers = [Counted(0), Counted(4), Counted(5), Counted(6), Counted(10), Empty];
        const string plain = "<s:style s:name=\"None\" s:family=\"table-cell\" s:parent-style-name=\"Default\"/><s:style s:name=\"Clear\" s:family=\"table-cell\" s:parent-style-name=\"Default\"><s:table-cell-properties f:background-color=\"transparent\"/></s:style>";
        Shows("The first rule that holds", "fods", Ruled([When("cell-content()>4", "None") + When("cell-content()>3"), When("cell-content()>4") + scale, scale + When("cell-content()>4"), When("cell-content()>4", "Clear")], [numbers], 20, common: plain), Middles(4, 6, 20), "ffffff ff0000 ff0000 ffffff ffffff 990066 990066 ffffff ffffff 80007f 80007f ffffff ffffff 660099 660099 ffffff ffffff 0000ff 0000ff ffffff ffffff ffffff ffffff ffffff");

        // Scales: the first and the last limit say what lies between them; where they are the wrong way round nothing has a color.
        static string Limits(params (string Type, string Value, string Color)[] limits) => $"<calcext:color-scale>{string.Concat(limits.Select(l => $"<calcext:color-scale-entry calcext:value=\"{l.Value}\" calcext:type=\"{l.Type}\" calcext:color=\"{l.Color}\"/>"))}</calcext:color-scale>";
        Shows("Scales with odd limits", "fods", Ruled([Limits(("number", "2", "#ff0000"), ("number", "8", "#0000ff")), Limits(("number", "8", "#ff0000"), ("number", "2", "#0000ff")), Limits(("number", "5", "#ff0000"), ("number", "5", "#00ff00"), ("number", "5", "#0000ff")),
            Limits(("number", "0", "#ff0000"), ("percentile", "50", "#00ff00"), ("maximum", "0", "#0000ff")), Limits(("minimum", "0", "#ff0000"), ("percent", "90", "#00ff00"), ("maximum", "0", "#0000ff")), Limits(("formula", "[.$A$2]", "#ff0000"), ("number", "10", "#0000ff"))], [numbers], 14), Middles(6, 6, 14), "ff0000 ffffff ff0000 ff0000 ff0000 ff0000 aa0055 ffffff ff0000 33cc00 8e7100 ff0000 80007f ffffff ff0000 00ff00 728d00 d5002a 5500aa ffffff 0000ff 00cc33 55aa00 aa0055 0000ff ffffff 0000ff 0000ff 0000ff 0000ff ffffff ffffff ffffff ffffff ffffff ffffff");

        // Bars: the axis lies where 0 does, each side by its own largest value.
        static string Bar(string more = "", string from = "auto-minimum", string to = "auto-maximum") => $"<calcext:data-bar {more} calcext:gradient=\"false\" calcext:axis-color=\"#000000\" calcext:positive-color=\"#00ff00\" calcext:negative-color=\"#ff00ff\"><calcext:formatting-entry calcext:value=\"0\" calcext:type=\"{from}\"/><calcext:formatting-entry calcext:value=\"0\" calcext:type=\"{to}\"/></calcext:data-bar>";
        string[] both = [Counted(-50), Counted(-10), Counted(0), Counted(20), Counted(100)];
        Shows("Bars", "fods", Ruled([Bar(), Bar("calcext:axis-position=\"middle\""), Bar("calcext:axis-position=\"none\"")], [both], 30, "<s:style s:name=\"tiny\" s:family=\"table-cell\"/>"),
            string.Join(' ', Enumerable.Range(0, 5).SelectMany(r => Enumerable.Range(0, 3).SelectMany(c => new[] { 1, 6, 11, 13, 17, 24, 29 }.Select(x => $"{c * 30 + x},{r * 5 + 1}")))), "ff00ff ff00ff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ff00ff ff00ff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ff00ff ff00ff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff ffffff 00ff00 00ff00 ffffff ffffff ffffff ffffff ffffff ffffff ffffff 00ff00 00ff00 ffffff ffffff ffffff ffffff ffffff ffffff ffffff 00ff00 ffffff ffffff 00ff00 00ff00 00ff00 00ff00 ffffff ffffff ffffff ffffff ffffff 00ff00 00ff00 00ff00 00ff00 00ff00 ffffff ffffff ffffff ffffff 00ff00 00ff00 00ff00 00ff00 00ff00 00ff00 00ff00 00ff00 00ff00 00ff00");
    }
}
