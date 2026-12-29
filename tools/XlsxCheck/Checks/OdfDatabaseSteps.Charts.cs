using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Odf;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Databases;

namespace XlsxCheck.Checks;

// Charts in reports: a small report within the report, whose one row of fields becomes one for each row its own query gives. What is wanted here is what
// LibreOffice 26.8 made of the same reports, where nothing else is said.
public sealed partial class OdfDatabaseSteps
{
    const string Sums = "SELECT \"Region\", SUM(\"Amount\") AS \"Sum\" FROM \"Sales\" GROUP BY \"Region\" ORDER BY \"Region\"";

    /// <summary>The document of a chart as the report designer keeps it.</summary>
    /// <param name="source">The attributes that say what it asks.</param>
    /// <param name="fields">The columns its points are named by and that its numbers come from.</param>
    static byte[] Drawn(string source, params string[] fields)
    {
        static string Cell(string field, bool isName) => $"<table:table-cell office:value-type=\"{(isName ? "string" : "float")}\"><text:p><rpt:formatted-text rpt:formula=\"field:[{field}]\"><rpt:report-element><rpt:report-component/></rpt:report-element></rpt:formatted-text></text:p></table:table-cell>";
        static char Column(int number) => (char)('A' + number);
        return Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-content {Names} office:version=\"1.3\"><office:automatic-styles><style:style style:name=\"ch1\" style:family=\"chart\"><style:graphic-properties draw:stroke=\"none\"/></style:style>"
            + $"<style:style style:name=\"ch2\" style:family=\"chart\"><style:graphic-properties draw:fill-color=\"#004586\"/></style:style><style:style style:name=\"ch3\" style:family=\"chart\"><style:chart-properties chart:display-label=\"true\"/></style:style>"
            + $"<style:style style:name=\"ch4\" style:family=\"chart\"><style:chart-properties chart:auto-position=\"true\" chart:auto-size=\"true\"/></style:style></office:automatic-styles><office:body><office:report {source} office:mimetype=\"application/vnd.oasis.opendocument.chart\">"
            + "<chart:chart svg:width=\"9cm\" svg:height=\"6cm\" chart:class=\"chart:bar\" chart:style-name=\"ch1\"><chart:plot-area chart:style-name=\"ch4\" svg:x=\"0.18cm\" svg:y=\"0.12cm\" svg:width=\"8.64cm\" svg:height=\"5.76cm\"><chart:coordinate-region svg:x=\"3cm\" svg:y=\"1cm\" svg:width=\"5cm\" svg:height=\"2cm\"/>"
            + "<chart:axis chart:dimension=\"x\" chart:name=\"primary-x\" chart:style-name=\"ch3\"><chart:categories table:cell-range-address=\"local-table.$A$2:.$A$65535\"/></chart:axis>"
            + "<chart:axis chart:dimension=\"y\" chart:name=\"primary-y\" chart:style-name=\"ch3\"/>" + string.Concat(fields.Skip(1).Select((_, i) => $"<chart:series chart:style-name=\"ch2\" chart:values-cell-range-address=\"local-table.${Column(i + 1)}$2:.${Column(i + 1)}$65535\" "
                + $"chart:label-cell-address=\"local-table.${Column(i + 1)}$1\" chart:class=\"chart:bar\"><chart:data-point chart:repeated=\"3\"/></chart:series>")) + "</chart:plot-area><rpt:detail><table:table table:name=\"local-table\"><table:table-header-columns>"
            + $"<table:table-column/></table:table-header-columns><table:table-columns><table:table-column table:number-columns-repeated=\"{fields.Length - 1}\"/></table:table-columns><table:table-header-rows><table:table-row><table:table-cell><text:p/></table:table-cell>"
            + string.Concat(fields.Skip(1).Select((f, i) => $"<table:table-cell office:value-type=\"string\"><text:p>{f}</text:p><draw:g><svg:desc>local-table.${Column(i + 1)}$1</svg:desc></draw:g></table:table-cell>"))
            + $"</table:table-row></table:table-header-rows><table:table-rows><table:table-row>{string.Concat(fields.Select((f, i) => Cell(f, i == 0)))}</table:table-row><draw:g><svg:desc/></draw:g></table:table-rows></table:table></rpt:detail></chart:chart></office:report></office:body></office:document-content>");
    }

    /// <summary>A section with a chart beside a label.</summary>
    /// <param name="ties">Fields of the report and those of the chart they tie, each pair with a sign of equality between, or one name for both.</param>
    static string Charted(string name, string label, params string[] ties) => Part(name, 1, $"<table:table-row table:style-name=\"ro\"><table:table-cell><text:p><rpt:sub-document>"
        + (ties.Length > 0 ? $"<rpt:master-detail-fields>{string.Concat(ties.Select(t => t.Split('=') is [var one, var other] ? $"<rpt:master-detail-field rpt:master=\"{one}\" rpt:detail=\"{other}\"/>" : $"<rpt:master-detail-field rpt:master=\"{t}\"/>"))}</rpt:master-detail-fields>" : "")
        + $"<rpt:report-element>{When("rpt:1=2")}<rpt:report-component draw:name=\"Chart\"/></rpt:report-element><draw:frame text:anchor-type=\"paragraph\" draw:name=\"Object 1\" svg:width=\"9cm\" svg:height=\"6cm\" svg:x=\"0cm\" svg:y=\"1cm\">"
        + "<draw:object-ole xlink:href=\"./Object 1\" xlink:type=\"simple\"/><draw:image xlink:href=\"./Pictures/Object 1\" xlink:type=\"simple\"/></draw:frame></rpt:sub-document>"
        + $"<rpt:fixed-content><text:p>{label}</text:p></rpt:fixed-content></text:p></table:table-cell></table:table-row>");

    /// <summary>A database with a report of these sections and a chart, in German.</summary>
    static Database Charting(string sections, byte[] chart, string type = "text", params (string Name, byte[] Bytes)[] others)
    {
        var book = Workbook.Open(Hsql(Sold, $"<db:reports><db:component db:name=\"R\" xlink:href=\"reports/Obj1\"/></db:reports><db:queries><db:query db:name=\"Sums\" db:command=\"{Xml(Sums)}\"/></db:queries>", "",
            [("reports/Obj1/content.xml", Design(sections, type: type)), ("reports/Obj1/Object 1/content.xml", chart), .. others]));
        book.Culture = Culture.Get("de-DE");
        return book.Database!;
    }

    /// <summary>The charts of a printed report: the rows of each, and what its names and numbers are said to be.</summary>
    static string Charts(Database data, bool isSheet = false)
    {
        using var package = OdfPackage.Open(data.Reports[0].Written(isSheet));
        var made = new List<string>();
        foreach (var held in new[] { "content.xml", "styles.xml" }.SelectMany(p => OdfPackage.Xml(package.Read(p)).Descendants(OdfNs.Draw + "object")))
        {
            var chart = OdfPackage.Xml(package.Read(((string)held.Attribute(OdfNs.XLink + "href")!)[2..] + "/content.xml")).Root!.Element(OdfNs.Office + "body")!.Element(OdfNs.Office + "chart")!.Element(OdfNs.Chart + "chart")!;
            var rows = chart.Element(OdfNs.Table + "table")!.Elements(OdfNs.Table + "table-rows").Elements().Select(r => string.Join("|", r.Elements().Select(c => (string?)c.Attribute(OdfNs.Office + "value") ?? "'" + c.Value)));
            made.Add($"{string.Join("/", rows)} {string.Join(" ", chart.Descendants().Attributes().Where(a => a.Name.LocalName is "cell-range-address" or "values-cell-range-address").Select(a => a.Value[12..]))}");
        }
        return string.Join(" + ", made);
    }

    /// <summary>What charts in reports show, and which are not shown.</summary>
    void ReportCharts()
    {
        const string Asked = "rpt:command-type=\"query\" rpt:command=\"Sums\"", Table = "rpt:command-type=\"table\" rpt:command=\"Sales\"";
        const string Whole = "'North|1234.75/'South|7.5 $A$2:.$A$3 $B$2:.$B$3", ByGroup = "'North|1234.75 $A$2:.$A$2 $B$2:.$B$2 + 'South|7.5 $A$2:.$A$2 $B$2:.$B$2";
        static string Statement(string statement) => $"rpt:command=\"{Xml(statement)}\"";
        static string ByRegion(params string[] ties) => Group("Region", Part("detail", "=field:[ID]") + Charted("group-footer", "End", ties));
        static string Alone(string source, params string[] fields) => Charts(Charting(Charted("report-header", "All"), Drawn(source, fields)));

        var data = Charting(Part("detail", "=field:[ID]") + Charted("report-footer", "All"), Drawn(Asked, "Region", "Sum"));
        Is("a chart in a report has the rows of its query", Whole, Charts(data));
        using (var text = data.Reports[0].OpenText())
        {
            var chart = OdfPackage.Xml(Files(text.ToArray())["word/charts/chart1.xml"]).Root!;
            Is("in the opened text it is a chart like others", "North, South: 1234.75, 7.5", string.Join(": ", new[] { "cat", "val" }.Select(n => string.Join(", ", chart.Descendants().First(e => e.Name.LocalName == n).Descendants().Where(e => e.Name.LocalName == "v").Select(e => e.Value)))));
            // Its axes take what room their words need now, whatever they took in the designer.
            Is("its plot is as large as the words beside it let it be", ("outer", "0.02,0.02,0.96,0.96"), ((string?)Said("layoutTarget") ?? "outer", string.Join(",", "xywh".Select(n => Math.Round((double)Said(n.ToString())!, 3).ToString(CultureInfo.InvariantCulture)))));
            XAttribute? Said(string name) => chart.Descendants().First(e => e.Name.LocalName == "plotArea").Descendants().FirstOrDefault(e => e.Name.LocalName == name)?.Attribute("val");
            Is("and it is drawn, below the row it stands in", " || North South", string.Join(" || ", Pieces<MarkupItem>(text).Select(p => string.Join(' ', new[] { "North", "South" }.Where(n => p.Exists(i => i.Html.Contains(n, StringComparison.Ordinal)))))));
        }
        Is("in a group it has the rows of the group", ByGroup, Charts(Charting(ByRegion("Region=Region"), Drawn(Asked, "Region", "Sum"))));
        Is("and so in a header that each page of a group repeats", ByGroup,
            Charts(Charting(Group("Region", Charted("group-header", "Begin", "Region").Replace("<rpt:group-header>", "<rpt:group-header rpt:repeat-section=\"true\">", StringComparison.Ordinal) + Part("detail", "=field:[ID]")), Drawn(Asked, "Region", "Sum"))));
        Is("one name is that of both fields", ByGroup, Charts(Charting(ByRegion("Region"), Drawn(Asked, "Region", "Sum"))));
        Is("a function of the report may tie it", ByGroup, Charts(Charting(Function("Own", "rpt:[Region]") + ByRegion("Own=Region"), Drawn(Asked, "Region", "Sum"))));
        Is("its statement may ask for the group", "'2|1234.5/'1|0.25 $A$2:.$A$3 $B$2:.$B$3 + '1|7.5 $A$2:.$A$2 $B$2:.$B$2",
            Charts(Charting(ByRegion("Region=r"), Drawn(Statement("SELECT \"Month\", SUM(\"Amount\") AS \"Sum\" FROM \"Sales\" WHERE \"Region\" = :r GROUP BY \"Month\""), "Month", "Sum"))));
        Is("a field the report does not have ties nothing", $"{Whole} + {Whole}", Charts(Charting(ByRegion("Nothing=Region"), Drawn(Asked, "Region", "Sum"))));
        Is("a chart tied by something it does not have is not shown", "", Charts(Charting(ByRegion("Region=Nothing"), Drawn(Asked, "Region", "Sum"))));
        Is("nor one that asks for something nothing gives", "", Charts(Charting(ByRegion(), Drawn(Statement("SELECT * FROM \"Sales\" WHERE \"Region\" = :r"), "ID", "Amount"))));
        var gone = Charting(Part("detail", "=field:[ID]") + Charted("report-footer", "All"), Drawn(Statement("SELECT * FROM \"Nowhere\""), "Region", "Sum"));
        Is("nor one of a table there is not, and the rest is printed", ("", "<//>[1/2/3/4]<//>[All]"), (Charts(gone), Printed(gone)));
        Is("a filter of its own", "'1|10.5/'3|0.25/'4|-3 $A$2:.$A$4 $B$2:.$B$4", Alone(Table + " rpt:filter=\"&quot;Month&quot; = 1\"", "ID", "Amount"));
        Is("a chart without rows", " $A$2:.$A$2 $B$2:.$B$2", Alone("rpt:command-type=\"table\" rpt:command=\"None\"", "ID", "Region"));
        Is("and one that asks for nothing", " $A$2:.$A$2 $B$2:.$B$2", Alone("", "", "Column 1"));
        Is("texts and empty values are no numbers", "'1|10.5|NaN|43868/'2|1234.5|NaN|1/'3|0.25|NaN|NaN/'4|-3|NaN|NaN $A$2:.$A$5 $B$2:.$B$5 $C$2:.$C$5 $D$2:.$D$5", Alone(Table, "ID", "Amount", "Region", "Day"));
        // LibreOffice writes every number that names a point as the day of that number: 1 as 31.12.1899.
        Is("what names a point is written in the language of the workbook", "'07.02.2020 '04.03.2021 05:06 '13:45:10 'WAHR '10,5 '1234567,891 '",
            string.Join(" ", new[] { ("Day", 1), ("Moment", 1), ("Clock", 1), ("Paid", 1), ("Amount", 1), ("Rate", 2), ("Day", 3) }.Select(f => Alone($"{Table} rpt:filter=\"&quot;ID&quot; = {f.Item2}\"", f.Item1, "ID").Split('|')[0])));
        Is("in a report that is a workbook", Whole, Charts(data, isSheet: true));
        using (var book = data.Reports[0].OpenSheet())
            Is("there it hangs on its sheet", 1, book.Sheets[0].Charts.Count());

        // A chart that is none of the report designer's has its numbers with it; LibreOffice prints a sign in its place.
        static byte[] With(string rows, string name = "chart") => Encoding.UTF8.GetBytes($"<office:document-content {Names}><office:body><office:{name}><chart:chart chart:class=\"chart:bar\"><chart:plot-area><chart:series chart:values-cell-range-address=\"local-table.$B$2:.$B$2\"/>"
            + $"</chart:plot-area><table:table table:name=\"local-table\"><table:table-rows>{rows}</table:table-rows></table:table></chart:chart></office:{name}></office:body></office:document-content>");
        const string Row = "<table:table-row><table:table-cell><text:p>one</text:p></table:table-cell><table:table-cell office:value=\"5\"><text:p>5</text:p></table:table-cell></table:table-row>";
        Is("a chart with numbers of its own keeps them", "'one|5 $B$2:.$B$2", Charts(Charting(Charted("report-header", "All"), With(Row))));
        Is("what is no chart is not shown", "", Charts(Charting(Charted("report-header", "All"), With(Row, "text"))));
        Is("nor one that is missing", "<//>[All]", Printed(Reporting(Design(Charted("report-header", "All")))));

        var whole = Drawn(Asked, "Region", "Sum");
        var cut = Enumerable.Range(0, whole.Length / 97).Select(i => Printed(Charting(Charted("report-header", "All"), whole[..(i * 97)]))).Distinct();
        Is("one cut anywhere is left out", "<//>[All]", string.Join(" or ", cut));
        var endless = Statement($"SELECT * FROM {string.Join(", ", Enumerable.Range(0, 30).Select(i => $"\"Sales\" \"S{i}\""))}");
        Is("a chart whose statement has no end", "", Alone(endless, "ID", "Amount"));
    }
}
