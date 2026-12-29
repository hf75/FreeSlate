using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Odf;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Databases;

namespace XlsxCheck.Checks;

// Reports: what becomes of a design and of rows. What is wanted here is what LibreOffice 26.8 made of the same reports, where nothing else is said.
public sealed partial class OdfDatabaseSteps
{
    // ---------------------------------------------------------------- designs of reports

    const string Sold = """
        SET DATABASE COLLATION "Latin1_General"
        CREATE SCHEMA PUBLIC AUTHORIZATION DBA
        CREATE MEMORY TABLE "Sales"("ID" INTEGER NOT NULL PRIMARY KEY,"Region" VARCHAR(50),"Month" INTEGER,"Amount" DECIMAL(10,2),"Day" DATE,"Clock" TIME,"Moment" TIMESTAMP,"Paid" BOOLEAN,"Rate" DOUBLE)
        CREATE MEMORY TABLE "Things"("ID" INTEGER NOT NULL PRIMARY KEY,"Look" LONGVARBINARY)
        CREATE MEMORY TABLE "None"("ID" INTEGER NOT NULL PRIMARY KEY,"Region" VARCHAR(50))
        CREATE USER SA PASSWORD ""
        GRANT DBA TO SA
        SET SCHEMA PUBLIC
        INSERT INTO "Sales" VALUES(1,'South',1,10.50,'2020-02-07','13:45:10','2021-03-04 05:06:07',TRUE,0.125)
        INSERT INTO "Sales" VALUES(2,'North',2,1234.50,'1899-12-31',NULL,NULL,FALSE,1234567.891)
        INSERT INTO "Sales" VALUES(3,'North',1,0.25,NULL,NULL,NULL,NULL,0)
        INSERT INTO "Sales" VALUES(4,'South',1,-3.00,NULL,NULL,NULL,TRUE,NULL)

        """;

    const string ReportStyles = "<number:number-style style:name=\"N2\"><number:number number:decimal-places=\"2\" number:min-integer-digits=\"1\" number:grouping=\"true\"/></number:number-style>"
        + "<number:date-style style:name=\"N37\"><number:day number:style=\"long\"/><number:text>.</number:text><number:month number:style=\"long\"/><number:text>.</number:text><number:year number:style=\"long\"/></number:date-style>"
        + "<number:text-style style:name=\"N100\"><number:text-content/></number:text-style><number:boolean-style style:name=\"N99\"><number:boolean/></number:boolean-style>"
        + "<number:percentage-style style:name=\"N10\"><number:number number:decimal-places=\"0\" number:min-integer-digits=\"1\"/><number:text>%</number:text></number:percentage-style>"
        + "<style:style style:name=\"ta\" style:family=\"table\"/><style:style style:name=\"co\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"3cm\"/></style:style>"
        + "<style:style style:name=\"ro\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"1cm\"/></style:style>"
        + "<style:style style:name=\"sum\" style:family=\"table-cell\" style:data-style-name=\"N2\"><style:paragraph-properties fo:text-align=\"end\"/></style:style>"
        + "<style:style style:name=\"day\" style:family=\"table-cell\" style:data-style-name=\"N37\"><style:paragraph-properties fo:text-align=\"center\"/></style:style><style:style style:name=\"words\" style:family=\"table-cell\" style:data-style-name=\"N100\"/>"
        + "<style:style style:name=\"yes\" style:family=\"table-cell\" style:data-style-name=\"N99\"/><style:style style:name=\"share\" style:family=\"table-cell\" style:data-style-name=\"N10\"/>"
        + "<style:style style:name=\"red\" style:family=\"table-cell\"><style:table-cell-properties fo:background-color=\"#ff0000\"/><style:text-properties fo:font-weight=\"bold\"/></style:style>";

    /// <summary>A cell of a section: a formula behind a sign of equality, a picture behind a cross, else a label; the name of a style stands behind an @.</summary>
    static string Field(string said, string inside = "", string attributes = "")
    {
        var (text, style) = said.Split('@') is [var before, var after] ? (before, $" table:style-name=\"{after}\"") : (said, "");
        var element = $"<rpt:report-element{attributes}>{inside}<rpt:report-component draw:name=\"Field\"/></rpt:report-element>";
        return $"<table:table-cell{style}><text:p>" + (text switch
        {
            "" => "",
            ['=', ..] => $"<rpt:formatted-text rpt:formula=\"{Xml(text[1..])}\">{element}</rpt:formatted-text>",
            ['#', ..] => $"<rpt:image rpt:formula=\"{Xml(text[1..])}\" rpt:scale=\"isotropic\">{element}</rpt:image>",
            _ => $"<rpt:fixed-content><text:p>{Xml(text)}</text:p>{element}</rpt:fixed-content>",
        }) + "</text:p></table:table-cell>";
    }

    /// <summary>A section of a report: a table with a row for each line, whose cells stand between bars.</summary>
    /// <param name="attributes">Those of its table.</param>
    /// <param name="own">Those of the section itself.</param>
    static string Part(string name, string lines, string attributes = "", string within = "", string own = "")
    {
        var rows = lines.Split('\n').Select(l => l.Split('|')).ToList();
        return Part(name, rows.Max(r => r.Length), string.Concat(rows.Select(r => $"<table:table-row table:style-name=\"ro\">{string.Concat(r.Select(c => Field(c)))}</table:table-row>")), attributes, within, own);
    }

    static string Part(string name, int columns, string rows, string attributes = "", string within = "", string own = "") =>
        $"<rpt:{name}{own}><table:table table:name=\"{name}\" table:style-name=\"ta\"{attributes}>{within}<table:table-columns><table:table-column table:style-name=\"co\" table:number-columns-repeated=\"{columns}\"/></table:table-columns>{rows}</table:table></rpt:{name}>";

    static string Group(string column, string inside, string attributes = " rpt:sort-ascending=\"true\"") =>
        $"<rpt:group rpt:sort-expression=\"{column}\" rpt:group-expression=\"rpt:HASCHANGED(&quot;{column}&quot;)\"{attributes}>{inside}</rpt:group>";

    static string Function(string name, string formula, string? first = null, string attributes = "") =>
        $"<rpt:function rpt:name=\"{name}\" rpt:formula=\"{Xml(formula)}\"{(first != null ? $" rpt:initial-formula=\"{Xml(first)}\"" : "")}{attributes}/>";

    static string When(string formula) => $"<rpt:conditional-print-expression rpt:formula=\"{Xml(formula)}\"/>";

    static byte[] Design(string sections, string command = "Sales", string kind = "table", string attributes = "", string type = "text") =>
        Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-content {Names} office:version=\"1.3\"><office:automatic-styles>{ReportStyles}</office:automatic-styles><office:body>"
            + $"<office:report rpt:command-type=\"{kind}\" rpt:command=\"{Xml(command)}\" office:mimetype=\"application/vnd.oasis.opendocument.{type}\"{attributes}>{sections}</office:report></office:body></office:document-content>");

    /// <summary>A database whose reports are these, in German.</summary>
    static Database Reporting(params byte[][] designs)
    {
        var book = Workbook.Open(Hsql(Sold, "<db:reports>" + string.Concat(designs.Select((_, i) => $"<db:component db:name=\"R{i}\" xlink:href=\"reports/Obj{i}\"/>")) + "</db:reports>", "",
            [.. designs.Select((d, i) => ($"reports/Obj{i}/content.xml", d))]));
        book.Culture = Culture.Get("de-DE");
        return book.Database!;
    }

    /// <summary>What a cell or a paragraph shows, with # and ## for the numbers of the page and of all pages.</summary>
    static string Words(XElement e) => string.Concat(e.Nodes().Select(n => n switch
    {
        XText text => text.Value,
        XElement inner => inner.Name.LocalName switch { "page-number" => "#", "page-count" => "##", "line-break" => "\\n", "s" => new string(' ', (int?)inner.Attribute(OdfNs.Text + "c") ?? 1), "frame" => $"[{Size(inner)}]", _ => Words(inner) },
        _ => "",
    }));

    static string Size(XElement frame) => $"{(string?)frame.Attribute(OdfNs.Svg + "width")} x {(string?)frame.Attribute(OdfNs.Svg + "height")}";

    /// <summary>What a report prints as a text: a table for each section, and before the one a page begins with what stands at the top and at the bottom of the page.</summary>
    static string Printed(Database data, int number = 0)
    {
        using var package = OdfPackage.Open(data.Reports[number].Written(false));
        var (content, styles) = (OdfPackage.Xml(package.Read("content.xml")).Root!, OdfPackage.Xml(package.Read("styles.xml")).Root!);
        static string Rows(XElement table) => string.Join("/", table.Elements(OdfNs.Table + "table-row").Select(r => string.Join("|", r.Elements().Select(Words))));
        var printed = new StringBuilder();
        foreach (var table in content.Descendants(OdfNs.Office + "text").Elements(OdfNs.Table + "table"))
        {
            var style = content.Descendants(OdfNs.Style + "style").Single(s => (string?)s.Attribute(OdfNs.Style + "name") == (string?)table.Attribute(OdfNs.Table + "style-name") && (string?)s.Attribute(OdfNs.Style + "family") == "table");
            if ((string?)style.Attribute(OdfNs.Style + "master-page-name") is { } master)
            {
                var page = styles.Descendants(OdfNs.Style + "master-page").Single(m => (string?)m.Attribute(OdfNs.Style + "name") == master);
                printed.Append('<').Append(string.Join(" + ", page.Elements(OdfNs.Style + "header").Elements().Select(Rows))).Append("//").Append(string.Join(" + ", page.Elements(OdfNs.Style + "footer").Elements().Select(Rows))).Append('>');
            }
            printed.Append('[').Append(Rows(table)).Append(']');
        }
        return printed.ToString();
    }

    // ---------------------------------------------------------------- what they print

    void Reports()
    {
        Listing();
        Sections();
        Values();
        Formulas();
        Conditions();
        Breaks();
        Stacked();
        ReportRows();
        ReportSheets();
        ReportCharts();
        DamagedReports();
    }

    /// <summary>The names of forms and reports, in folders within folders, and what is said of them.</summary>
    void Listing()
    {
        const string Content = """
            <db:forms><db:component-collection db:name="Daily"><db:component db:name="Orders" db:title="All orders" db:description="to type them in" xlink:href="forms/Obj1"/><db:component-collection db:name="Old"><db:component db:name="Bills" xlink:href="forms/Obj2"/></db:component-collection></db:component-collection><db:component db:name="Gone" xlink:href="forms/Obj3"/></db:forms>
            <db:reports><db:component db:name="Year" db:description="of the year" xlink:href="reports/Obj1"/><db:component-collection db:name="Months"><db:component db:name="March" xlink:href="reports/Obj2"/></db:component-collection></db:reports>
            """;
        var file = Hsql(Sold, Content, "", ("reports/Obj1/content.xml", Design(Part("detail", "=field:[ID]"))), ("reports/Obj2/content.xml", Design(Part("detail", "=field:[ID]"), type: "spreadsheet")),
            ("forms/Obj1/content.xml", Encoding.UTF8.GetBytes($"<office:document-content {Names} office:version=\"1.3\"><office:body><office:text/></office:body></office:document-content>")),
            ("forms/Obj2/content.xml", Encoding.UTF8.GetBytes($"<office:document-content {Names} office:version=\"1.3\"><office:body><office:spreadsheet/></office:body></office:document-content>")));
        var data = Workbook.Open(file).Database!;
        Is("the forms and the folders they lie in", "Daily/Orders (All orders: to type them in), Daily/Old/Bills sheet, Gone", string.Join(", ", data.Forms.Select(f => $"{f.Name}{(f.Title != null || f.Description != null ? $" ({f.Title}: {f.Description})" : "")}{(f.IsSheet ? " sheet" : "")}")));
        Is("the reports and what they become", "Year (: of the year), Months/March sheet", string.Join(", ", data.Reports.Select(r => $"{r.Name}{(r.Title != null || r.Description != null ? $" ({r.Title}: {r.Description})" : "")}{(r.IsSheet ? " sheet" : "")}")));
        Refused<InvalidDataException>("a form whose document is not there", () => data.Forms[2].OpenText());
        Refused<InvalidOperationException>("a form that is a text as a workbook", () => data.Forms[0].OpenSheet());
        Refused<InvalidOperationException>("and one that is a workbook as a text", () => data.Forms[1].OpenText());
    }

    /// <summary>The sections of a report in their order, with groups and functions.</summary>
    void Sections()
    {
        const string Total = "rpt:[Total] + [Amount]", Region = "rpt:[Of region] + [Amount]";
        var whole = Function("Total", Total, "rpt:[Amount]") + Part("report-header", "The sales") + Part("page-header", "Head") + Group("Region", Function("Of region", Region, "rpt:[Amount]")
            + Part("group-header", "Region:|=field:[Region]") + Part("detail", "=field:[ID]|=field:[Amount]@sum|=field:[Day]@day") + Part("group-footer", "Sum|=rpt:[Of region]@sum"))
            + Part("page-footer", "=rpt:\"Page \" & PageNumber() & \" of \" & PageCount()") + Part("report-footer", "All|=rpt:[Total]@sum");
        const string ByNumber = "SELECT * FROM \"Sales\" ORDER BY \"ID\"";
        var data = Reporting(Design(whole, ByNumber, "command", " office:caption=\"All sales\""),
            Design(Group("Region", Part("group-header", "=field:[Region]") + Group("Month", Part("group-header", "=field:[Month]") + Part("detail", "=field:[ID]") + Part("group-footer", "=\"end of \" & [Month]")) + Part("group-footer", "=\"end of \" & [Region]"), ""), ByNumber, "command"),
            Design(Function("Count", "rpt:[Count] + 1", "rpt:1") + Function("All", "rpt:[All] + [Amount]", "rpt:[Amount]", " rpt:pre-evaluated=\"true\"") + Function("Never", "rpt:[Never] + 1") + Part("report-header", "=rpt:[Count]|=rpt:[All]")
                + Part("detail", "=rpt:[Count]|=rpt:[All]|=rpt:[Never]|=rpt:[ID] + [Count]") + Part("report-footer", "=rpt:[Count]"), ByNumber, "command"),
            Design(Part("report-header", "Head") + Group("Region", Part("group-header", "Region|=field:[Region]") + Part("detail", "=field:[ID]") + Part("group-footer", "End")) + Part("report-footer", "Foot"), "None"));
        Is("a report with a group and its sums", "<Head//Page # of ##>[The sales][Region:|North][2|1.234,50|31.12.1899/3|0,25|][Sum|1.234,75][Region:|South][1|10,50|07.02.2020/4|-3,00|][Sum|7,50][All|1.242,25]", Printed(data));
        Is("groups within groups, the outer one backwards", "<//>[South][1][1/4][end of 1][end of South][North][1][3][end of 1][2][2][end of 2][end of North]", Printed(data, 1));
        Is("functions: from the first row, known ahead, never begun", "<//>[1|1242,25][1|1242,25||2/2|1242,25||4/3|1242,25||6/4|1242,25||8][4]", Printed(data, 2));
        Is("without any row", "<//>[Head][Region|][End][Foot]", Printed(data, 3));

        using var text = data.Reports[0].OpenText();
        Is("opened it is a text", "Region:|North|2|1.234,50|31.12.1899", string.Join("|", Lines(text).Where(l => l.Length > 0).Skip(1).Take(5)));
        Is("its page", "Head | The sales | Region: | North | 2 | 1.234,50 | 31.12.1899 | 3 | 0,25 | Sum | 1.234,75 | Region: | South | 1 | 10,50 | 07.02.2020 | 4 | -3,00 | Sum | 7,50 | All | 1.242,25 | Page 1 of 1", Pages(text));
        using (var package = OdfPackage.Open(data.Reports[0].Written(false)))
        {
            Is("its title is the report's", "All sales", OdfPackage.Xml(package.Read("meta.xml")).Descendants(OdfNs.Dc + "title").Single().Value);
            // LibreOffice lays the texts of its reports out as those of its first versions, without the room fonts ask for between lines.
            var settings = OdfPackage.Xml(package.Read("settings.xml")).Descendants(OdfNs.Config + "config-item").ToDictionary(i => (string)i.Attribute(OdfNs.Config + "name")!, i => i.Value);
            Is("it is laid out as an old text", "false,false,true,disabled", string.Join(",", new[] { "AddExternalLeading", "MinRowHeightInclBorder", "TableRowKeep", "PrinterIndependentLayout" }.Select(n => settings.GetValueOrDefault(n))));
        }

        // What is printed is what the sheets have now.
        var book = Workbook.Open(Hsql(Sold, "<db:reports><db:component db:name=\"R\" xlink:href=\"reports/Obj1\"/></db:reports>", "", ("reports/Obj1/content.xml", Design(Part("detail", "=field:[ID]|=field:[Region]")))));
        book.Sheets[0].Enter("B2", "East");
        book.Sheets[0].DeleteRows(2, 2);
        Is("rows as the sheet has them now", "<//>[1|East/4|South]", Printed(book.Database!));
    }

    static IEnumerable<string> Lines(WordDocument document)
    {
        for (var at = document.Beginning; at != null; at = document.Next(at.Value))
            yield return document.Text(at.Value);
    }

    /// <summary>What is drawn on each page of a document: its pieces of text, or the labels of its charts.</summary>
    List<List<T>> Pieces<T>(WordDocument document) where T : SceneItem
    {
        var path = Path.Combine(at, "report.fodt");
        document.Save(path);
        static IEnumerable<SceneItem> All(IEnumerable<SceneItem> items) => items.SelectMany(i => i is IHoldsItems holder ? All(holder.Items).Prepend(i) : [i]);
        return [.. DocxConverter.ToScenes(path).Select(s => All(s.Items).OfType<T>().ToList())];
    }

    /// <summary>The words of a text's pages in their places, pages parted by strokes.</summary>
    string Pages(WordDocument document)
    {
        return string.Join(" || ", Pieces<TextItem>(document).Select(p => string.Join(" | ", p.GroupBy(t => Math.Round(t.Y / 4)).OrderBy(g => g.Key).SelectMany(Line))));
        // Pieces that touch each other are one.
        static IEnumerable<string> Line(IEnumerable<TextItem> items)
        {
            var (said, end) = (new StringBuilder(), double.NaN);
            foreach (var item in items.OrderBy(i => i.X))
            {
                if (item.X - end > 20)
                {
                    yield return said.ToString().Trim();
                    said.Clear();
                }
                said.Append(item.Text);
                end = item.X + item.Positions.LastOrDefault();
            }
            yield return said.ToString().Trim();
        }
    }

    /// <summary>What fields show of values, with and without a number format.</summary>
    void Values()
    {
        string[] columns = ["ID", "Region", "Amount", "Day", "Clock", "Moment", "Paid", "Rate"];
        string Row(string style) => string.Join("|", columns.Select(c => $"=field:[{c}]{style}"));
        const string First = "SELECT * FROM \"Sales\" WHERE \"ID\" < 4 ORDER BY \"ID\"";
        var data = Reporting(Design(Part("detail", Row("")), First, "command"), Design(Part("detail", Row("@words")), First, "command"), Design(Part("detail", Row("@yes")), First, "command"),
            Design(Part("detail", Row("@sum")), First, "command"), Design(Part("detail", Row("@day")), First, "command"));
        // Nothing is shown of zero and of what is not true, days are the numbers they are.
        Is("values without a number format", "<//>[1|South|10,5|43868|0,57|44259,21|1|0,13/2|North|1234,5|1||||1234567,89/3|North|0,25|||||]", Printed(data));
        Is("as they are", "<//>[1|South|10.50|2020-02-07|13:45:10|2021-03-04 05:06:07.0|true|0.125/2|North|1234.50|1899-12-31|||false|1234567.891/3|North|0.25|||||0.0]", Printed(data, 1));
        Is("true or not", "<//>[WAHR|South|WAHR|WAHR|WAHR|WAHR|WAHR|WAHR/WAHR|North|WAHR|WAHR|||FALSCH|WAHR/WAHR|North|WAHR|||||FALSCH]", Printed(data, 2));
        Is("in a number format", "<//>[1,00|South|10,50|43.868,00|0,57|44.259,21|1,00|0,13/2,00|North|1.234,50|1,00|||0,00|1.234.567,89/3,00|North|0,25|||||0,00]", Printed(data, 3));
        Is("as days", "<//>[31.12.1899|South|09.01.1900|07.02.2020|30.12.1899|04.03.2021|31.12.1899|30.12.1899/01.01.1900|North|18.05.1903|31.12.1899|||30.12.1899|15.02.5280/02.01.1900|North|30.12.1899|||||30.12.1899]", Printed(data, 4));
        var pictures = Reporting(Design(Part("detail", "=field:[ID]|#field:[Look]"), "Things"));
        pictures.Book.Sheets.First(s => s.Name == "Things").Enter("A2", "1");
        pictures.Book.Sheets.First(s => s.Name == "Things").Enter("A3", "2");
        Is("no picture", "<//>[1|/2|]", Printed(pictures));
        var shown = Workbook.Open(Hsql(Sold + $"INSERT INTO \"Things\" VALUES(7,'{Convert.ToHexString(Picture)}')\n", "<db:reports><db:component db:name=\"R\" xlink:href=\"reports/Obj1\"/></db:reports>", "", ("reports/Obj1/content.xml", Design(Part("detail", "=field:[ID]|#field:[Look]"), "Things"))));
        Is("a picture as large as fits into its cell", "<//>[7|[1cm x 1cm]]", Printed(shown.Database!));
    }

    /// <summary>What formulas come to: each beside what LibreOffice shows of it (empty for nothing).</summary>
    void Formulas()
    {
        const string One = "SELECT 'hello World' AS \"Txt\", 2.5 AS \"Num\", CAST('2020-02-07' AS DATE) AS \"Day\", CAST('13:45:10' AS TIME) AS \"Clock\", TRUE AS \"Yes\", \"Rate\" AS \"Nothing\", 'a b' AS \"Two Words\" FROM \"Sales\" WHERE \"ID\" = 4";
        const string Asked = """
            1+2*3 => 7
            -2^2 => 4
            7/2 => 3,5
            1/0 =>
            "a" & 1.5 => a1,5
            "a" & [Num] => a2,5
            "a" & [Yes] => atrue
            "a" & (1=1) => aTRUE
            "a" & [Nothing] =>
            "a" & [Day] => aFreitag, 7. Februar 2020
            [Two Words] => a b
            [Nowhere] =>
            field:[Num] => 2,5
            [Num]+[Nothing] =>
            [Num]=2.5 => 1
            [Num]<>2.5 =>
            "a"="A" =>
            1="1" => 1
            1<2<3 => 1
            50% => 0,5
            [Day]-DATE(2020;1;1) => 37
            AND(TRUE();FALSE()) =>
            XOR(TRUE();FALSE()) => 1
            IF(1=1;"yes";"no") => yes
            IF([Nothing]=1;"yes";"no") =>
            IFNA(NA();"was na") => was na
            AVERAGE(1;2;6) => 3
            EVEN(3) => 4
            EVEN(-1) => -2
            INT(-3.7) => -4
            LOG10(1000) => 3
            MAX(1;5;3) => 5
            MOD(-7;3) => 2
            MOD(7;-3) => -2
            PI() => 3,14
            SUM(1;2;3) => 6
            SUM(1;[Nothing]) =>
            COUNT(1;"a";3) => 2
            COUNTA(1;"a";3) => 3
            VAR(1;2;4) => 2,33
            FIND("l";"hello";4) => 4
            LEFT("hello";2) => he
            RIGHT("hello";2) => lo
            MID("hello";2;3) => ell
            LEN("hello") => 5
            UPPER([Txt]) => HELLO WORLD
            MESSAGE("Hello {0} of {1}";"x";3) => Hello x of 3
            REPLACE("hello";2;3;"XY") => hXYo
            REPT("ab";3) => ababab
            SUBSTITUTE("banana";"a";"o";2) => banona
            TRIM("  a  b ") => a b
            UNICHAR(228) => ä
            URLENCODE("a b&c") => a%20b%26c
            CHOOSE(2;"a";"b";"c") => b
            ISBLANK([Nothing]) => 1
            ISERROR(NA()) => 1
            ISTEXT("a") => 1
            VALUE("12.5") => 12,5
            DATE(2020;2;30) => 43891
            DATEVALUE("2020-02-07") => 43868
            DATEDIF(DATE(2020;1;1);DATE(2021;3;5);"yd") => 63
            DAYS([Day];DATE(2020;1;1)) => -37
            WEEKDAY([Day];2) => 5
            HOUR([Clock]) => 13
            TIMEVALUE("13:45:10") => 0,57
            CSVTEXT({1;2;3}) => 1,2,3
            "quote "" in" => quote " in
            "1"+2 => 3
            [Txt]+1 => 1
            TRUE()+1 => 2
            UNKNOWNFUNCTION(1) =>
            1 + =>
            SUM(1,2) =>
            """;
        var pairs = Asked.Split('\n').Select(Parted).ToList();
        var data = Reporting(Design(Part("detail", 1, string.Concat(pairs.Select(p => $"<table:table-row table:style-name=\"ro\">{Field("=" + (p.Statement.StartsWith("field:", StringComparison.Ordinal) ? "" : "rpt:") + p.Statement)}</table:table-row>"))), One, "command"));
        var rows = Printed(data)["<//>[".Length..^1].Split('/');
        for (var i = 0; i < pairs.Count; i++)
            Is(pairs[i].Statement, pairs[i].Answer, i < rows.Length ? rows[i] : "?");
        // Beyond LibreOffice, which leaves these empty: numbers of pages wherever they are joined, and functions it does not work out.
        var more = Reporting(Design(Part("detail", "=rpt:\"p\" & PAGENUMBER()|=rpt:PAGENUMBER() + 1|=rpt:ROUND(2.567;2)|=rpt:CONCATENATE(\"a\";\"b\";3)|=rpt:TITLE()"), "SELECT COUNT(*) FROM \"Sales\"", "command", " office:caption=\"T\""));
        Is("pages, and what LibreOffice does not reckon", "<//>[p#||2,57|ab3|T]", Printed(more));
        var spoken = Reporting(Design(Part("detail", "=rpt:\"a\" & [Day]|=rpt:\"a\" & [Clock]|=rpt:\"a\" & [Moment]|=rpt:\"a\" & [Rate]|=rpt:MESSAGE(\"{0}\";[Moment])"), "SELECT * FROM \"Sales\" WHERE \"ID\" = 1", "command"));
        Is("days and times that are joined", "<//>[aFreitag, 7. Februar 2020|a13:45:10|aDonnerstag, 4. März 2021, 05:06:07|a0,125|04.03.21, 05:06]", Printed(spoken));
        spoken.Book.Culture = Culture.Get("en-US");
        Is("in English", "<//>[aFriday, February 7, 2020|a1:45:10 PM|aThursday, March 4, 2021, 5:06:07 AM|a0.125|3/4/21, 5:06 AM]", Printed(spoken));
    }

    /// <summary>What is printed only sometimes, or looks otherwise then.</summary>
    void Conditions()
    {
        var by = "SELECT * FROM \"Sales\" ORDER BY \"ID\"";
        string Row(params string[] cells) => $"<table:table-row table:style-name=\"ro\">{string.Concat(cells)}</table:table-row>";
        var data = Reporting(Design(Part("detail", "=field:[ID]", within: When("rpt:[Amount] > 1")) + Part("report-footer", "never", within: When("rpt:\"yes\"")), by, "command"),
            Design(Part("detail", 3, Row(Field("=field:[ID]", When("rpt:[Region] = \"North\"")), Field("=field:[Region]", attributes: " rpt:print-repeated-values=\"false\""), Field("Paid", When("rpt:[Paid]")))), by, "command"),
            Design(Part("report-header", "Head", " rpt:visible=\"false\"") + Function("N", "rpt:[N] + 1", "rpt:1") + Part("detail", "=rpt:[N]", " rpt:visible=\"false\"") + Part("report-footer", "=rpt:[N]"), by, "command"),
            Design(Part("detail", 1, Row(Field("=field:[Amount]@sum", "<rpt:format-condition rpt:formula=\"rpt:[Amount] &gt; 100\" rpt:style-name=\"red\"/><rpt:format-condition rpt:enabled=\"false\" rpt:formula=\"rpt:TRUE()\" rpt:style-name=\"red\"/>"))), by, "command"));
        Is("a section that is printed only where its condition holds", "<//>[1/2]", Printed(data));
        Is("fields with a condition, and what only changes are shown of", "<//>[|South|Paid/2|North|/3||/|South|Paid]", Printed(data, 1));
        Is("sections that are never seen still count", "<//>[4]", Printed(data, 2));
        using var package = OdfPackage.Open(data.Reports[3].Written(false));
        var content = OdfPackage.Xml(package.Read("content.xml")).Root!;
        string? Back(XElement cell) => (string?)content.Descendants(OdfNs.Style + "style").Single(s => (string?)s.Attribute(OdfNs.Style + "family") == "table-cell" && (string?)s.Attribute(OdfNs.Style + "name") == (string?)cell.Attribute(OdfNs.Table + "style-name")).Elements(OdfNs.Style + "table-cell-properties").Attributes(OdfNs.Fo + "background-color").FirstOrDefault();
        Is("a look that hangs on a condition", "10,50 / 1.234,50 #ff0000 / 0,25 / -3,00", string.Join(" / ", content.Descendants(OdfNs.Table + "table-cell").Select(c => (Words(c) + " " + Back(c)).Trim())));
    }

    /// <summary>Where pages begin, and what stands at their top and bottom.</summary>
    void Breaks()
    {
        const string By = "SELECT * FROM \"Sales\" ORDER BY \"ID\"", Header = " rpt:force-new-page=\"before-section\"", Footer = " rpt:force-new-page=\"after-section\"";
        string Whole(string group = "", string head = "", string foot = "", string detail = "", string first = "", string last = "", string own = "", string page = "") =>
            Design(Part("report-header", "First", first) + Part("page-header", "Head", own: page) + Group("Region", Part("group-header", "=field:[Region]", head, own: own) + Part("detail", "=field:[ID]", detail) + Part("group-footer", "End", foot), " rpt:sort-ascending=\"true\"" + group)
                + Part("page-footer", "Foot", own: page) + Part("report-footer", "Last", last), By, "command") is var made ? Printed(Reporting(made)) : "";
        Is("each group on a page of its own", "<Head//Foot>[First]<Head//Foot>[North][2/3][End]<Head//Foot>[South][1/4][End]<Head//Foot>[Last]", Whole(head: Header));
        Is("a page behind each group", "<Head//Foot>[First][North][2/3][End]<Head//Foot>[South][1/4][End]<Head//Foot>[Last]", Whole(foot: Footer));
        Is("a page for each row", "<Head//Foot>[First][North]<Head//Foot>[2]<Head//Foot>[3][End][South]<Head//Foot>[1]<Head//Foot>[4][End]<Head//Foot>[Last]", Whole(detail: Header));
        Is("the beginning on a page of its own", "<Head//Foot>[First]<Head//Foot>[North][2/3][End][South][1/4][End]<Head//Foot>[Last]", Whole(first: Footer));
        Is("numbers that begin anew", "<Head//Foot>[First]<Head//Foot>[North][2/3][End][South][1/4][End]<Head//Foot>[Last]", Whole(group: " rpt:reset-page-number=\"true\""));
        Is("a header that is repeated on each page of its group", "<Head//Foot>[First]<Head + North//Foot>[2/3][End]<Head + South//Foot>[1/4][End]<Head//Foot>[Last]", Whole(own: " rpt:repeat-section=\"true\""));
        Is("no header beside the report's own", "<//>[First]<Head//Foot>[North][2/3][End][South][1/4][End]<//>[Last]", Whole(first: Footer, page: " rpt:page-print-option=\"not-with-report-header-nor-footer\""));
        using var package = OdfPackage.Open(Reporting(Design(Group("Region", Part("group-header", "=field:[Region]") + Part("detail", "=field:[ID]") + Part("group-footer", "End"), " rpt:sort-ascending=\"true\" rpt:keep-together=\"whole-group\""), By, "command")).Reports[0].Written(false));
        var content = OdfPackage.Xml(package.Read("content.xml")).Root!;
        Is("groups that are kept together", "group-header+ detail+ group-footer group-header+ detail+ group-footer", string.Join(" ", content.Descendants(OdfNs.Table + "table").Select(t => ((string?)t.Attribute(OdfNs.Table + "name"))!.Split(' ')[0]
            + (content.Descendants(OdfNs.Style + "style").Single(s => (string?)s.Attribute(OdfNs.Style + "name") == (string?)t.Attribute(OdfNs.Table + "style-name")).Descendants().Attributes(OdfNs.Fo + "keep-with-next").Any(a => a.Value == "always") ? "+" : ""))));
        using var text = Reporting(Design(Part("page-header", "=rpt:\"Page \" & PageNumber()") + Part("detail", "=field:[ID]", Header), By, "command")).Reports[0].OpenText();
        Is("pages as they are laid out", "Page 1 | 1 || Page 2 | 2 || Page 3 | 3 || Page 4 | 4", Pages(text));
    }

    /// <summary>Texts that are made of tables, as reports are: nothing stands between two of them, and behind the last one only at the end of the text.</summary>
    void Stacked()
    {
        static string Row(string text, string style = "ro") => $"<table:table table:name=\"{text}\" table:style-name=\"ta\"><table:table-column table:style-name=\"co\"/><table:table-row table:style-name=\"{style}\"><table:table-cell><text:p>{text}</text:p></table:table-cell></table:table-row></table:table>";
        static WordDocument Page(string body, string areas = "", string high = "1cm") => WordDocument.Open(Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document {Names} office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.text\"><office:automatic-styles>"
            + "<style:page-layout style:name=\"pm\"><style:page-layout-properties fo:page-width=\"10cm\" fo:page-height=\"10cm\" fo:margin=\"1cm\"/><style:header-style><style:header-footer-properties fo:min-height=\"0.5cm\" fo:margin-bottom=\"0cm\"/></style:header-style>"
            + "<style:footer-style><style:header-footer-properties fo:min-height=\"0.5cm\" fo:margin-top=\"0cm\"/></style:footer-style></style:page-layout>"
            + $"{ReportStyles}<style:style style:name=\"high\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"{high}\"/></style:style></office:automatic-styles><office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm\">{areas}</style:master-page>"
            + $"</office:master-styles><office:body><office:text>{body}</office:text></office:body></office:document>"));
        using (var text = Page(Row("One") + Row("Two") + Row("Three") + "<text:p>End</text:p>", $"<style:header>{Row("Head")}</style:header><style:footer>{Row("Foot")}</style:footer>"))
        {
            var places = Pieces<TextItem>(text)[0].ToDictionary(t => t.Text, t => t.Y);
            Is("tables one behind the other, below a header and above a footer that end with one", "28 57 85 113 198", string.Join(" ", new[] { "One", "Two", "Three", "End", "Foot" }.Select(w => (places[w] - places["Head"]).ToString("0", CultureInfo.InvariantCulture))));
        }
        using (var room = Page(Row("One", "high"), high: "7cm"))
            Is("a text that ends with a table", 1, Pieces<TextItem>(room).Count);
        using (var full = Page(Row("One", "high"), high: "7.9cm"))
        {
            Is("has an empty paragraph behind it", 2, Pieces<TextItem>(full).Count);
            Put(full, "One", "Uno");
            Is("which the file does not get", "table(Uno)", Body(full));
            Put(full, "", "Behind");
            Is("before something is written there", "table(Uno) p(Behind)", Body(full));
        }
        string Body(WordDocument document)
        {
            var path = Path.Combine(at, "report.fodt");
            document.Save(path);
            return string.Join(' ', OdfPackage.Xml(System.IO.File.ReadAllBytes(path)).Descendants(OdfNs.Office + "text").Single().Elements().Select(e => $"{e.Name.LocalName}({e.Value})"));
        }
        static void Put(WordDocument document, string said, string now)
        {
            for (var place = document.Beginning; place is { } paragraph; place = document.Next(paragraph))
            {
                if (document.Text(paragraph) != said)
                    continue;
                document.Replace(paragraph, 0, said.Length, now);
                return;
            }
            throw new InvalidOperationException("no paragraph says " + said);
        }
    }

    /// <summary>Where the rows of a report come from.</summary>
    void ReportRows()
    {
        const string Queries = "<db:queries><db:query db:name=\"Small\" db:command=\"SELECT &quot;ID&quot;, &quot;Region&quot; AS &quot;R&quot; FROM &quot;Sales&quot; WHERE &quot;Amount&quot; &lt; :most ORDER BY &quot;ID&quot; DESC\"/></db:queries>";
        byte[][] designs = [Design(Part("detail", "=field:[ID]|=field:[R]"), "Small", "query"), Design(Part("detail", "=field:[ID]"), "Sales", attributes: " rpt:filter=\"&quot;Paid&quot; = TRUE\""),
            Design(Part("detail", "=field:[ID]"), "SELECT \"ID\" FROM \"Sales\"", "command", " rpt:filter=\"&quot;Month&quot; = 1\""), Design(Part("detail", "=field:[ID]"), "Nowhere"), Design(Part("report-header", "Head") + Part("detail", "=field:[ID]"), "")];
        var book = Workbook.Open(Hsql(Sold, "<db:reports>" + string.Concat(designs.Select((_, i) => $"<db:component db:name=\"R{i}\" xlink:href=\"reports/Obj{i}\"/>")) + "</db:reports>" + Queries, "", [.. designs.Select((d, i) => ($"reports/Obj{i}/content.xml", d))]));
        var data = book.Database!;
        data.Parameters["most"] = 100;
        Is("the rows of a query with a parameter", "<//>[4|South/3|North/1|South]", Printed(data));
        Is("those a filter lets through", "<//>[1/4]", Printed(data, 1));
        Is("a filter over what the statement does not ask for", "<//>[1/3/4]", Printed(data, 2));
        Refused<FormatException>("a table there is not", () => data.Reports[3].OpenText());
        Is("a report that asks nothing", "<//>[Head]", Printed(data, 4));
        var elsewhere = Workbook.Open(Base("<db:data-source><db:connection-data><db:connection-resource xlink:href=\"sdbc:dbase:file:///opt/data\"/></db:connection-data></db:data-source><db:reports><db:component db:name=\"R\" xlink:href=\"reports/Obj1\"/></db:reports>", "",
            ("reports/Obj1/content.xml", Design(Part("report-header", "Head") + Part("detail", "=field:[ID]")))));
        Is("of a database elsewhere there are no rows", "<//>[Head]", Printed(elsewhere.Database!));
    }

    /// <summary>A report as a workbook.</summary>
    void ReportSheets()
    {
        var sections = Part("report-header", "The sales") + Part("page-header", "Head") + Part("detail", "=field:[ID]|=field:[Amount]@sum|=field:[Day]|=field:[Paid]|=field:[Clock]") + Part("page-footer", "Page|=rpt:PageNumber()") + Part("report-footer", "All");
        using var book = Reporting(Design(sections, "SELECT * FROM \"Sales\" WHERE \"ID\" < 3 ORDER BY \"ID\"", "command", type: "spreadsheet")).Reports[0].OpenSheet();
        var sheet = book.Sheets[0];
        Is("a report as a sheet", "Head|||| / The sales|||| / 1|10,50|07.02.2020|WAHR|13:45:10 / 2|1.234,50|31.12.1899|FALSCH| / All|||| / Page||||", Shown(sheet));
        Is("its numbers and days are ones", ("1234.5", "43868", "True"), (sheet[3, 1].Number.ToString(CultureInfo.InvariantCulture), sheet[2, 2].Number.ToString(CultureInfo.InvariantCulture), sheet[2, 3].Logical.ToString()));
        Is("columns and rows as wide and high as designed", (113, "28.35"), (sheet.ColumnPixels(0), Math.Round(sheet.RowHeight(0), 2).ToString(CultureInfo.InvariantCulture)));
    }

    /// <summary>Damaged reports end in the exception of damaged files, or print what there is; none goes on without an end.</summary>
    void DamagedReports()
    {
        var groups = string.Concat(Enumerable.Repeat("<rpt:group rpt:sort-expression=\"ID\" rpt:sort-ascending=\"true\">", 300));
        var formula = "rpt:" + new string('(', 100_000) + "1" + new string(')', 100_000);
        var data = Reporting(Encoding.UTF8.GetBytes("<office:document-content"), Encoding.UTF8.GetBytes($"<office:document-content {Names}/>"), Design(groups + Part("detail", "=field:[ID]") + string.Concat(Enumerable.Repeat("</rpt:group>", 300))),
            Design(Function("A", "rpt:[B]") + Function("B", "rpt:[A]") + Function("C", "rpt:[C]", "rpt:[C]") + Part("report-header", "=rpt:[A]|=rpt:[B]|=rpt:[C]")), Design(Part("report-header", "=" + formula + "|=rpt:" + string.Concat(Enumerable.Repeat("NOT(", 50_000)) + "|=rpt:REPT(\"abc\";1E9)|=rpt:REPT(REPT(\"abc\";30000);30000)|end")),
            Design(Part("report-header", 1_000_000, "<table:table-row table:number-rows-repeated=\"1000000\"><table:table-cell table:number-columns-repeated=\"1000000\"/></table:table-row>")));
        Refused<InvalidDataException>("a report that is no markup", () => data.Reports[0].OpenText());
        Refused<InvalidDataException>("a report without a report", () => data.Reports[1].OpenText());
        Is("a report without a report is a text", false, data.Reports[1].IsSheet);
        Is("groups deeper than any report has them", "", Printed(data, 2));
        Is("functions that ask each other", "<//>[||]", Printed(data, 3));
        Is("formulas without an end", true, Printed(data, 4).EndsWith("|end]", StringComparison.Ordinal));
        Refused<InvalidDataException>("a section with more cells than there are", () => data.Reports[5].OpenText());
        var whole = Design(Function("T", "rpt:[T] + [Amount]", "rpt:[Amount]") + Group("Region", Part("group-header", "=field:[Region]") + Part("detail", "=field:[ID]")) + Part("report-footer", "=rpt:[T]@sum"));
        for (var length = 0; length < whole.Length; length += 211)
        {
            try
            {
                Reporting(whole[..length]).Reports[0].Written(false);
            }
            catch (InvalidDataException)
            {
            }
        }
        Is("a report cut anywhere", true, true);
        // A database takes signs markup has no place for.
        var signs = Reporting(Design(Part("detail", "=field:[T]"), "SELECT 'a' || CHAR(1) || 'b' || CHAR(65535) || CHAR(55357) AS \"T\" FROM \"Sales\" WHERE \"ID\" = 1", "command"));
        Is("signs that markup does not know", ("<//>[ab]", "ab"), (Printed(signs), Pages(signs.Reports[0].OpenText())));
    }
}
