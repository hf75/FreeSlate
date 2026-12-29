using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Odf;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Databases;

namespace XlsxCheck.Checks;

// Forms: what their fields, lists and tables show of the records. What is wanted here is what LibreOffice 26.8 showed in the same forms, where nothing else is said.
public sealed partial class OdfDatabaseSteps
{
    const string Shop = """
        SET DATABASE COLLATION "Latin1_General"
        CREATE SCHEMA PUBLIC AUTHORIZATION DBA
        CREATE MEMORY TABLE "Regions"("RID" INTEGER NOT NULL PRIMARY KEY,"Name" VARCHAR(50),"Chief" VARCHAR(30))
        CREATE MEMORY TABLE "Sales"("ID" INTEGER NOT NULL PRIMARY KEY,"Region" INTEGER,"Title" VARCHAR(50),"Amount" DECIMAL(10,2),"Day" DATE,"Clock" TIME,"Moment" TIMESTAMP,"Paid" BOOLEAN,"Kind" VARCHAR(10),"Photo" LONGVARBINARY,"Memo" LONGVARCHAR,"Rate" DOUBLE)
        CREATE MEMORY TABLE "None"("ID" INTEGER NOT NULL PRIMARY KEY,"Name" VARCHAR(50),"Paid" BOOLEAN)
        CREATE USER SA PASSWORD ""
        GRANT DBA TO SA
        SET SCHEMA PUBLIC
        INSERT INTO "Regions" VALUES(1,'North','Ann')
        INSERT INTO "Regions" VALUES(2,'South','Bob')
        INSERT INTO "Regions" VALUES(3,'East',NULL)
        INSERT INTO "Sales" VALUES(1,1,'First sale',1234.50,'2020-01-05','13:45:10','2021-03-04 05:06:07',TRUE,'big','89504E470D0A1A0A0000000D4948445200000001000000010802000000907753DE0000000C49444154789C63F8CFC0000003010100C9FE92EF0000000049454E44AE426082','A memo\u000aof two lines',0.125)
        INSERT INTO "Sales" VALUES(2,2,'Second sale',-20.25,'2020-02-06','08:05:00','2021-12-31 23:59:59',FALSE,'small',NULL,'Another memo',2.5)
        INSERT INTO "Sales" VALUES(3,1,'Third sale',NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL)

        """;

    /// <summary>How the columns of a table are shown: a sum with three places and a sign behind it, a day with its year first.</summary>
    const string ShopStyles = "<style:style style:name=\"formsum\" style:family=\"table-column\" style:data-style-name=\"F1\"/><style:style style:name=\"formday\" style:family=\"table-column\" style:data-style-name=\"F2\"/>"
        + "<number:number-style style:name=\"F1\"><number:number number:decimal-places=\"3\" number:min-integer-digits=\"1\" number:grouping=\"true\"/><number:text> €</number:text></number:number-style>"
        + "<number:date-style style:name=\"F2\"><number:year number:style=\"long\"/><number:text>-</number:text><number:month number:style=\"long\"/><number:text>-</number:text><number:day number:style=\"long\"/></number:date-style>";

    /// <summary>A control of a form.</summary>
    /// <param name="kind">What LibreOffice has for it; empty for what its name says.</param>
    static string Control(string tag, string name, string attributes = "", string kind = "", string inner = "", params (string Name, string Value)[] properties) =>
        $"<form:{tag} form:name=\"{name}\" xml:id=\"{name}\" form:id=\"{name}\"{(kind.Length > 0 ? $" form:control-implementation=\"ooo:com.sun.star.form.component.{kind}\"" : "")} {attributes}>{Said(properties)}{inner}</form:{tag}>";

    static string Said((string Name, string Value)[] properties) => properties.Length == 0 ? "" : "<form:properties>" + string.Concat(properties.Select(p => $"<form:property form:property-name=\"{p.Name}\" "
        + (p.Value is "true" or "false" ? $"office:value-type=\"boolean\" office:boolean-value=\"{p.Value}\"/>" : double.TryParse(p.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out _) ? $"office:value-type=\"float\" office:value=\"{p.Value}\"/>" : $"office:value-type=\"string\" office:string-value=\"{Xml(p.Value)}\"/>"))) + "</form:properties>";

    static string Form(string command, string controls, string kind = "table", string attributes = "") => $"<form:form form:name=\"F\" form:command=\"{Xml(command)}\" form:command-type=\"{kind}\" {attributes}>{controls}</form:form>";

    /// <summary>The document of a form: a text, or a sheet, with a shape for each control that has a style of its own.</summary>
    static byte[] Page(string forms, bool isSheet = false, params (string Control, string Style)[] shapes)
    {
        var (all, drawn) = ($"<office:forms>{forms}</office:forms>", string.Concat(shapes.Select(s => $"<draw:control draw:control=\"{s.Control}\" draw:style-name=\"{s.Style}\" text:anchor-type=\"paragraph\" svg:x=\"0cm\" svg:y=\"0cm\" svg:width=\"5cm\" svg:height=\"2.5cm\"/>")));
        return Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-content {Names} office:version=\"1.3\"><office:automatic-styles>{ReportStyles}"
            + "<style:style style:name=\"g\" style:family=\"graphic\"/><style:style style:name=\"gsum\" style:family=\"graphic\" style:data-style-name=\"N2\"/><style:style style:name=\"gday\" style:family=\"graphic\" style:data-style-name=\"N37\"/><style:style style:name=\"gyes\" style:family=\"graphic\" style:data-style-name=\"N99\"/>"
            + "<style:style style:name=\"psum\" style:family=\"paragraph\" style:data-style-name=\"N2\"/></office:automatic-styles><office:body>"
            + (isSheet ? $"<office:spreadsheet><table:table table:name=\"Form\">{all}<table:table-column/><table:table-row><table:table-cell office:value-type=\"string\"><text:p>A sheet</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet>"
                : $"<office:text>{all}<text:p>A form</text:p><text:p>{drawn}</text:p></office:text>") + "</office:body></office:document-content>");
    }

    /// <summary>A database whose forms are these, in German.</summary>
    static Database Filling(string more, params byte[][] pages)
    {
        var book = Workbook.Open(Hsql(Shop, "<db:forms>" + string.Concat(pages.Select((_, i) => $"<db:component db:name=\"F{i}\" xlink:href=\"forms/Obj{i}\"/>")) + "</db:forms>" + more, ShopStyles, [.. pages.Select((d, i) => ($"forms/Obj{i}/content.xml", d))]));
        book.Culture = Culture.Get("de-DE");
        return book.Database!;
    }

    /// <summary>What the controls of a form show of a record: their values, the entry a list has chosen, the rows of a table.</summary>
    static string Shown(Database data, int form = 0, int record = 0)
    {
        using var package = OdfPackage.Open(data.Forms[form].Written(record));
        return string.Join(", ", OdfPackage.Xml(package.Read("content.xml")).Descendants(OdfNs.Office + "forms").Descendants().Where(e => e.Name.Namespace == OdfNs.Form && e.Parent!.Name.LocalName == "form" && e.Name.LocalName != "form" && e.Attribute(OdfNs.Form + "name") != null).Select(One));
        static string? Of(XElement e, string name) => (string?)e.Attribute(OdfNs.Form + name);
        static string One(XElement e) => Of(e, "name") + "=" + (e.Name.LocalName switch
        {
            "checkbox" => Of(e, "current-state"), "radio" => Of(e, "current-selected"), "image-frame" => Of(e, "image-data"),
            "listbox" => string.Join("/", e.Elements(OdfNs.Form + "option").Select(o => Of(o, "label") + (Of(o, "current-selected") == "true" ? "*" : ""))),
            "combobox" => Of(e, "current-value") + "(" + string.Join("/", e.Elements(OdfNs.Form + "item").Select(o => Of(o, "label"))) + ")",
            "grid" => string.Join("/", e.Elements(FreeSlate.Docx.Wml.Own + "row").Select(r => string.Join("|", r.Elements().Select(c => c.Value + ((string?)c.Attribute(OdfNs.Fo + "text-align") switch { "end" => ">", "center" => "^", _ => "" }))))),
            _ => Of(e, "current-value"),
        });
    }

    void Forms()
    {
        Fields();
        Days();
        Records();
        Links();
        Grids();
        Entries();
        FormSheets();
        DamagedForms();
    }

    /// <summary>What each kind of field shows of each kind of value.</summary>
    void Fields()
    {
        var all = Control("formatted-text", "No", "form:data-field=\"ID\"", "FormattedField") + Control("text", "Title", "form:data-field=\"Title\"", "TextField") + Control("formatted-text", "Amount", "form:data-field=\"Amount\" form:min-value=\"-1000000\" form:max-value=\"1000000\"", "NumericField")
            + Control("number", "Money", "form:data-field=\"Amount\"", "CurrencyField") + Control("date", "Day", "form:data-field=\"Day\"", "DateField") + Control("time", "Clock", "form:data-field=\"Clock\"", "TimeField") + Control("checkbox", "Paid", "form:data-field=\"Paid\"")
            + Control("radio", "Big", "form:data-field=\"Kind\" form:value=\"big\"") + Control("radio", "Small", "form:data-field=\"Kind\" form:value=\"small\"") + Control("textarea", "Memo", "form:data-field=\"Memo\"", inner: "<text:p>old</text:p>")
            + Control("image-frame", "Photo", "form:data-field=\"Photo\"") + Control("formatted-text", "Moment", "form:data-field=\"Moment\"", "FormattedField") + Control("text", "Rate", "form:data-field=\"Rate\"") + Control("text", "Yes", "form:data-field=\"Paid\"") + Control("text", "Hour", "form:data-field=\"Clock\"") + Control("formatted-text", "Yes2", "form:data-field=\"Paid\"", "FormattedField")
            + Control("text", "Free", "form:value=\"first\" form:current-value=\"now\"") + Control("text", "Wrong", "form:data-field=\"Nowhere\" form:current-value=\"mine\"") + Control("formatted-text", "Pattern", "form:data-field=\"Kind\"", "PatternField", "", ("EditMask", "CCCCC"), ("LiteralMask", "_____")) + Control("text", "Day2", "form:data-field=\"Day\"") + Control("pattern", "Day3", "form:data-field=\"Day\"", "PatternField", "", ("EditMask", "NNLNNLaN"), ("LiteralMask", "__/__/__"));
        var styled = Control("formatted-text", "a", "form:data-field=\"Amount\"", "FormattedField") + Control("formatted-text", "b", "form:data-field=\"Day\"", "FormattedField") + Control("formatted-text", "c", "form:data-field=\"Paid\"", "FormattedField") + Control("formatted-text", "d", "form:data-field=\"Title\"", "FormattedField")
            + Control("formatted-text", "e", "form:data-field=\"Title\"", "FormattedField", "", ("TreatAsNumber", "false")) + Control("formatted-text", "f", "form:data-field=\"ID\"", "FormattedField") + Control("date", "g", "form:data-field=\"Moment\"") + Control("time", "h", "form:data-field=\"Moment\"") + Control("number", "i", "form:data-field=\"Title\"") + Control("number", "j", "form:data-field=\"Day\"");
        var data = Filling("", Page(Form("Sales", all)), Page(Form("Sales", styled), false, ("a", "gsum"), ("b", "gday"), ("c", "gyes"), ("d", "gsum"), ("e", "gsum"), ("f", "gday")));
        // Texts of numbers have the places of their column, days are as short as the language writes them; a box that knows no third state is not checked by nothing.
        Is("the fields of the first record", "No=1, Title=First sale, Amount=1234.50, Money=1234.50, Day=2020-01-05, Clock=PT13H45M10S, Paid=checked, Big=true, Small=false, Memo=A memo\nof two lines, Photo=Pictures/Database1.png, Moment=04.03.21 05:06, Rate=0,13, Yes=true, Hour=13:45:10, Yes2=WAHR, Free=now, Wrong=mine, Pattern=BIG__, Day2=05.01.20, Day3=05/01/__", Shown(data));
        Is("those of the second", "No=2, Title=Second sale, Amount=-20.25, Money=-20.25, Day=2020-02-06, Clock=PT8H5M0S, Paid=unchecked, Big=false, Small=true, Memo=Another memo, Photo=, Moment=31.12.21 23:59, Rate=2,5, Yes=false, Hour=08:05:00, Yes2=FALSCH, Free=now, Wrong=mine, Pattern=SMALL, Day2=06.02.20, Day3=06/02/__", Shown(data, 0, 1));
        data.Book.Culture = Culture.Get("en-US");
        Is("the first in English", "No=1, Title=First sale, Amount=1234.50, Money=1234.50, Day=2020-01-05, Clock=PT13H45M10S, Paid=checked, Big=true, Small=false, Memo=A memo\nof two lines, Photo=Pictures/Database1.png, Moment=03/04/21 05:06 AM, Rate=0.13, Yes=true, Hour=01:45:10 PM, Yes2=TRUE, Free=now, Wrong=mine, Pattern=BIG__, Day2=01/05/20, Day3=01/05/__", Shown(data));
        data.Book.Culture = Culture.Get("de-DE");
        Is("and those of nothing", "No=3, Title=Third sale, Amount=, Money=, Day=, Clock=, Paid=unchecked, Big=false, Small=false, Memo=, Photo=, Moment=, Rate=, Yes=, Hour=, Yes2=, Free=now, Wrong=mine, Pattern=_____, Day2=, Day3=__/__/__", Shown(data, 0, 2));
        // The number of a value stays one where the field has a number format; days before March 1900, which cells count otherwise, stand as text.
        Is("fields with a number format, and values of another kind", "a=1234.50, b=43835, c=WAHR, d=0, e=First sale, f=31.12.1899, g=2021-03-04, h=PT5H6M7S, i=0, j=43835", Shown(data, 1));
        using (var package = OdfPackage.Open(data.Forms[0].Written(0)))
            Is("its picture lies in the document", Convert.ToHexString(Picture), Convert.ToHexString(package.Read("Pictures/Database1.png")));
        using var text = data.Forms[0].OpenText();
        Is("opened it is a text", "A form", Lines(text).First());
        // The signs of numbers are those of the workbook's language, whatever language the thread speaks.
        var speaks = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("de-DE");
            data.Book.Culture = Culture.Get("en-US");
            using var english = data.Forms[1].OpenText();
            // Looked at as a text of Word, whose words stand: a file of OpenDocument would say its fields anew.
            var said = Encoding.UTF8.GetString(Files(english.ToArray())["word/document.xml"]).Split('>').Select(p => p.Split('<')[0]).ToList();
            Is("a field in the language of the workbook", (true, "de-DE"), (said.Contains("1,234.50") || said.Contains("1234.50"), CultureInfo.CurrentCulture.Name));
        }
        finally
        {
            CultureInfo.CurrentCulture = speaks;
        }

        // How a table is shown goes for the fields of its columns, through queries and statements alike.
        const string Looks = "<db:queries><db:query db:name=\"All\" db:command=\"SELECT &quot;Amount&quot; AS &quot;A&quot;, &quot;Day&quot; FROM &quot;Sales&quot;\"/></db:queries><db:table-representations><db:table-representation db:name=\"Sales\"><db:columns><db:column db:name=\"Amount\" db:style-name=\"formsum\"/><db:column db:name=\"Day\" db:style-name=\"formday\"/></db:columns></db:table-representation></db:table-representations>";
        var fields = Control("text", "A", "form:data-field=\"Amount\"") + Control("formatted-text", "D", "form:data-field=\"Day\"", "FormattedField");
        var looks = Filling(Looks, Page(Form("Sales", fields)), Page(Form("All", fields.Replace("\"Amount\"", "\"A\"", StringComparison.Ordinal), "query")), Page(Form("SELECT * FROM \"Sales\" WHERE \"ID\" = 2", fields, "command")));
        Is("number formats of the table's view", "A=1.234,500 €, D=2020-01-05; A=1.234,500 €, D=2020-01-05; A=-20,250 €, D=2020-02-06", string.Join("; ", Shown(looks), Shown(looks, 1), Shown(looks, 2)));
    }

    /// <summary>Days and times nobody gave a format, as LibreOffice writes them in some of its languages.</summary>
    void Days()
    {
        static string Said(string language)
        {
            var culture = Culture.Get(language);
            return $"{language}: {OdfDays.Day(new DateTime(2020, 1, 5), culture)}, {OdfDays.Time(new TimeSpan(13, 45, 10), culture)}, {OdfDays.Moment(new DateTime(2021, 3, 4, 5, 6, 7), culture)}";
        }
        foreach (var said in new[] { "de-DE: 05.01.20, 13:45:10, 04.03.21 05:06", "en-US: 01/05/20, 01:45:10 PM, 03/04/21 05:06 AM", "en-GB: 05/01/20, 13:45:10, 04/03/21 05:06", "fr-FR: 05/01/20, 13:45:10, 04/03/21 05:06",
            "it-IT: 05/01/2020, 13:45:10, 04/03/2021 05:06", "sl-SI: 05.01.20, 13:45:10, 04.03.21 05:06", "sv-SE: 2020-01-05, 13:45:10, 21-03-04 05:06", "nb-NO: 05.01.2020, 13:45:10, 04.03.21 05:06",
            "pl-PL: 5.01.2020, 13:45:10, 2021-03-04 05:06", "es-MX: 05/01/20, 13:45:10, 04/03/21 05:06", "ja-JP: 1月5日, 13:45:10, 2021/3/4 5:06", "zh-CN: 20年1月5日, 13:45:10, 2021/03/04 05:06:07" })
            Is("days and times in " + said[..5], said, Said(said[..5]));
        Is("midnight, noon and a day long ago", "12:00:00 AM 12:00:00 PM 12/31/99", OdfDays.Time(TimeSpan.Zero, Culture.Get("en-US")) + " " + OdfDays.Time(new TimeSpan(12, 0, 0), Culture.Get("en-US")) + " " + OdfDays.Day(new DateTime(1899, 12, 31), Culture.Get("en-US")));
    }

    /// <summary>Which records a form goes through, and what it shows without any.</summary>
    void Records()
    {
        const string Title = "form:data-field=\"Title\"";
        var fields = Control("text", "T", Title + " form:value=\"new\"") + Control("checkbox", "B", "form:data-field=\"Paid\" form:state=\"checked\"") + Control("checkbox", "B3", "form:data-field=\"Paid\" form:is-tristate=\"true\"") + Control("date", "D", "form:data-field=\"Day\" form:value=\"2001-02-03\"");
        var none = Control("text", "T", "form:data-field=\"Name\" form:value=\"new\" form:current-value=\"old\"") + Control("checkbox", "B", "form:data-field=\"Paid\" form:state=\"checked\"") + Control("checkbox", "C", "form:data-field=\"Paid\"");
        const string Query = "<db:queries><db:query db:name=\"Paid sales\" db:command=\"SELECT * FROM &quot;Sales&quot; WHERE &quot;Paid&quot; = TRUE\"/></db:queries>";
        var data = Filling(Query, Page(Form("Sales", fields)), Page(Form("SELECT * FROM \"Sales\"", Control("text", "T", Title), "command", "form:apply-filter=\"true\" form:filter=\"&quot;ID&quot; &gt; 1\" form:order=\"&quot;Title&quot; DESC\"")), Page(Form("Paid sales", Control("text", "T", Title), "query")),
            Page(Form("Sales", Control("text", "T", Title), attributes: "form:apply-filter=\"false\" form:filter=\"&quot;ID&quot; &gt; 1\"")), Page(Form("Sales", Control("text", "T", Title), attributes: "form:filter=\"&quot;ID&quot; &gt; 1\"")), Page(Form("None", none)), Page(Form("Nowhere", none)),
            Page(Form("SELECT * FROM \"Sales\" WHERE \"ID\" = :which", Control("text", "T", Title), "command")), Page("<form:form form:name=\"Free\">" + Control("text", "T", "form:current-value=\"mine\"") + "</form:form>"), Page(Form("SELECT \"Title\" FROM \"Sales\"", Control("text", "T", Title), "command", "form:order=\"&quot;ID&quot; DESC\"")));
        Is("a record that has nothing: a box that knows a third state is in it", "T=Third sale, B=checked, B3=unknown, D=", Shown(data, 0, 2));
        Is("a filter and an order of the form", "T=Third sale; T=Second sale", Shown(data, 1) + "; " + Shown(data, 1, 1));
        Is("the records of a query", "1: T=First sale", data.Forms[2].Records().Rows.Count + ": " + Shown(data, 2));
        Is("a filter that is not applied, and one that nothing is said of", "T=First sale; T=Second sale", Shown(data, 3) + "; " + Shown(data, 4));
        Is("without any record what a new one begins with", "T=new, B=checked, C=unchecked", Shown(data, 5));
        Is("without its table as it is", "T=old, B=, C=", Shown(data, 6));
        Is("nor with a parameter nobody gives", "T=", Shown(data, 7));
        data.Parameters["which"] = 2;
        Is("with one", "T=Second sale", Shown(data, 7));
        Is("a form that asks nothing", "0: T=mine", data.Forms[8].Records().Rows.Count + ": " + Shown(data, 8));
        Is("an order by what the statement does not ask for", "T=Third sale", Shown(data, 9));
        var records = data.Forms[0].Records();
        Is("the records themselves", ("3 of 12", "Second sale"), ($"{records.Rows.Count} of {records.Columns.Count}", (string?)records.Rows[1][2] ?? ""));
        Refused<ArgumentOutOfRangeException>("a record there is not", () => data.Forms[0].OpenText(3));
        Refused<ArgumentOutOfRangeException>("nor one before the first", () => data.Forms[0].OpenText(-1));
        Refused<ArgumentOutOfRangeException>("a second one of a form that asks nothing", () => data.Forms[8].OpenText(1));
        data.Book.Sheets.First(s => s.Name == "Sales").Enter("C2", "Changed");
        Is("a form shows what the sheet has now", "T=Changed", Shown(data, 2));
        var elsewhere = Workbook.Open(Base("<db:data-source><db:connection-data><db:connection-resource xlink:href=\"sdbc:dbase:file:///opt/data\"/></db:connection-data></db:data-source><db:forms><db:component db:name=\"F\" xlink:href=\"forms/Obj1\"/></db:forms>", "", ("forms/Obj1/content.xml", Page(Form("Sales", none))))).Database!;
        Is("of a database elsewhere it is as the file has it", "0: T=old, B=, C=", elsewhere.Forms[0].Records().Rows.Count + ": " + Shown(elsewhere));
    }

    /// <summary>Forms within forms: the records that belong to the one around them.</summary>
    void Links()
    {
        string Within(string command, string master, string detail, string kind = "table", string inner = "", string name = "S") =>
            Form(command, Control("text", name, "form:data-field=\"Title\" form:value=\"new\"") + inner, kind, $"form:master-fields=\"{Xml(master)}\" form:detail-fields=\"{Xml(detail)}\"");
        static byte[] Region(string inner) => Page(Form("Regions", Control("text", "R", "form:data-field=\"Name\"") + inner));
        const string Query = "<db:queries><db:query db:name=\"Of region\" db:command=\"SELECT * FROM &quot;Sales&quot; WHERE &quot;Region&quot; = :which AND &quot;ID&quot; &gt; 1\"/></db:queries>";
        var data = Filling(Query, Region(Within("Sales", "\"RID\"", "\"Region\"")), Region(Within("Sales", "RID", "Region")), Region(Within("SELECT * FROM \"Sales\" WHERE \"Region\" = :which", "\"RID\"", "\"which\"", "command")),
            Region(Within("Of region", "\"RID\"", "\"which\"", "query")), Region(Within("Sales", "\"RID\",\"Nowhere\"", "\"Region\",\"ID\"")),
            Region(Within("Sales", "\"RID\"", "\"Region\"", "table", Within("SELECT \"Name\" AS \"Title\", \"RID\" FROM \"Regions\"", "\"Region\"", "\"RID\"", "command", "", "T"))), Page(Form("None", Within("Sales", "\"ID\"", "\"ID\""))));
        Is("a form within a form", "R=North, S=First sale; R=South, S=Second sale; R=East, S=new", string.Join("; ", Shown(data), Shown(data, 0, 1), Shown(data, 0, 2)));
        Is("its links without quotation marks", "R=South, S=Second sale", Shown(data, 1, 1));
        Is("through a parameter of its statement", "R=South, S=Second sale", Shown(data, 2, 1));
        Is("and of a query it asks", "R=North, S=Third sale", Shown(data, 3));
        data.Parameters["which"] = 2;
        Is("the form around it says more than the caller", "R=North, S=Third sale", Shown(data, 3));
        Is("a link that is none counts nothing", "R=South, S=Second sale", Shown(data, 4, 1));
        Is("three forms within each other", "R=South, S=Second sale, T=South; R=East, S=new, T=new", Shown(data, 5, 1) + "; " + Shown(data, 5, 2));
        Is("within a form without records", "S=new", Shown(data, 6));
    }

    /// <summary>Tables of rows in a form.</summary>
    void Grids()
    {
        static string Column(string tag, string label, string attributes, string kind = "", string style = "", params (string Name, string Value)[] properties) =>
            $"<form:column form:name=\"{label}\" form:label=\"{label}\"{(kind.Length > 0 ? $" form:control-implementation=\"ooo:{kind}\"" : "")}{(style.Length > 0 ? $" form:text-style-name=\"{style}\"" : "")}><form:{tag} {attributes}>{Said(properties)}</form:{tag}></form:column>";
        var columns = Column("formatted-text", "No", "form:data-field=\"ID\"", "FormattedField") + Column("text", "Title", "form:data-field=\"Title\"", "TextField") + Column("text", "Gone", "form:data-field=\"Title\"", "TextField", "", ("Hidden", "true")) + Column("text", "A", "form:data-field=\"Amount\"", "TextField")
            + Column("formatted-text", "B", "form:data-field=\"Amount\"", "FormattedField", "psum") + Column("formatted-text", "C", "form:data-field=\"Amount\"", "CurrencyField", "", ("CurrencySymbol", "EUR")) + Column("date", "D", "form:data-field=\"Day\"", "DateField") + Column("time", "E", "form:data-field=\"Clock\"", "TimeField")
            + Column("checkbox", "F", "form:data-field=\"Paid\"", "CheckBox") + Column("listbox", "G", "form:data-field=\"Region\" form:bound-column=\"1\" form:list-source-type=\"sql\" form:list-source=\"SELECT &quot;Name&quot;, &quot;RID&quot; FROM &quot;Regions&quot;\"", "ListBox") + Column("text", "H", "", "TextField");
        string Table(string command, string attributes = "", string inner = "") => Form(command, Control("grid", "G", inner: inner.Length > 0 ? inner : columns), "table", attributes);
        var few = Column("text", "Name", "form:data-field=\"Name\"") + Column("checkbox", "Paid", "form:data-field=\"Paid\"");
        var rows = string.Concat(Enumerable.Range(1, 40).Select(i => $"INSERT INTO \"None\" VALUES({i},'n{i}',NULL)\n"));
        var data = Filling("", Page(Table("Sales")), Page(Table("Sales", "form:allow-inserts=\"false\" form:filter=\"&quot;ID&quot; = 2\"")), Page(Table("None", "", few)), Page(Form("Regions", Control("text", "R", "form:data-field=\"Name\"") + Table("Sales", "form:master-fields=\"&quot;RID&quot;\" form:detail-fields=\"&quot;Region&quot;\"", Column("text", "T", "form:data-field=\"Title\"")))));
        const string Second = "2>|Second sale|-20,25>|-20,25>|-20,25 EUR>|06.02.20>|08:05|☐^|South|";
        Is("a table with its rows, and an empty one for a new record", "G=1>|First sale|1234,50>|1.234,50>|1234,50 EUR>|05.01.20>|13:45|☒^|North|/" + Second + "/3>|Third sale||||||☐^|North|/|||||||||", Shown(data));
        Is("without the empty one", "G=" + Second, Shown(data, 1));
        data.Book.Culture = Culture.Get("en-US");
        Is("in English", "G=2>|Second sale|-20.25>|-20.25>|-EUR20.25>|02/06/20>|08:05|☐^|South|", Shown(data, 1));
        data.Book.Culture = Culture.Get("de-DE");
        Is("without any row", "G=|☐^", Shown(data, 2));
        Is("the rows that belong to a record", "R=North, G=First sale/Third sale/; R=South, G=Second sale/", Shown(data, 3) + "; " + Shown(data, 3, 1));
        var many = Workbook.Open(Hsql(Shop + rows, "<db:forms><db:component db:name=\"F\" xlink:href=\"forms/Obj1\"/></db:forms>", "", ("forms/Obj1/content.xml", Page(Table("None", "", few), false, ("G", "g"))))).Database!;
        Is("as many rows as there is room for", "G=n1|☐^/n2|☐^/n3|☐^/n4|☐^/n5|☐^", Shown(many));
        Is("the record it stands at is among them", "G=n26|☐^/n27|☐^/n28|☐^/n29|☐^/n30|☐^", Shown(many, 0, 29));
    }

    /// <summary>Where lists have their entries from, and which of them is chosen.</summary>
    void Entries()
    {
        static string List(string name, string field, string type, string source, string bound = "", string inner = "", string tag = "listbox") =>
            Control(tag, name, $"{(field.Length > 0 ? $"form:data-field=\"{field}\" " : "")}form:list-source-type=\"{type}\" form:list-source=\"{Xml(source)}\"{(bound.Length > 0 ? $" form:bound-column=\"{bound}\"" : "")}", inner: inner);
        const string Regions = "SELECT \"Name\", \"RID\" FROM \"Regions\"";
        var lists = List("a", "Region", "sql", Regions, "1") + List("b", "Region", "sql", Regions) + List("c", "Region", "sql-pass-through", "SELECT \"RID\" FROM \"Regions\"", "0") + List("d", "Region", "table", "Regions") + List("e", "Region", "query", "By name") + List("f", "", "table-fields", "Regions") + List("g", "Region", "table", "Nowhere")
            + List("h", "Kind", "value-list", "", "", "<form:option form:label=\"Large\" form:value=\"big\"/><form:option form:label=\"Little\" form:value=\"small\"/>") + List("i", "Kind", "sql", "SELECT DISTINCT \"Kind\" FROM \"Sales\" WHERE \"Kind\" IS NOT NULL", tag: "combobox") + List("j", "Kind", "value-list", "", "", "<form:item form:label=\"one\"/>", "combobox");
        var data = Filling("<db:queries><db:query db:name=\"By name\" db:command=\"SELECT &quot;Name&quot;, &quot;RID&quot; FROM &quot;Regions&quot; ORDER BY &quot;Name&quot;\"/></db:queries>", Page(Form("Sales", lists)));
        Is("the entries of lists and the chosen ones", "a=North*/South/East, b=North*/South/East, c=1*/2/3, d=1/2/3, e=East/North*/South, f=RID/Name/Chief, g=, h=Large*/Little, i=big(big/small), j=big(one)", Shown(data));
        Is("those of another record", "a=North/South*/East, b=North/South*/East, c=1/2*/3, d=1/2/3, e=East/North/South*, f=RID/Name/Chief, g=, h=Large/Little*, i=small(big/small), j=small(one)", Shown(data, 0, 1));
        Is("of nothing none is chosen", "h=Large/Little, i=(big/small), j=(one)", string.Join(", ", Shown(data, 0, 2).Split(", ").Skip(7)));
    }

    /// <summary>A form that is a workbook.</summary>
    void FormSheets()
    {
        var data = Filling("", Page(Form("Sales", Control("text", "T", "form:data-field=\"Title\"") + Control("number", "A", "form:data-field=\"Amount\"")), isSheet: true));
        Is("a form that is a workbook", (true, "T=Second sale, A=-20.25"), (data.Forms[0].IsSheet, Shown(data, 0, 1)));
        using var book = data.Forms[0].OpenSheet(1);
        Is("opened", "A sheet", book.Sheets[0].Text(0, 0));
        // A form may stand in the content of the database itself, as a document of its own.
        var within = Encoding.UTF8.GetString(Page(Form("Sales", Control("text", "T", "form:data-field=\"Title\"")))).Replace("office:document-content", "office:document", StringComparison.Ordinal).Replace("<?xml version=\"1.0\" encoding=\"UTF-8\"?>", "", StringComparison.Ordinal)
            .Replace("office:version=\"1.3\"", "office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.text\"", StringComparison.Ordinal);
        var inside = Workbook.Open(Hsql(Shop, $"<db:forms><db:component db:name=\"F\">{within}</db:component></db:forms>")).Database!;
        Is("a form in the content of the database", (false, "A form"), (inside.Forms[0].IsSheet, Lines(inside.Forms[0].OpenText(1)).First()));
        Is("filled as others", true, Encoding.UTF8.GetString(inside.Forms[0].Written(1)).Contains("form:current-value=\"Second sale\"", StringComparison.Ordinal));
    }

    /// <summary>Damaged forms end in the exception of damaged files, or show what there is; none goes on without an end.</summary>
    void DamagedForms()
    {
        var deep = string.Concat(Enumerable.Repeat("<form:form form:command=\"Regions\" form:command-type=\"table\">", 300)) + Control("text", "T", "form:data-field=\"Name\"") + string.Concat(Enumerable.Repeat("</form:form>", 300));
        var data = Filling("<db:queries><db:query db:name=\"Q\" db:command=\"SELECT * FROM &quot;Q&quot;\"/></db:queries>", Encoding.UTF8.GetBytes("<office:document-content"), Page(deep), Page(Form("Q", Control("text", "T", "form:data-field=\"Name\""), "query")),
            Page(Form("SELECT", Control("text", "T", "form:data-field=\"Name\""), "command")), Page(Form("Regions", Control("text", "T", "form:data-field=\"Name\""), attributes: "form:filter=\"not a condition\"")), Page(Form("Regions", Control("listbox", "L", "form:data-field=\"RID\" form:list-source-type=\"sql\" form:list-source=\"SELECT\" form:bound-column=\"-7\""))));
        Refused<InvalidDataException>("a form that is no markup", () => data.Forms[0].OpenText());
        Is("one that is no markup is no workbook", false, data.Forms[0].IsSheet);
        Is("forms without an end", true, data.Forms[1].Written(0).Length > 0);
        Is("a query that asks itself", "T=", Shown(data, 2));
        Is("a statement that is none", "T=", Shown(data, 3));
        Is("a condition that is none", "T=", Shown(data, 4));
        Is("a list whose statement is none", "L=", Shown(data, 5));
        // A database takes signs markup has no place for.
        var signs = Filling("", Page(Form("SELECT 'a' || CHAR(1) || 'b' || CHAR(65535) || CHAR(55357) AS \"T\" FROM \"Regions\"", Control("text", "T", "form:data-field=\"T\"") + Control("combobox", "C", "form:data-field=\"T\" form:list-source-type=\"sql\" form:list-source=\"SELECT 'x' || CHAR(2) FROM &quot;Regions&quot;\""), "command")));
        Is("signs that markup does not know", ("T=ab, C=ab(x/x/x)", "A form"), (Shown(signs), Lines(signs.Forms[0].OpenText()).First()));
        var whole = Page(Form("Sales", Control("text", "T", "form:data-field=\"Title\"") + Control("grid", "G", inner: "<form:column><form:text form:data-field=\"Title\"/></form:column><form:column/>")));
        for (var length = 0; length < whole.Length; length += 211)
        {
            try
            {
                Filling("", whole[..length]).Forms[0].Written(0);
            }
            catch (InvalidDataException)
            {
            }
        }
        Is("a form cut anywhere", true, true);
    }
}
