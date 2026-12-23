using System.IO.Compression;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Queries;

/// <summary>
/// Connections kept in a workbook: what is written for each kind and what becomes of names, passwords and deleted ones
/// (measured with Excel 16 through Connections.Add2, WorkbookConnection and QueryTables.Add).
/// </summary>
sealed class ConnectionSteps : SmallSteps
{
    public override string Name => "connections";

    public override void Run(string folder)
    {
        Made(folder);
        Names();
        Settings();
        Parameters();
        Followed();
    }

    /// <summary>What the part of the connections says once the workbook is saved, without the head.</summary>
    static string Part(Workbook book, string folder)
    {
        var path = Path.Combine(folder, "connections.xlsx");
        book.Save(path);
        using var zip = ZipFile.OpenRead(path);
        if (zip.GetEntry("xl/connections.xml") is not { } entry)
            return "";
        using var reader = new StreamReader(entry.Open());
        var text = reader.ReadToEnd();
        return text[text.IndexOf("<connection ", StringComparison.Ordinal)..text.IndexOf("</connections>", StringComparison.Ordinal)];
    }

    void Made(string folder)
    {
        using var book = Workbook.Create();
        var ole = book.Connections.Add("Ole", ConnectionKind.OleDb, "Provider=SQLOLEDB;Data Source=srv;Password=geheim;User ID=u", "SELECT 1", CommandKind.Sql, "said");
        // Excel writes the same, but for the order of what the element holds.
        Is("OLE DB", "<connection id=\"1\" name=\"Ole\" description=\"said\" type=\"5\" refreshedVersion=\"0\" background=\"1\"><dbPr connection=\"Provider=SQLOLEDB;Data Source=srv;Password=geheim;User ID=u\" command=\"SELECT 1\" /></connection>",
            Part(book, folder).Replace("\"/>", "\" />", StringComparison.Ordinal));
        Is("a password is told", true, ole.HasPassword);
        Is("and not shown", "Provider=SQLOLEDB;Data Source=srv;User ID=u", ole.ConnectionString);
        var odbc = book.Connections.Add("Odbc", ConnectionKind.Odbc, "DSN=x;UID=u;PWD=geheim;", "SELECT 2");
        Is("ODBC loses it", false, odbc.HasPassword);
        var cube = book.Connections.Add("Cube", ConnectionKind.OleDb, "Provider=MSOLAP;Data Source=srv", "Sales", CommandKind.Cube);
        Is("a cube", CommandKind.Cube, cube.CommandKind);
        ole.Delete();
        odbc.Delete();
        Is("only the cube is left", "<connection id=\"3\" name=\"Cube\" type=\"5\" refreshedVersion=\"0\" background=\"1\"><dbPr connection=\"Provider=MSOLAP;Data Source=srv\" command=\"Sales\" commandType=\"1\" />"
            + "<olapPr sendLocale=\"1\" rowDrillCount=\"1000\" /></connection>", Part(book, folder).Replace("\"/>", "\" />", StringComparison.Ordinal));
        cube.Delete();
        Is("no part without connections", "", Part(book, folder));
        Is("gone", false, cube.Exists);
        Refused<InvalidOperationException>("a connection that is gone", () => cube.Name = "x");
        Refused<ArgumentException>("a connection to the data model made by hand", () => book.Connections.Add("m", ConnectionKind.Model, "x"));
    }

    void Names()
    {
        using var book = Workbook.Create();
        book.Culture = Culture.DeDE;
        foreach (var name in new[] { "Ole", "Ole", "ole", "" })
            book.Connections.Add(name, ConnectionKind.OleDb, "Provider=x");
        Is("names made free", "Ole|Ole1|ole2|Verbindung", string.Join('|', book.Connections));
        Refused<InvalidOperationException>("a name that is taken", () => book.Connections["Ole1"]!.Name = "OLE");
        Refused<InvalidOperationException>("no name", () => book.Connections["Ole1"]!.Name = "");
        book.Connections["Ole1"]!.Name = "OLE1";
        Is("another case", "Ole|OLE1|ole2|Verbindung", string.Join('|', book.Connections));
    }

    void Settings()
    {
        using var book = Workbook.Create();
        var one = book.Connections.Add("Text", ConnectionKind.Text, @"C:\data\one.txt");
        var text = one.Text!;
        (text.Tab, text.Semicolon, text.Other, text.Quote, text.FirstRow, text.CodePage, text.DecimalSeparator, text.ThousandsSeparator) = (false, true, '|', '\'', 3, 65001, ",", ".");
        text.Types = [TextColumnKind.Text, TextColumnKind.DayMonthYear, TextColumnKind.Skip];
        Is("a text file", "C:\\data\\one.txt False True | ' 3 65001 , . Text,DayMonthYear,Skip", $"{text.File} {text.Tab} {text.Semicolon} {text.Other} {text.Quote} {text.FirstRow} {text.CodePage} {text.DecimalSeparator} {text.ThousandsSeparator} {string.Join(',', text.Types)}");
        text.Delimited = false;
        text.Widths = [5, 3];
        Is("fixed widths", "5,3 Text,DayMonthYear,Skip", $"{string.Join(',', text.Widths)} {string.Join(',', text.Types)}");
        one.RefreshOnOpen = true;
        one.RefreshEvery = 30;
        one.RefreshWithAll = false;
        one.InBackground = false;
        Is("refreshing", "True 30 False False", $"{one.RefreshOnOpen} {one.RefreshEvery} {one.RefreshWithAll} {one.InBackground}");
        Refused<ArgumentOutOfRangeException>("a refresh every minus one minutes", () => one.RefreshEvery = -1);
        var web = book.Connections.Add("Page", ConnectionKind.Web, "https://example.com/page").Web!;
        web.Tables = ["1", "prices"];
        web.Formats = WebFormats.RichText;
        web.DatesAsText = true;
        Is("a page", "https://example.com/page True 1,prices RichText True", $"{web.Address} {web.TablesOnly} {string.Join(',', web.Tables)} {web.Formats} {web.DatesAsText}");
        Is("no command", "", one.Command);
        Refused<InvalidOperationException>("a command for a page", () => book.Connections["Page"]!.Command = "x");
    }

    void Parameters()
    {
        using var book = Workbook.Create();
        var one = book.Connections.Add("Odbc", ConnectionKind.Odbc, "DSN=x", "SELECT * FROM t WHERE a=? AND b=?");
        one.AddParameter("a", "Which a?");
        one.AddParameter("b").Follow(book.Sheets[0], new CellRef(2, 1), refreshOnChange: true);
        Is("parameters", "a Prompt Which a? |b Cell  Sheet1!$B$3", string.Join('|', one.Parameters.Select(p => $"{p.Name} {p.Source} {p.Prompt} {p.Cell}")));
        one.Parameters[0].Set(CellValue.From(4.5));
        Is("a value", "Value 4.5", FormattableString.Invariant($"{one.Parameters[0].Source} {one.Parameters[0].Value.Number}"));
        one.ClearParameters();
        Is("none", 0, one.Parameters.Count);
    }

    /// <summary>The connection of a query and the query's name.</summary>
    void Followed()
    {
        using var book = Workbook.Create();
        var query = book.Queries.Add("Sales 2024", "1");
        var one = book.Connections.Add("Query - Sales 2024", ConnectionKind.OleDb, "Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=\"Sales 2024\";Extended Properties=\"\"", "SELECT * FROM [Sales 2024]",
            description: "Connection to the 'Sales 2024' query in the workbook.");
        Is("the query of a connection", "Sales 2024", one.Query?.Name);
        query.Name = "Orders";
        Is("the connection follows", "Query - Orders;Connection to the 'Orders' query in the workbook.;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Orders;Extended Properties=\"\";SELECT * FROM [Orders]",
            $"{one.Name};{one.Description};{one.ConnectionString};{one.Command}");
        one.Name = "Mine";
        query.Name = "Orders 2";
        Is("a name of the user's own stays", "Mine Orders 2", $"{one.Name} {one.Query?.Name}");
        book.History.Begin("rename");
        query.Name = "x";
        book.History.Undo();
        Is("undone", "Orders 2 Orders 2", $"{query.Name} {one.Query?.Name}");
    }
}
