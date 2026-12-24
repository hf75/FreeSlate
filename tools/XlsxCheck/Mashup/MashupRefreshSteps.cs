using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Mashup;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Mashup;

/// <summary>
/// Queries of a workbook that read files, addresses, other workbooks and databases, as the editor of Power Query writes them:
/// loaded and refreshed with a program's source of connections behind them.
/// </summary>
sealed class MashupRefreshSteps : SmallSteps
{
    public override string Name => "m-refresh";

    const string Orders = """
        let
            Source = Csv.Document(File.Contents("C:\data\orders.csv"),[Delimiter=";", Columns=3, Encoding=65001, QuoteStyle=QuoteStyle.None]),
            #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
            #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Item", type text}, {"Day", type date}, {"Count", Int64.Type}})
        in
            #"Changed Type"
        """;

    const string Prices = """
        let
            Source = Json.Document(Web.Contents("https://example.com/prices", [Query=[day="1"], Headers=[Accept="application/json"]])),
            #"Converted to Table" = Table.FromList(Source, Splitter.SplitByNothing(), null, null, ExtraValues.Error),
            #"Expanded Column1" = Table.ExpandRecordColumn(#"Converted to Table", "Column1", {"item", "price"}, {"item", "price"}),
            #"Changed Type" = Table.TransformColumnTypes(#"Expanded Column1",{{"item", type text}, {"price", type number}})
        in
            #"Changed Type"
        """;

    const string Sums = """
        let
            Source = Table.NestedJoin(Orders, {"Item"}, Prices, {"item"}, "Prices", JoinKind.LeftOuter),
            #"Expanded Prices" = Table.ExpandTableColumn(Source, "Prices", {"price"}, {"price"}),
            #"Inserted Multiplication" = Table.AddColumn(#"Expanded Prices", "Sum", each [Count] * [price], type number),
            #"Removed Columns" = Table.RemoveColumns(#"Inserted Multiplication",{"Day", "Count", "price"})
        in
            #"Removed Columns"
        """;

    /// <summary>A program's files, pages and tables by what is asked for; one that takes its time, as those of a program do.</summary>
    sealed class Source : IConnectionSource
    {
        public Dictionary<string, object> All { get; } = [];
        public List<ConnectionRequest> Asked { get; } = [];

        public async ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel) => await Found(request, cancel) as SourceTable;

        public async ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel) => await Found(request, cancel) switch
        {
            byte[] bytes => bytes,
            string text => Encoding.UTF8.GetBytes(text),
            _ => null,
        };

        async Task<object?> Found(ConnectionRequest request, CancellationToken cancel)
        {
            await Task.Delay(1, cancel);
            Asked.Add(request);
            return All.GetValueOrDefault($"{request.ConnectionString} {request.Command}".TrimEnd()) switch
            {
                Exception error => throw error,
                Func<CancellationToken, Task> wait => await Waited(wait),
                var found => found,
            };

            async Task<object?> Waited(Func<CancellationToken, Task> wait)
            {
                await wait(cancel);
                return "";
            }
        }

        /// <summary>What was asked for since the last time, function by function.</summary>
        public string Told()
        {
            var told = string.Join(" | ", Asked.Select(a => $"{a.Function} {a.ConnectionString} {a.Command}{string.Concat(a.Parameters.Select(p => $" [{p}]"))}".TrimEnd()));
            Asked.Clear();
            return told;
        }
    }

    public override void Run(string folder)
    {
        FilesAndPages();
        Workbooks();
        Databases();
        Failures();
        Hosts();
    }

    static (Workbook Book, Source Source) Made(params string[] sheets)
    {
        var (book, source) = (Workbook.Create(sheets), new Source());
        book.Connections.Sources.Add(new Source());
        book.Connections.Sources.Add(source);
        return (book, source);
    }

    void FilesAndPages()
    {
        var (book, source) = Made("Sums", "Orders", "Page");
        source.All[@"C:\data\orders.csv"] = "Item;Day;Count\r\nPens;2024-01-31;4\r\nInk;2024-02-01;2\r\n";
        source.All["https://example.com/prices?day=1"] = """[{"item": "Ink", "price": 7.5}, {"item": "Pens", "price": 1.25}]""";
        source.All["https://example.com/table.html"] = "<table><tr><th>Name</th><th>Size</th></tr><tr><td>A</td><td>3</td></tr></table>";
        book.Queries.Add("Orders", Orders);
        book.Queries.Add("Prices", Prices);
        book.Queries.Add("Sums", Sums);
        book.Queries.Add("Page", """let Source = Web.Page(Web.Contents("https://example.com/table.html")), Data0 = Source{0}[Data] in Data0""");

        var orders = book.Queries["Orders"]!.Load(LoadPlace.Table(book.Sheets[1], "A1"));
        Is("a query of a file", "Item,Day,Count | Pens,45322,4 | Ink,45323,2", Held(book.Sheets[1], "A1:C3"));
        Is("its dates look as dates", "m/d/yyyy", book.Sheets[1].Style(1, 1).NumberFormatCode);
        Is("what the source is asked", @"File.Contents C:\data\orders.csv", source.Told());
        book.Queries["Sums"]!.Load(LoadPlace.Table(book.Sheets[0], "A1"));
        Is("one of a file and the web", "Item,Sum | Pens,5 | Ink,15", Held(book.Sheets[0], "A1:B3"));
        var web = source.Asked.Single(a => a.Function == "Web.Contents");
        Is("the headers of the formula", "GET Accept=application/json", $"{web.Web!.Method} {string.Join(',', web.Web.Headers.Select(h => $"{h.Key}={h.Value}"))}");
        Is("no connection asks", true, web.Connection == null);
        Is("both are asked once", @"File.Contents C:\data\orders.csv | Web.Contents https://example.com/prices?day=1", string.Join(" | ", source.Told().Split(" | ").Order(StringComparer.Ordinal)));
        book.Queries["Page"]!.Load(LoadPlace.Table(book.Sheets[2], "A1"));
        Is("one of a page", "Name,Size | A,3", Held(book.Sheets[2], "A1:B2"));

        // The file and the page change; "Refresh All" fetches them for every query that reads them.
        source.All[@"C:\data\orders.csv"] = "Item;Day;Count\r\nPens;2024-01-31;4\r\nInk;2024-02-01;3\r\nPaper;2024-02-02;10\r\n";
        source.All["https://example.com/prices?day=1"] = """[{"item": "Ink", "price": 8}, {"item": "Pens", "price": 1.25}, {"item": "Paper", "price": 0.5}]""";
        var results = book.Refresh();
        Is("refreshed", "3 3 1", string.Join(' ', results.Select(r => r.Error ?? r.Rows.ToString(CultureInfo.InvariantCulture)).OrderDescending(StringComparer.Ordinal)));
        Is("the file's new rows", "Item,Day,Count | Pens,45322,4 | Ink,45323,3 | Paper,45324,10", Held(book.Sheets[1], "A1:C4"));
        Is("and those of both", "Item,Sum | Pens,5 | Ink,24 | Paper,5", Held(book.Sheets[0], "A1:B4"));

        // A saved workbook knows its queries and none of the sources.
        using var again = Workbook.Open(book.ToArray());
        var refused = again.Refresh();
        Is("opened again, without a source", true, refused.All(r => r.Error?.StartsWith("[DataSource.Error] The formula asked for the ", StringComparison.Ordinal) == true));
        Is("the cells stay", "Item,Sum | Pens,5 | Ink,24 | Paper,5", Held(again.Sheets[0], "A1:B4"));
        again.Connections.Sources.Add(source);
        source.All[@"C:\data\orders.csv"] = "Item;Day;Count\r\nInk;2024-02-01;1\r\n";
        Is("and with it", 0, again.Refresh().Count(r => r.Error != null));
        Is("fresh", "Item,Sum | Ink,8 | ,", Held(again.Sheets[0], "A1:B3"));
        book.Dispose();
    }

    void Workbooks()
    {
        var (book, source) = Made("Data");
        using (var other = Workbook.Create("Data", "More"))
        {
            foreach (var (cell, value) in new (string, CellValue)[] { ("A1", "Name"), ("B1", "Size"), ("A2", "x"), ("B2", 2), ("A3", "y"), ("B3", 3) })
                other.Sheets[0][cell] = value;
            source.All[@"C:\data\book.xlsx"] = other.ToArray();
        }
        var sheet = book.Sheets[0];
        book.Queries.Add("Other", """
            let
                Source = Excel.Workbook(File.Contents("C:\data\book.xlsx"), null, true),
                Data_Sheet = Source{[Item="Data",Kind="Sheet"]}[Data],
                #"Promoted Headers" = Table.PromoteHeaders(Data_Sheet, [PromoteAllScalars=true]),
                #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Name", type text}, {"Size", Int64.Type}})
            in
                #"Changed Type"
            """).Load(LoadPlace.Table(sheet, "A1"));
        Is("a query of another workbook", "Name,Size | x,2 | y,3", Held(sheet, "A1:B3"));
        // What stands in the workbook itself: the table the first query filled, and a name.
        sheet["E1"] = 10;
        book.Names.Set("Times", "Data!$E$1");
        book.Queries.Add("Own", """
            let
                Source = Excel.CurrentWorkbook(){[Name="Other"]}[Content],
                Times = Excel.CurrentWorkbook(){[Name="Times"]}[Content]{0}[Column1],
                #"Added Custom" = Table.AddColumn(Source, "Large", each [Size] * Times, type number)
            in
                #"Added Custom"
            """).Load(LoadPlace.Table(sheet, "G1"));
        Is("one of the workbook's own", "Name,Size,Large | x,2,20 | y,3,30", Held(sheet, "G1:I3"));
        sheet["E1"] = 100;
        sheet["B2"] = 5;
        book.Refresh(new RefreshOptions { Which = c => c.QueryName == "Own" });
        Is("as it stands now", "Name,Size,Large | x,5,500 | y,3,300", Held(sheet, "G1:I3"));
        book.Dispose();
    }

    void Databases()
    {
        var (book, source) = Made("Data");
        var sheet = book.Sheets[0];
        source.All["Data Source=server;Initial Catalog=\"a;b\" select * from orders"] = new SourceTable(
            [new("Id", SourceType.WholeNumber), new("Name", SourceType.Text), new("Day", SourceType.Date), new("Id"), new("Sum", SourceType.Currency), new("Left", SourceType.Hidden)],
            [[1, "x", new DateTime(2024, 1, 31), true, 2.5m, new object()], [2L, DBNull.Value, null, new SourceError("no"), 3, null]]);
        var loaded = book.Queries.Add("Sql", """let Source = Sql.Database("server", "a;b", [Query="select * from orders"]) in Table.RemoveColumns(Source, {"Left"})""").Load(LoadPlace.Table(sheet, "A1"));
        Is("a query of a database", "Id,Name,Day,Id.1,Sum | 1,x,45322,TRUE,2.5 | 2,,,,3", Held(sheet, "A1:E3"));
        Is("its errors", "2 1", $"{loaded.Rows} {loaded.Errors}");
        Is("what the source is asked", "Sql.Database Data Source=server;Initial Catalog=\"a;b\" select * from orders", source.Told());

        source.All["dsn=Sales select 1"] = new SourceTable([new("A")], [[1]]);
        source.All["Provider=Any;Data Source=here;Mode=1 select 2"] = new SourceTable([new("A")], [[2]]);
        source.All["Dsn=Sales;Pwd={a;b} select 3"] = new SourceTable([new("A")], [[3]]);
        source.All["Data Source=server;Initial Catalog=sales select $1, $2"] = new SourceTable([new("A")], [[4]]);
        Is("those of drivers and providers", "1 2 3 4", Value(book, """
            Text.Combine(List.Transform({Odbc.Query("dsn=Sales", "select 1"), OleDb.DataSource("Provider=Any;Data Source=here;Mode=1", [Query="select 2"]), Odbc.Query([Dsn="Sales", Pwd="a;b"], "select 3"),
                Value.NativeQuery(PostgreSQL.Database("server", "sales"), "select $1, $2", {5, "x"})}, each Text.From([A]{0})), " ")
            """));
        Is("values go by their places", "PostgreSQL.Database Data Source=server;Initial Catalog=sales select $1, $2 [5] [x]", source.Told().Split(" | ")[^1]);
        Is("the tables of a database nobody lists", "[DataSource.Error] The formula asked for the tables of Sql.Database, which it is not given here.",
            Value(book, """Sql.Database("server", "sales"){[Schema="dbo",Item="Orders"]}[Data]"""));
        Is("nor values with names", "[DataSource.Error] The formula asked for a query whose parameters have names, which it is not given here.",
            Value(book, """Value.NativeQuery(Sql.Database("server", "sales"), "select @a", [a = 1])"""));
        Is("one no source knows", "[DataSource.Error] The formula asked for Oracle.Database (Data Source=far), which it is not given here.", Value(book, """Oracle.Database("far", [Query="select 1"])"""));
        Is("and a connector to something else", "[DataSource.Error] The formula asked for Exchange.Contents, which it is not given here.", Value(book, "Exchange.Contents()"));
        book.Dispose();
    }

    void Failures()
    {
        var (book, source) = Made("Data", "Good");
        source.All[@"C:\gone.txt"] = new FileNotFoundException("There is no file C:\\gone.txt.");
        source.All[@"C:\open.txt"] = new InvalidOperationException("The user said no.");
        source.All[@"C:\good.txt"] = "fine";
        Is("a file that is not there", @"[DataSource.NotFound] There is no file C:\gone.txt.", Value(book, """Text.FromBinary(File.Contents("C:\gone.txt"))"""));
        Is("what a source says", "[DataSource.Error] The user said no.", Value(book, """Text.FromBinary(File.Contents("C:\open.txt"))"""));
        Is("a file no source knows", @"[DataSource.Error] The formula asked for the file C:\other.txt, which it is not given here.", Value(book, """Text.FromBinary(File.Contents("C:\other.txt"))"""));
        Is("a folder", @"[DataSource.Error] The formula asked for the folder C:\data, which it is not given here.", Value(book, """Table.RowCount(Folder.Files("C:\data"))"""));
        Is("a formula goes on from there", "none", Value(book, """try Text.FromBinary(File.Contents("C:\open.txt")) otherwise "none" """));
        source.Told();

        // One that fails leaves its cells and the other's rows alone.
        book.Queries.Add("Bad", """#table({"A"}, {{Text.FromBinary(File.Contents("C:\good.txt"))}})""").Load(LoadPlace.Table(book.Sheets[0], "A1"));
        book.Queries.Add("Good", """Table.FromColumns({{Text.FromBinary(File.Contents("C:\good.txt"))}}, {"B"})""").Load(LoadPlace.Table(book.Sheets[1], "A1"));
        book.Queries["Bad"]!.Formula = """Table.FromColumns({Lines.FromBinary(File.Contents("C:\gone.txt"))}, {"A"})""";
        source.All[@"C:\good.txt"] = "better";
        var results = book.Refresh();
        Is("one of two fails", @"[DataSource.NotFound] There is no file C:\gone.txt.", string.Join('|', results.Where(r => r.Error != null).Select(r => r.Error)));
        Is("its cells stay, the other's are new", "A | fine; B | better", $"{Held(book.Sheets[0], "A1:A2")}; {Held(book.Sheets[1], "A1:A2")}");

        // A source that never answers is left when the refresh is cancelled, whether it looks at the token or not.
        foreach (var looks in new[] { true, false })
        {
            using var stop = new CancellationTokenSource();
            source.All[@"C:\good.txt"] = (Func<CancellationToken, Task>)(async cancel =>
            {
                stop.CancelAfter(20);
                await Task.Delay(Timeout.Infinite, looks ? cancel : CancellationToken.None);
            });
            Refused<OperationCanceledException>("a refresh is cancelled while a file is read", () => book.Refresh(cancel: stop.Token));
            Is("and nothing is changed", "A | fine; B | better", $"{Held(book.Sheets[0], "A1:A2")}; {Held(book.Sheets[1], "A1:A2")}");
        }
        source.All[@"C:\good.txt"] = "best";
        Is("the next goes through", "1", book.Queries["Good"]!.Tables[0].Refresh().Rows.ToString(CultureInfo.InvariantCulture));
        Is("with its row", "B | best", Held(book.Sheets[1], "A1:A2"));
        book.Dispose();
    }

    /// <summary>A program that has more to say than a source of connections can.</summary>
    sealed class Host(Workbook book) : QueryHost(book)
    {
        public override ValueTask<IReadOnlyList<MashupFile>> ReadFolder(string path, CancellationToken cancel) => new([new(path + @"\a.txt") { Size = 1 }, new(path + @"\b.txt") { Size = 2 }]);

        public override ValueTask<MashupResponse> Send(MashupRequest request, CancellationToken cancel) => request.Url.EndsWith("/gone", StringComparison.Ordinal) ? new(new MashupResponse([], 404) { Reason = "Not Found" })
            : new(new MashupResponse(Encoding.UTF8.GetBytes("""{"a": 1}""")) { Headers = [KeyValuePair.Create("Content-Type", "application/json")] });

        public override ValueTask<MValue> Connect(string function, IReadOnlyList<MValue> arguments, CancellationToken cancel) => function == "Sql.Database"
            ? new(MashupTables.Database([("dbo", "Orders", () => MashupTables.Of([new("Id", typeof(int))], [[1], [2]]))])) : base.Connect(function, arguments, cancel);
    }

    void Hosts()
    {
        var (book, source) = Made("Data");
        source.All[@"C:\data\a.txt"] = "A";
        source.All[@"C:\data\b.txt"] = "B";
        book.Queries.Host = new Host(book);
        Is("the files of a folder, which the source has", "AB", Value(book, """Text.Combine(Table.AddColumn(Folder.Files("C:\data"), "Text", each Text.FromBinary([Content]))[Text])"""));
        Is("an answer with its headers", "application/json 1", Value(book, """let a = Web.Contents("https://example.com/a") in Value.Metadata(a)[Content.Type] & " " & Text.From(Json.Document(a)[a])"""));
        Is("and with its status", "404", Value(book, """Text.From(Value.Metadata(Web.Contents("https://example.com/gone", [ManualStatusHandling={404}]))[Response.Status])"""));
        Is("a table of a database", "2", Value(book, """Text.From(Table.RowCount(Sql.Database("server", "sales"){[Schema="dbo",Item="Orders"]}[Data]))"""));
        Is("the region of the workbook's queries", book.Culture.Name, Value(book, "Culture.Current"));
        book.Dispose();
    }

    /// <summary>What a formula gives as a query of a workbook that loads into a cell; its error where it ends in one.</summary>
    static string? Value(Workbook book, string formula)
    {
        var sheet = book.AddSheet("Value");
        var query = book.Queries.Add("Value", formula);
        try
        {
            query.Load(LoadPlace.Range(sheet, "A1").With(t => t.Headers = false));
            return Held(sheet, "A1");
        }
        catch (InvalidOperationException error)
        {
            return error.Message;
        }
        finally
        {
            query.Delete();
            book.DeleteSheet(sheet);
        }
    }

    /// <summary>What the cells of a range hold, row by row.</summary>
    static string Held(Worksheet sheet, string range)
    {
        var cells = RangeRef.Parse(range);
        return string.Join(" | ", Enumerable.Range(cells.Row, cells.Rows).Select(row => string.Join(',', Enumerable.Range(cells.Column, cells.Columns).Select(column => sheet[row, column] switch
        {
            { Kind: ValueKind.Number } number => number.Number.ToString(CultureInfo.InvariantCulture),
            { Kind: ValueKind.Text } text => text.Text,
            { Kind: ValueKind.Logical } logical => logical.Logical ? "TRUE" : "FALSE",
            { Kind: ValueKind.Error } error => error.Error.Text(),
            _ => "",
        }))));
    }
}
