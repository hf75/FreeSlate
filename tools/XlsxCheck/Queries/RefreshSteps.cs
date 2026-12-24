using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Queries;

/// <summary>
/// Loading and refreshing as far as the scripts 45 and 46 of questions/make do not reach, which ask Excel about cells and
/// parts: where a query goes by itself, a program's own sources and evaluators, parameters, errors, cancelling, the end of
/// the sheet, and what is told of it all. (`XlsxCheck undo 45 46` undoes every step of those scripts.)
/// </summary>
sealed class RefreshSteps : SmallSteps
{
    public override string Name => "refreshing";

    public override void Run(string folder)
    {
        Places();
        Notes();
        Languages();
        Sources();
        Evaluators();
        Parameters();
        Files();
        Documents();
        Failures();
        Cancelled();
        TheEnd();
        Together();
    }

    /// <summary>A formula of a table with columns and rows; an apostrophe stands for a quotation mark.</summary>
    static string Rows(string columns, string rows) => $"#table(type table [{columns}],{{{rows}}})".Replace('\'', '"');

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

    /// <summary>
    /// The format of a column's numbers, as the table's part has it: that of a date in the words of the workbook's language, where
    /// Excel would show the month first otherwise, and one of Excel's own again as soon as rows are put in.
    /// </summary>
    void Languages()
    {
        foreach (var (culture, code) in new[] { (Culture.EnUS, "m/d/yyyy"), (Culture.DeDE, "dd/mm/yyyy") })
        {
            using var book = Workbook.Create("Data");
            book.Culture = culture;
            var query = book.Queries.Add("Days", Rows("D=date", "{#date(2024,1,31)}"));
            var table = query.Load(LoadPlace.Table(book.Sheets[0], "A1")).Table!;
            using var saved = Workbook.Open(book.ToArray());
            Is("the format of a column of dates, " + culture.Name, code, string.Join('|', saved.Styles.DifferentialFormats.Select(f => f.NumberFormatCode)));
            query.Formula = Rows("D=date", "{#date(2024,1,31)},{#date(2024,2,29)},{#date(2024,3,31)}");
            table.Refresh();
            Is("the cells of new rows", "m/d/yyyy|m/d/yyyy|m/d/yyyy", string.Join('|', Enumerable.Range(1, 3).Select(row => book.Sheets[0].Style(row, 0).NumberFormatCode)));
            Is("which read as in the language", culture == Culture.DeDE ? "29.02.2024" : "2/29/2024", book.Sheets[0].Text(2, 0));
        }
    }

    /// <summary>Where a query goes that is not told where, and what becomes of its places.</summary>
    void Places()
    {
        using var book = Workbook.Create("Data");
        book.Culture = Culture.DeDE;
        var query = book.Queries.Add("Sales 2024", Rows("A=number,B=text", "{1,'a'},{2,'b'}"));
        // The names, the place and the style are those of files whose queries Excel's own pane loaded.
        var loaded = query.Load(options: new RefreshOptions { Step = "Load" });
        Is("a sheet of its own before the one in front", "Sales 2024|Data", string.Join('|', book.Sheets.Select(s => s.Name)));
        Is("a table named like the query", "Sales_2024 A1:B3 TableStyleMedium7", $"{loaded.Table!.Table!.Name} {loaded.Table.Table.Range} {loaded.Table.Table.StyleName}");
        Is("its cells", "A,B | 1,a | 2,b", Held(loaded.Table.Sheet, "A1:B3"));
        Is("its connection", "Abfrage - Sales 2024;Verbindung mit der Abfrage 'Sales 2024' in der Arbeitsmappe.", $"{loaded.Connection!.Name};{loaded.Connection.Description}");
        Is("one step", "Load", string.Join('|', book.History.Steps));
        var second = query.Load(LoadPlace.Table(book.Sheet("Data")!, "B2"));
        Is("a second table has a connection of its own", "Sales_2024_1 Abfrage - Sales 20241", $"{second.Table!.Table!.Name} {second.Connection!.Name}");
        Is("the query's tables", "Sales 2024!A1:B3|Data!B2:C4", string.Join('|', query.Tables));
        query.Load(LoadPlace.ConnectionOnly);
        Is("none", "0 0 2", $"{query.Tables.Count} {book.Tables.Count} {book.Connections.Count}");
        Is("and no cells", ", | ,", Held(book.Sheet("Data")!, "B2:C3"));
        var range = query.Load(LoadPlace.Range(book.Sheet("Data")!, "B2").With(t => t.Headers = false));
        Is("a range", "1,a | 2,b", Held(book.Sheet("Data")!, "B2:C3"));
        Is("through a connection that fills nothing", "2 Data!B2:C3", $"{book.Connections.Count} {range.Table}");
        var pivot = query.Load(LoadPlace.PivotTable(null, "A3", "Report"));
        Is("a pivot table on a sheet of its own", "Sales 2024 (2) 2", $"{pivot.Records!.PivotTables[0].Sheet.Name} {pivot.Records.RecordCount}");
        Refused<NotSupportedException>("a connection that is no query into the data model", () => book.Connections.Add("x", ConnectionKind.OleDb, "Provider=x").Load(LoadPlace.Model));
    }

    /// <summary>What a query knows of its last load.</summary>
    void Notes()
    {
        using var book = Workbook.Create();
        book.Clock = () => new DateTime(2026, 5, 4, 12, 0, 0, DateTimeKind.Utc);
        var query = book.Queries.Add("Pull", "#table(type table [A=number,D=date,L=list],{{1,#date(2024,1,1),{}},{error \"no\",null,{}}})");
        Is("never loaded", "Unknown   0 ", $"{query.LastResult} {query.LastLoaded} {query.LastRows} {query.LastErrors} {query.LastError}");
        var result = query.Load(LoadPlace.Table(book.Sheets[0], "A1"));
        Is("told", "2 1 False ", $"{result.Rows} {result.Errors} {result.Cut} {result.Error}");
        Is("kept", "Table 2 1", $"{query.LastResult} {query.LastRows} {query.LastErrors}");
        Is("when", new DateTime(2026, 5, 4, 12, 0, 0, DateTimeKind.Utc), query.LastLoaded);
        Is("its columns", "A Number|D Date|L Hidden", string.Join('|', query.LastColumns.Select(c => $"{c.Name} {(c.Name == "L" ? "Hidden" : c.Type)}")));
        query.Formula = "error \"gone\"";
        Refused<InvalidOperationException>("a query in error", () => query.Tables[0].Refresh());
        Is("its error", "Error [Expression.Error] gone", $"{query.LastResult} {query.LastError}");
        Is("the cells stay", "A,D | 1,45292", Held(book.Sheets[0], "A1:B2"));
    }

    /// <summary>A program's source of rows: a database, say.</summary>
    sealed class Source(Func<ConnectionRequest, SourceTable?> read, bool slow = false) : IConnectionSource
    {
        public ConnectionRequest? Asked;

        public async ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel)
        {
            if (slow)
                await Task.Delay(1, cancel).ConfigureAwait(false);
            Asked = request;
            return read(request);
        }
    }

    void Sources()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        var connection = book.Connections.Add("Things", ConnectionKind.OleDb, "Provider=Any;Data Source=here;Password=secret", "SELECT * FROM things");
        Refused<InvalidOperationException>("nothing answers", () => connection.Load(LoadPlace.Table(sheet, "A1")));
        Is("and nothing is changed", 0, book.Tables.Count);
        var rows = 2;
        book.Connections.Sources.Add(new Source(_ => null));
        var source = new Source(_ => new SourceTable([new("Name", SourceType.Text), new("When", SourceType.Date), new("Left", SourceType.Hidden), new("Qty")],
            Enumerable.Range(1, rows).Select(i => new object?[] { "n" + i, new DateOnly(2024, 1, i), new object(), i == 2 ? DBNull.Value : i * 1.5m })), slow: true);
        book.Connections.Sources.Add(source);
        var loaded = connection.Load(LoadPlace.Table(sheet, "A1"));
        Is("what a source is asked", "Provider=Any;Data Source=here;Password=secret SELECT * FROM things", $"{source.Asked!.ConnectionString} {source.Asked.Command}");
        Is("its rows", "Name,When,Qty | n1,45292,1.5 | n2,45293,", Held(sheet, "A1:C3"));
        Is("the table is named like the connection", "Things", loaded.Table!.Table!.Name);
        rows = 3;
        var results = connection.Refresh();
        Is("refreshed", "3 A1:C4", $"{results[0].Rows} {loaded.Table.Table.Range}");
        Is("dates look as dates", "m/d/yyyy", sheet.Style(3, 1).NumberFormatCode);
        // One that fills nothing is not asked.
        source.Asked = null;
        Is("a connection that fills nothing", 0, book.Connections.Add("Idle", ConnectionKind.Odbc, "DSN=x").Refresh().Count);
        Is("is not asked", null, source.Asked);
        var copy = connection.Load(LoadPlace.Range(sheet, "F1"));
        Is("a second place", "Things1 F1:H4", $"{copy.Connection!.Name} {copy.Table!.Range}");
    }

    /// <summary>What calculates the queries is a program's to give.</summary>
    sealed class Evaluator : IQueryEvaluator
    {
        public ValueTask<SourceTable> Evaluate(Workbook workbook, string query, CancellationToken cancel) =>
            new(new SourceTable([new(query)], [[query.Length], [new SourceError("no")], ["text"], [true], [new TimeSpan(1, 12, 0, 0)]]));
    }

    void Evaluators()
    {
        using var book = Workbook.Create();
        book.Queries.Evaluator = new Evaluator();
        var result = book.Queries.Add("Four", "nothing this engine could calculate").Load(LoadPlace.Table(book.Sheets[0], "A1"));
        Is("a program's evaluator", "Four | 4 |  | text | TRUE | 1.5", Held(book.Sheets[0], "A1:A6"));
        Is("its errors", "5 1", $"{result.Rows} {result.Errors}");
    }

    /// <summary>A program's files and pages, by the end of their names.</summary>
    sealed class Given(Func<string, string?> text) : IConnectionSource
    {
        public string? Asked;

        public ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel) => new((SourceTable?)null);

        public ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel) =>
            new(text(Asked = $"{request.ConnectionString} {request.Command}".Trim()) is { } said ? Encoding.UTF8.GetBytes(said) : null);
    }

    /// <summary>
    /// The document of an XML map: as Excel's files have it (a connection of type 4 that says so, and the map its number), refreshed like
    /// everything from outside, and what is left of it once the address or the connection is taken away (measured).
    /// </summary>
    void Documents()
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        var map = sheet.ImportXml("B2", "<shop><item><what>Pens</what><sum>1.5</sum></item><item><what>Ink</what><sum>4</sum></item></shop>");
        Is("a map filled from a text", "- ", $"{map.Source ?? "-"} {map.Connection?.Name}");
        Is("is not refreshed", 0, book.Refresh().Count);
        book.History.Begin("source");
        map.Source = @"C:\shop\items of today.xml";
        string? text = "<shop><item><what>Paper</what><sum>7</sum></item><item><what>Ink</what><sum>4</sum></item><item><what>Glue</what><sum>2</sum></item></shop>";
        var source = new Given(_ => text);
        book.Connections.Sources.Add(source);
        Is("its connection", "items of today XmlMap True", $"{map.Connection!.Name} {map.Connection.Kind} {map.Connection.RefreshWithAll}");
        book.History.Begin("refresh");
        var result = book.Refresh().Single();
        Is("refreshed with all", "what,sum | Paper,7 | Ink,4 | Glue,2 | ,", Held(sheet, "B2:C6"));
        Is("what came of it", (@"C:\shop\items of today.xml", 3, null, true, false), (source.Asked, result.Rows, result.Error, result.XmlMap!.Equals(map), result.Cut));
        text = "<shop><item><what>Pens</what>";
        Is("a document that is none", (true, "Paper"), (book.Refresh().Single().Error != null, sheet["B3"].Text));
        text = null;
        Is("one nobody has", (true, "Paper"), (map.Connection.Refresh().Single().Error != null, sheet["B3"].Text));
        book.History.Undo();
        Is("undone", "what,sum | Pens,1.5 | Ink,4 | ,", Held(sheet, "B2:C5"));
        book.History.Undo();
        Is("without the address", (0, true), (book.Connections.Count, map.Source == null));
        book.History.Redo();
        Is("with it again", @"C:\shop\items of today.xml", map.Source);

        using var again = Workbook.Open(book.ToArray());
        map = again.XmlMaps[0];
        Is("in the file", @"C:\shop\items of today.xml items of today", $"{map.Source} {map.Connection?.Name}");
        map.Source = "https://example.com/orders?year=2024";
        Is("another address through the same connection", (1, "items of today", "https://example.com/orders?year=2024"), (again.Connections.Count, map.Connection!.Name, map.Connection.ConnectionString));
        map.Connection.Delete();
        Is("the connection deleted", (ConnectionKind.None, "https://example.com/orders?year=2024", 0), (map.Connection.Kind, map.Source, again.Refresh().Count));
        map.Source = null;
        Is("the address taken away", (0, true), (again.Connections.Count, map.Connection == null));
        map.Source = "list.xml";
        map.Delete();
        Is("the map deleted", (0, 0), (again.XmlMaps.Count, again.Connections.Count));
    }

    void Parameters()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        var page = new Given(_ => "<table><tr><td>1</td></tr></table>");
        book.Connections.Sources.Add(page);
        var connection = book.Connections.Add("Page", ConnectionKind.Web, "https://example.com/find?q=[\"what\",\"Look for what?\"]&n=[\"count\"]");
        Is("the parameters of an address", "what Prompt Look for what?|count Prompt ", string.Join('|', connection.Parameters.Select(p => $"{p.Name} {p.Source} {p.Prompt}")));
        Refused<InvalidOperationException>("nobody answers for a parameter", () => connection.Load(LoadPlace.Range(sheet, "A1")));
        book.Connections.Ask = parameter => parameter.Name == "what" ? CellValue.From("red & blue") : (CellValue?)null;
        Refused<InvalidOperationException>("nor for the other", () => connection.Load(LoadPlace.Range(sheet, "A1")));
        sheet.SetValue(4, 7, 7);
        connection.Parameters[1].Follow(sheet, CellRef.Parse("H5"));
        connection.Load(LoadPlace.Range(sheet, "A1"));
        Is("the address with the values", "https://example.com/find?q=red+%26+blue&n=7", page.Asked);
        connection.Parameters[0].Set(CellValue.From("x"));
        sheet.SetFormula(4, 7, "4*2");
        connection.Refresh();
        Is("the cell is read anew", "https://example.com/find?q=x&n=8", page.Asked);
        sheet.InsertRows(0, 1);
        Is("the parameter follows its cell", "Sheet1!$H$6", connection.Parameters[1].Cell);
        book.RenameSheet(sheet, "My cells");
        Is("and its sheet", "'My cells'!$H$6", connection.Parameters[1].Cell);
        sheet.DeleteRows(5, 1);
        Refused<InvalidOperationException>("a parameter whose cell is gone", () => sheet.QueryTables[0].Refresh());
    }

    /// <summary>Text files: what a program says by the settings and what the type of a column makes of a field.</summary>
    void Files()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        string? text = "Name;Qty\r\n\"a;b\";1.5\r\n";
        book.Connections.Sources.Add(new Given(name => name.EndsWith("data.csv", StringComparison.Ordinal) ? text : null));
        var connection = book.Connections.Add("data", ConnectionKind.Text, "data.csv");
        (connection.Text!.Tab, connection.Text.Semicolon, connection.Text.CodePage) = (false, true, 65001);
        connection.Load(LoadPlace.Range(sheet, "B2"));
        Is("a text file", "Name,Qty | a;b,1.5", Held(sheet, "B2:C3"));
        Refused<InvalidOperationException>("a text file in a table", () => connection.Load(LoadPlace.Table(sheet, "F2")));
        Refused<InvalidOperationException>("a file nobody has", () => book.Connections.Add("other", ConnectionKind.Text, "other.csv").Load(LoadPlace.Range(sheet, "F2")));
        text = null;
        Is("a file that is gone", 1, connection.Refresh().Count(r => r.Error != null));
        Is("leaves the cells", "Name,Qty | a;b,1.5", Held(sheet, "B2:C3"));
    }

    void Failures()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        var (good, bad) = (book.Queries.Add("Good", Rows("A=number", "{1}")), book.Queries.Add("Bad", Rows("A=number", "{1}")));
        good.Load(LoadPlace.Table(sheet, "A1"));
        bad.Load(LoadPlace.Table(sheet, "C1"));
        (good.Formula, bad.Formula) = (Rows("A=number", "{1},{2}"), "1 + \"a\"");
        var results = book.Refresh();
        Is("one that fails leaves the others", "1 1", $"{results.Count(r => r.Error == null)} {results.Count(r => r.Error != null)}");
        Is("which were filled", "A,,A | 1,,1 | 2,,", Held(sheet, "A1:C3"));
        bad.Formula = "(x) => x";
        Refused<InvalidOperationException>("a function", () => bad.Tables[0].Refresh());
        Is("is told", QueryResult.Function, bad.LastResult);
        Refused<InvalidOperationException>("a query that is gone", () =>
        {
            bad.Delete();
            sheet.QueryTables.First(t => t.Table!.Name == "Bad").Refresh();
        });
        sheet.Protect();
        good.Formula = Rows("A=number", "{1},{2},{3}");
        Refused<InvalidOperationException>("a protected sheet", () => good.Tables[0].Refresh());
        Is("whose cells stay", "A | 1 | 2 | ", Held(sheet, "A1:A4"));
    }

    void Cancelled()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        using var cancel = new CancellationTokenSource();
        var stop = false;
        IEnumerable<object?[]> Endless()
        {
            for (var i = 0; i < 10; i++)
                yield return [i];
            // The source goes on and on until somebody ends it.
            for (var i = 0; stop; i++)
            {
                if (i == 1000)
                    cancel.Cancel();
                yield return [0];
            }
        }
        book.Connections.Sources.Add(new Source(_ => new SourceTable([new("A")], Endless())));
        var connection = book.Connections.Add("Things", ConnectionKind.OleDb, "Provider=Any", "x");
        connection.Load(LoadPlace.Table(sheet, "A1"));
        stop = true;
        var steps = book.History.Steps.Count;
        Refused<OperationCanceledException>("a refresh that is cancelled", () => book.Refresh(new RefreshOptions { Step = "Refresh" }, cancel.Token));
        Is("changes nothing", $"A1:A11 {steps}", $"{sheet.QueryTables[0].Range} {book.History.Steps.Count}");
        Refused<OperationCanceledException>("a query that is cancelled", () => book.Queries.Add("Slow", "List.Transform({1..100000000}, each _ + 1)").Load(LoadPlace.Table(sheet, "C1"), null, cancel.Token));
        Is("loads nothing", 1, book.Tables.Count);
    }

    /// <summary>Rows for which the sheet has no room are left out, as Excel does.</summary>
    void TheEnd()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        var query = book.Queries.Add("Pull", Rows("A=number", string.Join(',', Enumerable.Range(1, 10).Select(i => $"{{{i}}}"))));
        var table = query.Load(LoadPlace.Table(sheet, "B1048570"));
        Is("a table at the end of the sheet", "True B1048570:B1048576 10", $"{table.Cut} {table.Table!.Range} {table.Rows}");
        Is("its last row", "6", Held(sheet, "B1048576"));
        var range = query.Load(LoadPlace.Range(sheet, "D1048570"));
        Is("a range", "True D1048570:D1048576", $"{range.Cut} {range.Table!.Range}");
        query.Formula = Rows("A=number", "{1}");
        Is("with fewer rows", "1 False |1 False ", string.Join('|', book.Refresh().Select(r => $"{r.Rows} {r.Cut} {r.Error}")));
        Is("both", "Sheet1!B1048570:B1048571|Sheet1!D1048570:D1048571", string.Join('|', query.Tables.OrderBy(t => t.Range!.Value.Column)));
    }

    sealed class Told(List<string> names) : IProgress<WorkbookConnection>
    {
        public void Report(WorkbookConnection value) => names.Add(value.Name);
    }

    /// <summary>"Refresh All": which connections are asked, in which order, and what pivot tables show after it.</summary>
    void Together()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        var first = book.Queries.Add("First", Rows("K=text,V=number", "{'a',1},{'b',2}"));
        // What another query's table held before the refresh is what this one sees (measured).
        var second = book.Queries.Add("Second", "#table(type table [Rows=number],{{Table.RowCount(Excel.CurrentWorkbook(){[Name=\"First\"]}[Content])}})");
        first.Load(LoadPlace.Table(sheet, "A1"));
        second.Load(LoadPlace.Table(sheet, "D1"));
        var report = sheet.AddPivotTable("F1", "First");
        report.Field("K")!.Orientation = FreeSlate.Xlsx.Pivot.PivotAxis.Row;
        report.AddDataField("V");
        first.Formula = Rows("K=text,V=number", "{'a',1},{'b',2},{'c',40}");
        var told = new List<string>();
        var results = book.Refresh(new RefreshOptions { Step = "Refresh All", Progress = new Told(told) });
        Is("which are asked", string.Join('|', book.Connections), string.Join('|', told));
        Is("the other query sees the table as it was", "Rows | 2", Held(sheet, "D1:D2"));
        Is("the pivot table has the new rows", "c,40", Held(sheet, "F4:G4"));
        Is("told", "3 of First|1 of Second|3 records", string.Join('|', results.Select(r => r.Table != null ? $"{r.Rows} of {r.Table.Table!.Name}" : $"{r.Rows} records")));
        Is("one step", "Refresh All", book.History.Steps[0]);
        second.Tables[0].Refresh();
        Is("refreshed by itself", "Rows | 3", Held(sheet, "D1:D2"));
        book.Connections[0].RefreshWithAll = false;
        told.Clear();
        book.Refresh(new RefreshOptions { Progress = new Told(told) });
        Is("one is left out", book.Connections[1].Name, string.Join('|', told));
        book.Connections[0].RefreshOnOpen = true;
        told.Clear();
        book.Refresh(new RefreshOptions { Which = c => c.RefreshOnOpen, Progress = new Told(told) });
        Is("those for the opening", book.Connections[0].Name, string.Join('|', told));
        first.Tables[0].RefreshAllowed = false;
        Refused<InvalidOperationException>("refreshing switched off", () => first.Tables[0].Refresh());
        Is("is no error for the connection", 0, first.Tables[0].Connection!.Refresh().Count);
    }
}
