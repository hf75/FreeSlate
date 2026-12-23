using System.Diagnostics;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Make;

/// <summary>
/// Words for queries, connections and what they fill (scripts 45-queries and 46-refreshing). An apostrophe in a formula of
/// Power Query's language stands for a quotation mark, so that a script can be read.
/// <c>query Sales "let A = 1 in A"</c> adds a query or gives it another formula, <c>rows Sales "A=number,B=text" "{1,'a'},{2,'b'}"</c>
/// one of a table with these columns and rows; <c>query-name</c>, <c>query-about</c> and <c>query-delete</c> change it.
/// <c>fill B3 Sales</c> loads it into a table that begins in the cell, as a program does with ListObjects.Add, or with
/// <c>as=range</c> into a plain range and with <c>as=pivot</c> into a pivot table; <c>refill B3 style=rows</c> sets something on what fills
/// the cell and refreshes it, <c>filling</c> only sets it, <c>unfill</c> has it filled no more. <c>refresh-all</c> and
/// <c>refresh-connection</c> are Excel's commands.
/// <c>file data.txt "a;b\n1;2"</c> writes a file the engine is given by its name, <c>text B3 data.txt semicolon=1</c> and
/// <c>web B3 page.html formats=rtf</c> import one. <c>connect</c>, <c>connection</c> and <c>connection-delete</c> work on connections as such.
/// <c>own-column</c>, <c>drop-column</c>, <c>own-row</c>, <c>totals</c> and <c>headers</c> are what a user does to a table meanwhile.
/// </summary>
public sealed partial class QueryWords : MakeWords
{
    public override string Scripts => "45- 46-";

    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    /// <summary>A formula as the language has it.</summary>
    static string Formula(string text) => text.Replace('\'', '"');

    static string RowsOf(MakeLine line) => $"#table(type table [{Formula(line[1])}],{{{Formula(line[2])}}})";

    static string Name(string file) => file[(file.LastIndexOfAny(['\\', '/']) + 1)..];

    static byte[] Bytes(MakeLine line)
    {
        var text = line[1].Replace("\n", line.Get("lines") switch { "lf" => "\n", "cr" => "\r", _ => "\r\n" }, StringComparison.Ordinal);
        var set = (int)(line.Number_("charset") ?? 1252);
        var encoding = set == 65001 ? new UTF8Encoding(false) : CodePagesEncodingProvider.Instance.GetEncoding(set) ?? Encoding.GetEncoding(set);
        return [.. line.Flag("mark") == true ? encoding.CodePage == 65001 ? Encoding.UTF8.GetPreamble() : encoding.GetPreamble() : [], .. encoding.GetBytes(text)];
    }

    // ---------------------------------------------------------------- the engine

    /// <summary>The folder the engine is told the files lie in: it is given them by their names.</summary>
    const string Nowhere = "C:\\Data\\";

    sealed class Files : IConnectionSource
    {
        public readonly Dictionary<string, byte[]> All = new(StringComparer.OrdinalIgnoreCase);

        public ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel) => new((SourceTable?)null);

        public ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel) => new(All.GetValueOrDefault(Name(request.ConnectionString)));
    }

    readonly ConditionalWeakTable<Workbook, Files> given = [];

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "query":
                Say(book, line[0], Formula(line[1]), line.Get("about"));
                break;
            case "rows":
                Say(book, line[0], RowsOf(line), null);
                break;
            case "query-name":
                Known(book, line[0]).Name = line[1];
                break;
            case "query-about":
                Known(book, line[0]).Description = line[1];
                break;
            case "query-delete":
                Known(book, line[0]).Delete();
                break;
            case "fill":
                // Excel's ListObjects.Add makes the connection with the table, or neither.
                book.AllOrNothing(() => Fill(book, sheet, line));
                break;
            case "filling":
                Set(Filled(sheet, line[0]), line);
                break;
            case "refill":
                {
                    var place = Filled(sheet, line[0]);
                    Set(place, line);
                    book.Recalculate();
                    place.Refresh();
                    break;
                }
            case "unfill":
                Filled(sheet, line[0]).Delete();
                break;
            case "refresh-all":
                book.Refresh();
                break;
            case "refresh-connection":
                Connection(book, line[0]).Refresh();
                break;
            case "file":
                if (!given.TryGetValue(book, out var files))
                {
                    given.Add(book, files = new Files());
                    book.Connections.Sources.Add(files);
                }
                files.All[line[0]] = Bytes(line);
                break;
            case "text":
                {
                    var connection = book.Connections.Add(Path.GetFileNameWithoutExtension(line[1]), ConnectionKind.Text, Nowhere + line[1]);
                    Settings(connection.Text!, line);
                    connection.Load(LoadPlace.Range(sheet, line[0]).With(t =>
                    {
                        t.Change(root => root.SetAttributeValue("autoFormatId", "0"));
                        Set(t, line);
                    }));
                    break;
                }
            case "web":
                {
                    var connection = book.Connections.Add("", ConnectionKind.Web, "file:///C:/Data/" + line[1]);
                    Settings(connection.Web!, line);
                    connection.Load(LoadPlace.Range(sheet, line[0]).With(t =>
                    {
                        // Who sets how much of the page's formats is wanted has Excel forget those of the cells (measured).
                        if (line.Get("formats") is { } formats)
                            t.KeepFormats = formats == "none";
                        Set(t, line);
                    }));
                    break;
                }
            case "connect":
                book.Connections.Add(line[0], line[1] == "odbc" ? ConnectionKind.Odbc : ConnectionKind.OleDb, line[2], line.Get("command") ?? "", Kind(line.Get("kind") ?? "sql"), line.Get("about") ?? "");
                break;
            case "connection":
                Change(Connection(book, line[0]), line);
                break;
            case "connection-delete":
                Connection(book, line[0]).Delete();
                break;
            case "own-column":
                {
                    var column = Table(book, line[0]).AddColumn(line.Number_("at") is { } at ? (int)at - 1 : null, line[1]);
                    if (line.Get("formula") is { } formula)
                        column.Formula = formula;
                    break;
                }
            case "drop-column":
                Table(book, line[0]).Column(line[1]).Delete();
                break;
            case "own-row":
                Table(book, line[0]).AddRow(line.Number_("at") is { } row ? (int)row - 1 : null);
                break;
            case "totals":
                {
                    var table = Table(book, line[0]);
                    table.ShowTotals = line.Named.Count > 0;
                    foreach (var (name, function) in line.Named)
                        table.Column(name).TotalsFunction = Enum.Parse<TotalsFunction>(function, ignoreCase: true);
                    break;
                }
            case "headers":
                Table(book, line[0]).ShowHeaders = line[1] == "1";
                break;
            case "noted":
                return true;
            default:
                return false;
        }
        book.Recalculate();
        return true;
    }

    static void Say(Workbook book, string name, string formula, string? about)
    {
        book.Queries.IgnorePrivacy = true;
        if (book.Queries.FirstOrDefault(q => q.Name == name) is { } known)
            known.Formula = formula;
        else
            book.Queries.Add(name, formula, about);
    }

    static Query Known(Workbook book, string name) => book.Queries[name] ?? throw new ArgumentException("no query " + name);

    static WorkbookConnection Connection(Workbook book, string name) => book.Connections[name] ?? throw new ArgumentException("no connection " + name);

    static Table Table(Workbook book, string name) => book.Tables[name] ?? throw new ArgumentException("no table " + name);

    static QueryTable Filled(Worksheet sheet, string cell)
    {
        var at = CellRef.Parse(cell);
        return sheet.Workbook.Tables.At(sheet, at.Row, at.Column)?.QueryTable ?? sheet.QueryTables.FirstOrDefault(q => q.Table == null && q.Range is { } range && range.Contains(at.Row, at.Column))
            ?? throw new InvalidOperationException("nothing fills " + cell);
    }

    static void Fill(Workbook book, Worksheet sheet, MakeLine line)
    {
        var name = line[1];
        var connection = book.Connections.Add("", ConnectionKind.OleDb, ConnectionWords.OfQuery(name), ConnectionWords.CommandOf(name));
        // Excel is told to wait for what it fetches, which it writes down.
        connection.InBackground = false;
        switch (line.Get("as"))
        {
            case "range":
                connection.Load(LoadPlace.Range(sheet, line[0]).With(t =>
                {
                    t.Change(root => root.SetAttributeValue("autoFormatId", "0"));
                    t.InBackground = false;
                    Set(t, line);
                }));
                break;
            case "pivot":
                {
                    var report = connection.Load(LoadPlace.PivotTable(sheet, line[0], line.Get("name"))).Records!.PivotTables[0];
                    if (line.Get("rows") is { } rows)
                        report.Field(rows)!.Orientation = FreeSlate.Xlsx.Pivot.PivotAxis.Row;
                    if (line.Get("data") is { } data)
                        report.AddDataField(data);
                    break;
                }
            default:
                connection.Load(LoadPlace.Table(sheet, line[0], line.Get("name") ?? name).With(t =>
                {
                    // A program's tables say how formats were applied to ranges of old, which counts where they are not kept.
                    t.Change(root =>
                    {
                        root.SetAttributeValue("autoFormatId", "0");
                        root.SetAttributeValue("applyFontFormats", "1");
                        root.SetAttributeValue("applyPatternFormats", "1");
                    });
                    t.InBackground = false;
                    Set(t, line);
                }));
                break;
        }
    }

    static void Set(QueryTable place, MakeLine line)
    {
        if (line.Get("style") is { } style)
            place.Style = style switch { "cells" => RefreshStyle.InsertCells, "rows" => RefreshStyle.InsertRows, _ => RefreshStyle.Overwrite };
        if (line.Flag("keep-columns") is { } columns)
            place.KeepColumns = columns;
        if (line.Flag("keep-formats") is { } formats)
            place.KeepFormats = formats;
        if (line.Flag("heads") is { } heads)
            place.Headers = heads;
        if (line.Flag("numbers") is { } numbers)
            place.RowNumbers = numbers;
        if (line.Flag("formulas") is { } formulas)
            place.FillFormulas = formulas;
        if (line.Flag("fit") is { } fit)
            place.FitColumns = fit;
        if (line.Flag("save") is { } save)
            place.SaveData = save;
        if (line.Flag("allowed") is { } allowed)
            place.RefreshAllowed = allowed;
    }

    static CommandKind Kind(string name) => name switch { "cube" => CommandKind.Cube, "sql" => CommandKind.Sql, "table" => CommandKind.Table, _ => CommandKind.Default };

    static void Change(WorkbookConnection connection, MakeLine line)
    {
        if (line.Flag("save-password") is { } save)
            connection.SavePassword = save;
        if (line.Get("string") is { } text)
            connection.ConnectionString = text;
        if (line.Get("kind") is { } kind)
            connection.CommandKind = Kind(kind);
        if (line.Get("command") is { } command)
            connection.Command = command;
        if (line.Flag("on-open") is { } open)
            connection.RefreshOnOpen = open;
        if (line.Number_("every") is { } minutes)
            connection.RefreshEvery = (int)minutes;
        if (line.Flag("background") is { } background)
            connection.InBackground = background;
        if (line.Flag("keep-open") is { } keep)
            connection.KeepOpen = keep;
        if (line.Flag("with-all") is { } all)
            connection.RefreshWithAll = all;
        if (line.Get("sign-on") is { } way)
            connection.Credentials = way switch { "none" => ConnectionCredentials.None, "stored" => ConnectionCredentials.Stored, _ => ConnectionCredentials.Integrated };
        if (line.Get("about") is { } about)
            connection.Description = about;
        if (line.Get("name") is { } name)
            connection.Name = name;
    }

    static readonly string[] Kinds = ["general", "text", "mdy", "dmy", "ymd", "myd", "dym", "ydm", "skip"];

    static void Settings(TextSettings text, MakeLine line)
    {
        if (line.Get("widths") is { } widths)
        {
            text.Delimited = false;
            text.Widths = [.. widths.Split(',').Select(w => int.Parse(w, Invariant))];
        }
        if (line.Get("types") is { } types)
            text.Types = [.. types.Split(',').Select(t => (TextColumnKind)Array.IndexOf(Kinds, t))];
        if (line.Flag("tab") is { } tab)
            text.Tab = tab;
        if (line.Flag("semicolon") is { } semicolon)
            text.Semicolon = semicolon;
        if (line.Flag("comma") is { } comma)
            text.Comma = comma;
        if (line.Flag("space") is { } space)
            text.Space = space;
        if (line.Get("other") is { } other)
            text.Other = other[0];
        if (line.Flag("joined") is { } joined)
            text.Joined = joined;
        if (line.Get("quote") is { } quote)
            text.Quote = quote == "none" ? null : quote[0];
        if (line.Number_("first") is { } first)
            text.FirstRow = (int)first;
        if (line.Number_("set") is { } set)
            text.CodePage = (int)set;
        if (line.Get("decimal") is { } point)
            text.DecimalSeparator = point;
        if (line.Get("thousands") is { } thousands)
            text.ThousandsSeparator = thousands;
    }

    static void Settings(WebSettings web, MakeLine line)
    {
        if (line.Get("tables") is { } tables)
        {
            if (tables == "none")
                web.TablesOnly = false;
            else
                web.Tables = tables.Split(',');
        }
        if (line.Get("formats") is { } formats)
            web.Formats = formats switch { "all" => WebFormats.All, "rtf" => WebFormats.RichText, _ => WebFormats.None };
        if (line.Flag("split") is { } split)
            web.SplitPreformatted = split;
        if (line.Flag("dates-as-text") is { } dates)
            web.DatesAsText = dates;
    }

    // ---------------------------------------------------------------- Excel

    static readonly string Folder = Path.Combine(Path.GetTempPath(), "freeslate-queries-" + Environment.ProcessId.ToString(Invariant)) + "\\";

    static QueryWords() => AppDomain.CurrentDomain.ProcessExit += (_, _) =>
    {
        try
        {
            if (Directory.Exists(Folder))
                Directory.Delete(Folder, true);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }
    };

    /// <summary>The workbook of the block that is being asked.</summary>
    readonly WeakReference asked = new(null);

    [SupportedOSPlatform("windows")]
    void Begin(dynamic app, dynamic book)
    {
        if (ReferenceEquals(asked.Target, (object)book))
            return;
        asked.Target = (object)book;
        // The checks' Excel does not calculate before it saves (see CalcWords): here each block says so itself.
        app.CalculateBeforeSave = true;
        // Refreshing fits columns to two thirds of the window at most, and one that is hidden with the program has no width as
        // long as it is as large as the screen.
        dynamic window = book.Windows[1];
        window.WindowState = -4143;
        window.Width = 1000;
        Directory.CreateDirectory(Folder);
    }

    [SupportedOSPlatform("windows")]
    static dynamic Query(dynamic book, string name) => book.Queries.Item(name);

    /// <summary>What fills a cell: the table's part of it, or the range's.</summary>
    [SupportedOSPlatform("windows")]
    static dynamic Filled(dynamic sheet, string cell)
    {
        dynamic at = sheet.Range[cell];
        dynamic? list = at.ListObject;
        return list != null ? list.QueryTable : at.QueryTable;
    }

    [SupportedOSPlatform("windows")]
    static dynamic List(dynamic book, string name)
    {
        foreach (dynamic sheet in book.Worksheets)
        {
            foreach (dynamic list in sheet.ListObjects)
            {
                if (string.Equals((string)list.Name, name, StringComparison.OrdinalIgnoreCase))
                    return list;
            }
        }
        throw new InvalidDataException("There is no table " + name);
    }

    static string Loads(string query) => "OLEDB;" + ConnectionWords.OfQuery(query);

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        if (!OperatingSystem.IsWindows() || !Words.Contains(line.Op))
            return false;
        Begin(app, book);
        if (line.Op == "noted")
        {
            app.CalculateUntilAsyncQueriesDone();
            AwaitNotes(book, line.Words.Count > 0 ? int.Parse(line[0], Invariant) : 8);
            return true;
        }
        try
        {
            Ask(app, book, sheet, line);
        }
        catch (ArgumentException e)
        {
            // What is no name, or one that is taken, .NET has an exception of its own for.
            throw new COMException(e.Message, e.HResult);
        }
        app.Calculate();
        return true;
    }

    /// <summary>
    /// Excel writes down what became of a query some seconds after it was loaded, and in several goes: this waits until
    /// nothing is written for a while, or until nothing was for the seconds given.
    /// </summary>
    [SupportedOSPlatform("windows")]
    static void AwaitNotes(dynamic book, int seconds)
    {
        string Said()
        {
            dynamic parts = book.CustomXMLParts.SelectByNamespace("http://schemas.microsoft.com/DataMashup");
            return parts.Count > 0 ? (string)parts.Item(1).XML : "";
        }
        var clock = Stopwatch.StartNew();
        var (text, changed) = (Said(), TimeSpan.Zero);
        while (changed == TimeSpan.Zero ? clock.Elapsed.TotalSeconds < seconds : (clock.Elapsed - changed).TotalSeconds < 2 && clock.Elapsed.TotalSeconds < 2 * seconds)
        {
            Thread.Sleep(200);
            if (Said() is var now && now == text)
                continue;
            (text, changed) = (now, clock.Elapsed);
            if (Environment.GetEnvironmentVariable("MAKE_VERBOSE") != null)
                Console.WriteLine($"    noted after {changed.TotalSeconds:F1} s");
        }
    }

    static readonly HashSet<string> Words =
    [
        "query", "rows", "query-name", "query-about", "query-delete", "fill", "filling", "refill", "unfill", "refresh-all", "refresh-connection", "file", "text", "web", "connect", "connection",
        "connection-delete", "own-column", "drop-column", "own-row", "totals", "headers", "noted",
    ];

    [SupportedOSPlatform("windows")]
    static void Ask(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "query" or "rows":
                {
                    var formula = line.Op == "rows" ? RowsOf(line) : Formula(line[1]);
                    book.Queries.FastCombine = true;
                    foreach (dynamic one in book.Queries)
                    {
                        if ((string)one.Name != line[0])
                            continue;
                        one.Formula = formula;
                        return;
                    }
                    book.Queries.Add(line[0], formula, line.Get("about") ?? Type.Missing);
                    break;
                }
            case "query-name":
                Query(book, line[0]).Name = line[1];
                break;
            case "query-about":
                Query(book, line[0]).Description = line[1];
                break;
            case "query-delete":
                Query(book, line[0]).Delete();
                break;
            case "fill" when line.Get("as") == "pivot":
                {
                    dynamic connection = book.Connections.Add2("", "", Loads(line[1]), ConnectionWords.CommandOf(line[1]), 2);
                    dynamic report = book.PivotCaches().Create(2, connection).CreatePivotTable(sheet.Range[line[0]], line.Get("name"));
                    if (line.Get("rows") is { } rows)
                        report.PivotFields(rows).Orientation = 1;
                    if (line.Get("data") is { } data)
                        report.AddDataField(report.PivotFields(data));
                    break;
                }
            case "fill":
                {
                    dynamic? list = line.Get("as") == "range" ? null : sheet.ListObjects.Add(0, Loads(line[1]), Type.Missing, 1, sheet.Range[line[0]]);
                    dynamic table = list != null ? list.QueryTable : sheet.QueryTables.Add(Loads(line[1]), sheet.Range[line[0]]);
                    table.CommandType = 2;
                    table.CommandText = ConnectionWords.CommandOf(line[1]);
                    table.BackgroundQuery = false;
                    Set(table, line);
                    if (list != null)
                        list.DisplayName = line.Get("name") ?? line[1];
                    table.Refresh(false);
                    break;
                }
            case "filling":
                Set(Filled(sheet, line[0]), line);
                break;
            case "refill":
                {
                    dynamic table = Filled(sheet, line[0]);
                    Set(table, line);
                    table.Refresh(false);
                    break;
                }
            case "unfill":
                {
                    dynamic at = sheet.Range[line[0]];
                    dynamic? list = at.ListObject;
                    if (list != null)
                        list.Unlink();
                    else
                        at.QueryTable.Delete();
                    break;
                }
            case "refresh-all":
                book.RefreshAll();
                app.CalculateUntilAsyncQueriesDone();
                break;
            case "refresh-connection":
                book.Connections.Item(line[0]).Refresh();
                app.CalculateUntilAsyncQueriesDone();
                break;
            case "file":
                File.WriteAllBytes(Folder + line[0], Bytes(line));
                break;
            case "text":
                {
                    dynamic table = sheet.QueryTables.Add("TEXT;" + Folder + line[1], sheet.Range[line[0]]);
                    Text(table, line);
                    Set(table, line);
                    table.Refresh(false);
                    break;
                }
            case "web":
                {
                    dynamic table = sheet.QueryTables.Add("URL;" + new Uri(Folder + line[1]).AbsoluteUri, sheet.Range[line[0]]);
                    Page(table, line);
                    Set(table, line);
                    table.Refresh(false);
                    break;
                }
            case "connect":
                book.Connections.Add2(line[0], line.Get("about") ?? "", (line[1] == "odbc" ? "ODBC;" : "OLEDB;") + line[2], line.Get("command") ?? "", (int)Kind(line.Get("kind") ?? "sql"));
                break;
            case "connection":
                Change(book.Connections.Item(line[0]), line);
                break;
            case "connection-delete":
                book.Connections.Item(line[0]).Delete();
                break;
            case "own-column":
                {
                    dynamic list = List(book, line[0]);
                    dynamic column = line.Number_("at") is { } at ? list.ListColumns.Add((int)at) : list.ListColumns.Add();
                    column.Name = line[1];
                    if (line.Get("formula") is { } formula)
                        column.DataBodyRange.Formula = formula;
                    break;
                }
            case "drop-column":
                List(book, line[0]).ListColumns(line[1]).Delete();
                break;
            case "own-row":
                {
                    dynamic rows = List(book, line[0]).ListRows;
                    if (line.Number_("at") is { } at)
                        rows.Add((int)at);
                    else
                        rows.Add();
                    break;
                }
            case "totals":
                {
                    dynamic list = List(book, line[0]);
                    list.ShowTotals = line.Named.Count > 0;
                    foreach (var (name, function) in line.Named)
                        list.ListColumns(name).TotalsCalculation = function switch { "sum" => 1, "average" => 2, "count" => 3, "countnums" => 4, "min" => 5, "max" => 6, _ => 0 };
                    break;
                }
            case "headers":
                List(book, line[0]).ShowHeaders = line[1] == "1";
                break;
        }
    }

    [SupportedOSPlatform("windows")]
    static void Set(dynamic table, MakeLine line)
    {
        if (line.Get("style") is { } style)
            table.RefreshStyle = style switch { "cells" => 1, "rows" => 2, _ => 0 };
        if (line.Flag("keep-columns") is { } columns)
            table.PreserveColumnInfo = columns;
        if (line.Flag("keep-formats") is { } formats)
            table.PreserveFormatting = formats;
        if (line.Flag("heads") is { } heads)
            table.FieldNames = heads;
        if (line.Flag("numbers") is { } numbers)
            table.RowNumbers = numbers;
        if (line.Flag("formulas") is { } formulas)
            table.FillAdjacentFormulas = formulas;
        if (line.Flag("fit") is { } fit)
            table.AdjustColumnWidth = fit;
        if (line.Flag("save") is { } save)
            table.SaveData = save;
        if (line.Flag("allowed") is { } allowed)
            table.EnableRefresh = allowed;
    }

    [SupportedOSPlatform("windows")]
    static void Change(dynamic connection, MakeLine line)
    {
        const int OfOdbc = 2;
        dynamic source = (int)connection.Type == OfOdbc ? connection.ODBCConnection : connection.OLEDBConnection;
        if (line.Flag("save-password") is { } save)
            source.SavePassword = save;
        if (line.Get("string") is { } text)
            source.Connection = ((int)connection.Type == OfOdbc ? "ODBC;" : "OLEDB;") + text;
        if (line.Get("kind") is { } kind)
            source.CommandType = (int)Kind(kind);
        if (line.Get("command") is { } command)
            source.CommandText = command;
        if (line.Flag("on-open") is { } open)
            source.RefreshOnFileOpen = open;
        if (line.Number_("every") is { } minutes)
            source.RefreshPeriod = (int)minutes;
        if (line.Flag("background") is { } background)
            source.BackgroundQuery = background;
        if (line.Flag("keep-open") is { } keep)
            source.MaintainConnection = keep;
        if (line.Flag("with-all") is { } all)
            connection.RefreshWithRefreshAll = all;
        if (line.Get("sign-on") is { } way)
            source.ServerCredentialsMethod = way switch { "none" => 1, "stored" => 2, _ => 0 };
        if (line.Get("about") is { } about)
            connection.Description = about;
        if (line.Get("name") is { } name)
            connection.Name = name;
    }

    [SupportedOSPlatform("windows")]
    static void Text(dynamic table, MakeLine line)
    {
        table.TextFilePromptOnRefresh = false;
        if (line.Get("widths") is { } widths)
        {
            table.TextFileParseType = 2;
            table.TextFileFixedColumnWidths = widths.Split(',').Select(w => (object)int.Parse(w, Invariant)).ToArray();
        }
        if (line.Get("types") is { } types)
            table.TextFileColumnDataTypes = types.Split(',').Select(t => (object)(Array.IndexOf(Kinds, t) + 1)).ToArray();
        if (line.Flag("tab") is { } tab)
            table.TextFileTabDelimiter = tab;
        if (line.Flag("semicolon") is { } semicolon)
            table.TextFileSemicolonDelimiter = semicolon;
        if (line.Flag("comma") is { } comma)
            table.TextFileCommaDelimiter = comma;
        if (line.Flag("space") is { } space)
            table.TextFileSpaceDelimiter = space;
        if (line.Get("other") is { } other)
            table.TextFileOtherDelimiter = other;
        if (line.Flag("joined") is { } joined)
            table.TextFileConsecutiveDelimiter = joined;
        if (line.Get("quote") is { } quote)
            table.TextFileTextQualifier = quote switch { "none" => -4142, "'" => 2, _ => 1 };
        if (line.Number_("first") is { } first)
            table.TextFileStartRow = (int)first;
        if (line.Number_("set") is { } set)
            table.TextFilePlatform = (int)set;
        if (line.Get("decimal") is { } point)
            table.TextFileDecimalSeparator = point;
        if (line.Get("thousands") is { } thousands)
            table.TextFileThousandsSeparator = thousands;
    }

    [SupportedOSPlatform("windows")]
    static void Page(dynamic table, MakeLine line)
    {
        if (line.Get("tables") is { } tables)
        {
            if (tables == "none")
                table.WebSelectionType = 1;
            else
            {
                table.WebSelectionType = 3;
                table.WebTables = string.Join(',', tables.Split(',').Select(t => int.TryParse(t, NumberStyles.None, Invariant, out _) ? t : $"\"{t}\""));
            }
        }
        if (line.Get("formats") is { } formats)
            table.WebFormatting = formats switch { "all" => 1, "rtf" => 2, _ => 3 };
        if (line.Flag("split") is { } split)
            table.WebPreFormattedTextToColumns = split;
        if (line.Flag("dates-as-text") is { } dates)
            table.WebDisableDateRecognition = dates;
    }
}
