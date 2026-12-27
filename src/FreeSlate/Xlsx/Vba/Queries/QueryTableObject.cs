using FreeSlate.Vba;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// QueryTable: cells filled from outside. There is one from QueryTables.Add on, whose cells wait for the first Refresh. Measured: questions/vba/vbaexcel3/14-queries. What is of text files, pages or
/// commands alone raises 1004 in the others, as do the names of one that fills a table.
/// </summary>
sealed class QueryTableObject(QueryTable table) : SheetPart(table.Sheet)
{
    /// <summary>What columns of text files are read as, numbered as XlColumnDataType does.</summary>
    static VbaValue TypesOf(TextSettings text) => ChartReferences.Array([.. text.Types.DefaultIfEmpty(TextColumnKind.General).Select(k => (VbaValue)(double)((int)k + 1))]);

    public static readonly VbaType Described = VbaType.Of<QueryTableObject>("QueryTable", t =>
    {
        t.Property("Name As String", o => o.Plain("Name").Name, (o, value) => o.Plain("Name").Name = value.ToText());
        t.Property("FieldNames As Boolean", o => o.Plain("FieldNames").Headers, (o, value) => o.Plain("FieldNames").Headers = value.ToBoolean());
        t.Property("RowNumbers As Boolean", o => o.Table.RowNumbers, (o, value) => o.Table.RowNumbers = value.ToBoolean());
        t.Property("FillAdjacentFormulas As Boolean", o => o.Table.FillFormulas, (o, value) => o.Table.FillFormulas = value.ToBoolean());
        t.Property("PreserveFormatting As Boolean", o => o.Table.KeepFormats, (o, value) => o.Table.KeepFormats = value.ToBoolean());
        t.Property("PreserveColumnInfo As Boolean", o => o.Connection.Kind != ConnectionKind.Text && o.Table.KeepColumns, (o, value) => o.Table.KeepColumns = value.ToBoolean());
        t.Property("AdjustColumnWidth As Boolean", o => o.Table.FitColumns, (o, value) => o.Table.FitColumns = value.ToBoolean());
        t.Property("SaveData As Boolean", o => o.Table.SaveData, (o, value) => o.Table.SaveData = value.ToBoolean());
        t.Property("RefreshOnFileOpen As Boolean", o => o.Table.RefreshOnOpen, (o, value) => o.Table.RefreshOnOpen = value.ToBoolean());
        t.Property("BackgroundQuery As Boolean", o => o.Table.InBackground, (o, value) => o.Table.InBackground = value.ToBoolean());
        t.Property("EnableRefresh As Boolean", o => o.Table.RefreshAllowed, (o, value) => o.Table.RefreshAllowed = value.ToBoolean());
        t.Property("RefreshStyle As XlCellInsertionMode", o => o.Table.Style switch { RefreshStyle.Overwrite => 0, RefreshStyle.InsertRows => 2, _ => 1 }, (o, value) =>
            o.Table.Style = value.ToInt32() switch { 0 => RefreshStyle.Overwrite, 1 => RefreshStyle.InsertCells, 2 => RefreshStyle.InsertRows, _ => throw ExcelErrors.CannotSet("RefreshStyle", "QueryTable") });
        t.Property("RefreshPeriod As Long", o => o.Connection.RefreshEvery, (o, value) => o.Connection.RefreshEvery = value.ToInt32());
        t.Property("SavePassword As Boolean", o => o.Connection.SavePassword, (o, value) => o.Connection.SavePassword = value.ToBoolean());
        t.Property("MaintainConnection As Boolean", o => o.Connection.KeepOpen, (o, value) => o.Connection.KeepOpen = value.ToBoolean());
        t.Property("SourceConnectionFile As String", o => o.Connection.ConnectionFile ?? "", (o, value) => o.Connection.ConnectionFile = Said(value));
        t.Property("SourceDataFile As String", o => o.Connection.SourceFile ?? "", (o, value) => o.Connection.SourceFile = Said(value));
        t.Kept("HasAutoFormat As Boolean", false, Others);
        t.Kept("EnableEditing As Boolean", true, Others);
        t.Kept("RobustConnect As XlRobustConnect", 0, Others);
        t.Kept("TextFileVisualLayout As XlTextVisualLayoutType", 2, Others);
        t.Kept("TextFileTrailingMinusNumbers As Boolean", false, Others);
        t.Kept("EditWebPage", default, Others);
        t.Get("Refreshing As Boolean", _ => false);
        t.Get("FetchedRowOverflow As Boolean", o => Others(o).TryGetValue(Cut, out var cut) ? cut : false);
        t.Method("CancelRefresh", _ => { });
        t.Method("ResetTimer", _ => { });
        t.Harmless("CancelRefresh, ResetTimer");

        // Where it stands and what it is of.
        t.Get("Destination As Range", o => o.Table.Range is { } range ? new RangeObject(o.Sheet, new RangeRef(range.First)) : throw ExcelErrors.Failed());
        t.Get("ResultRange As Range", o => !o.Table.IsWaiting && o.Table.Range is { } range ? new RangeObject(o.Sheet, range) : throw ExcelErrors.Failed());
        t.Get("ListObject As ListObject", o => o.List() ?? throw ExcelErrors.Failed());
        t.Get("WorkbookConnection As WorkbookConnection", o => new ConnectionObject(o.Connection));
        t.Get("QueryType As XlQueryType", o => o.Connection.Kind switch { ConnectionKind.Odbc => 1, ConnectionKind.Web => 4, ConnectionKind.Text => 6, _ => 5 });
        t.Property("Connection", o => ConnectionText.Told(o.Connection), (o, value) => ConnectionText.Change(o.Connection, ConnectionText.Joined(value)));
        // Of a file and a page it is the error of a memory that is too small (measured).
        t.Property("CommandText", o => o.Connection.Kind is ConnectionKind.Text or ConnectionKind.Web ? throw new VbaException(7) : o.Connection.Command,
            (o, value) => o.Asking("CommandText").Command = ConnectionText.Joined(value));
        t.Property("Sql", o => o.Asking("Sql").Command, (o, value) => o.Asking("Sql").Command = ConnectionText.Joined(value));
        t.Property("CommandType As XlCmdType", o => (int)o.Asking("CommandType").CommandKind, (o, value) => ConnectionObject.SetCommandType(o.Asking("CommandType"), value));
        t.Get("Parameters As Parameters", o => new QueryParametersObject(o));
        t.Get("Recordset", _ => throw ExcelErrors.CannotGet("Recordset", "QueryTable"));
        t.Fails("Sort, _Sort", ExcelErrors.NoSuchMember);
        t.Kept("TablesOnlyFromHTML As Boolean", true);
        t.Method("SaveAsODC(ODCFileName As String, [Description], [Keywords])", (o, a) => ConnectionText.Save(o.Excel, o.Connection, a));

        // Text files.
        t.Property("TextFilePlatform As Long", o => PlatformOf(o.Text("TextFilePlatform")), (o, value) => SetPlatform(o.Text("TextFilePlatform"), value.ToInt32()));
        t.Property("TextFileStartRow As Long", o => o.Text("TextFileStartRow").FirstRow, (o, value) =>
            o.Text("TextFileStartRow").FirstRow = value.ToInt32() is >= 1 and var row ? row : throw ExcelErrors.CannotSet("TextFileStartRow", "QueryTable"));
        t.Property("TextFileParseType As XlTextParsingType", o => o.Text("TextFileParseType").Delimited ? 1 : 2, (o, value) => SetParsing(o.Text("TextFileParseType"), value));
        t.Property("TextFileTextQualifier As XlTextQualifier", o => QuoteOf(o.Text("TextFileTextQualifier")), (o, value) => SetQuote(o.Text("TextFileTextQualifier"), value));
        t.Property("TextFileConsecutiveDelimiter As Boolean", o => o.Text("TextFileConsecutiveDelimiter").Joined, (o, value) => o.Text("TextFileConsecutiveDelimiter").Joined = value.ToBoolean());
        t.Property("TextFileTabDelimiter As Boolean", o => o.Text("TextFileTabDelimiter").Tab, (o, value) => o.Text("TextFileTabDelimiter").Tab = value.ToBoolean());
        t.Property("TextFileSemicolonDelimiter As Boolean", o => o.Text("TextFileSemicolonDelimiter").Semicolon, (o, value) => o.Text("TextFileSemicolonDelimiter").Semicolon = value.ToBoolean());
        t.Property("TextFileCommaDelimiter As Boolean", o => o.Text("TextFileCommaDelimiter").Comma, (o, value) => o.Text("TextFileCommaDelimiter").Comma = value.ToBoolean());
        t.Property("TextFileSpaceDelimiter As Boolean", o => o.Text("TextFileSpaceDelimiter").Space, (o, value) => o.Text("TextFileSpaceDelimiter").Space = value.ToBoolean());
        t.Property("TextFileOtherDelimiter As String", o => o.Text("TextFileOtherDelimiter").Other?.ToString() ?? "", (o, value) => o.Text("TextFileOtherDelimiter").Other = Sign(value));
        t.Property("TextFileDecimalSeparator As String", o => o.Text("TextFileDecimalSeparator").DecimalSeparator, (o, value) => o.Text("TextFileDecimalSeparator").DecimalSeparator = value.ToText());
        t.Property("TextFileThousandsSeparator As String", o => o.Text("TextFileThousandsSeparator").ThousandsSeparator, (o, value) => o.Text("TextFileThousandsSeparator").ThousandsSeparator = value.ToText());
        t.Property("TextFilePromptOnRefresh As Boolean", o => o.Text("TextFilePromptOnRefresh").AskForFile, (o, value) => o.Text("TextFilePromptOnRefresh").AskForFile = value.ToBoolean());
        t.Property("TextFileColumnDataTypes", o => TypesOf(o.Text("TextFileColumnDataTypes")), (o, value) => SetTypes(o.Text("TextFileColumnDataTypes"), value));
        // Without widths it is the error of an argument that is missing (measured).
        t.Property("TextFileFixedColumnWidths", o => WidthsOf(o.Text("TextFileFixedColumnWidths")), (o, value) => o.Text("TextFileFixedColumnWidths").Widths = Wholes(value));

        // Pages.
        t.Property("WebTables As String", o => string.Join(",", o.Web("WebTables").Tables), (o, value) =>
            o.Web("WebTables").Tables = [.. value.ToText().Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries).Select(name => name.Trim('"'))]);
        t.Property("WebSelectionType As XlWebSelectionType", o => o.Web("WebSelectionType") is var web && web.Tables.Count > 0 ? 3 : web.TablesOnly ? 2 : 1, (o, value) =>
        {
            var (web, kind) = (o.Web("WebSelectionType"), value.ToInt32());
            if (kind is < 1 or > 3)
                throw ExcelErrors.CannotSet("WebSelectionType", "QueryTable");
            web.TablesOnly = kind != 1;
            if (kind != 3)
                web.Tables = [];
        });
        t.Property("WebFormatting As XlWebFormatting", o => o.Web("WebFormatting").Formats switch { WebFormats.All => 1, WebFormats.RichText => 2, _ => 3 }, (o, value) =>
            o.Web("WebFormatting").Formats = value.ToInt32() switch { 1 => WebFormats.All, 2 => WebFormats.RichText, 3 => WebFormats.None, _ => throw ExcelErrors.CannotSet("WebFormatting", "QueryTable") });
        t.Property("WebPreFormattedTextToColumns As Boolean", o => o.Web("WebPreFormattedTextToColumns").SplitPreformatted, (o, value) => o.Web("WebPreFormattedTextToColumns").SplitPreformatted = value.ToBoolean());
        t.Property("WebConsecutiveDelimitersAsOne As Boolean", o => o.Web("WebConsecutiveDelimitersAsOne").Joined, (o, value) => o.Web("WebConsecutiveDelimitersAsOne").Joined = value.ToBoolean());
        t.Property("WebDisableDateRecognition As Boolean", o => o.Web("WebDisableDateRecognition").DatesAsText, (o, value) => o.Web("WebDisableDateRecognition").DatesAsText = value.ToBoolean());
        t.Property("PostText As String", o => o.Web("PostText").Post ?? "", (o, value) => o.Web("PostText").Post = Said(value));
        foreach (var property in new[] { "WebSingleBlockTextImport", "WebDisableRedirections" })
            t.Property($"{property} As Boolean", o => o.Web(property) != null && Others(o).TryGetValue(property, out var kept) && kept.ToBoolean(), (o, value) => Others(o)[o.Web(property) != null ? property : ""] = value.ToBoolean());

        t.Method("Refresh([BackgroundQuery]) As Boolean", async (o, _) =>
        {
            // A macro waits for the rows also where Excel would fetch them in the background: nothing would come before it has ended.
            await HostSource.RefreshAsync(o.Excel, o.Book, async () =>
            {
                var result = await o.Table.RefreshAsync();
                Others(o)[Cut] = result.Cut;
                return [result];
            });
            return true;
        });
        t.Method("Delete", o =>
        {
            var connection = o.Table.Connection;
            o.Table.Delete();
            Others(o).Clear();
            // The connection of a text file goes along (measured); that of a page as well (decided without measuring).
            if (connection is { Exists: true, Used: false, Kind: ConnectionKind.Text or ConnectionKind.Web })
                connection.Delete();
        });
        t.Inherits(Shared);
    });

    const string Cut = "FetchedRowOverflow";

    /// <summary>What the file has no place for, kept for the macros.</summary>
    static IDictionary<string, VbaValue> Others(QueryTableObject o) => o.Excel.KeptOf(o.Identity);

    /// <summary>The one in the workbook.</summary>
    /// <exception cref="VbaException">Error 424: it was deleted.</exception>
    public QueryTable Table => table.Exists ? table : throw ExcelErrors.Deleted();

    public WorkbookConnection Connection => Table.Connection ?? throw ExcelErrors.Failed();

    public override VbaType Type => Described;

    public override VbaObject? Parent => List() ?? Excel.ObjectOf(Sheet);

    public override object Identity => table;

    /// <summary>One that fills a plain range; the names of a table are the table's.</summary>
    QueryTable Plain(string property) => Table is { Table: null } plain ? plain : throw ExcelErrors.CannotGet(property, "QueryTable");

    WorkbookConnection Asking(string property) => Connection is { Kind: not (ConnectionKind.Text or ConnectionKind.Web) } asking ? asking : throw ExcelErrors.CannotGet(property, "QueryTable");

    TextSettings Text(string property) => Connection.Text ?? throw ExcelErrors.CannotGet(property, "QueryTable");

    WebSettings Web(string property) => Connection.Web ?? throw ExcelErrors.CannotGet(property, "QueryTable");

    /// <summary>The table it fills, as ListObjects has it; null for a plain range.</summary>
    VbaObject? List() => Table.Table is { } list ? new ListObjectObject(list) : null;

    static string? Said(VbaValue value) => value.ToText() is { Length: > 0 } text ? text : null;

    static char? Sign(VbaValue value) => value.ToText() is { Length: > 0 } text ? text[0] : null;

    // ---- What query tables and text connections say of a file alike

    /// <summary>xlMacintosh, xlWindows, or the number of the characters' set.</summary>
    public static VbaValue PlatformOf(TextSettings text) => text.CodePage switch { 1252 => 2, 10000 => 1, var number => number };

    public static void SetPlatform(TextSettings text, int platform) => text.CodePage = platform switch { 1 => 10000, 2 => 1252, 3 => 850, > 3 => platform, _ => throw ExcelErrors.Failed() };

    public static void SetParsing(TextSettings text, VbaValue value) => text.Delimited = value.ToInt32() switch { 1 => true, 2 => false, _ => throw ExcelErrors.Failed() };

    public static VbaValue QuoteOf(TextSettings text) => text.Quote switch { null => -4142, '\'' => 2, _ => 1 };

    public static void SetQuote(TextSettings text, VbaValue value) => text.Quote = value.ToInt32() switch { 1 => '"', 2 => '\'', -4142 => null, _ => throw ExcelErrors.Failed() };

    public static VbaValue KindsOf(TextSettings text) => TypesOf(text);

    public static void SetTypes(TextSettings text, VbaValue value) => text.Types = [.. Wholes(value).Select(n => n is >= 1 and <= 9 ? (TextColumnKind)(n - 1) : TextColumnKind.General)];

    public static VbaValue WidthsOf(TextSettings text) => text.Widths is { Count: > 0 } widths ? ChartReferences.Array([.. widths.Select(w => (VbaValue)(double)w)]) : VbaValue.Error(448);

    public static List<int> Wholes(VbaValue value) => value.IsArray ? [.. Enumerable.Range(0, value.AsArray!.Length).Select(i => value.AsArray.ElementAt(i).ToInt32())] : [value.ToInt32()];
}

/// <summary>QueryTables: what fills plain ranges of a sheet; those of tables are found by their tables (measured).</summary>
sealed class QueryTablesObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<QueryTablesObject>("QueryTables", t =>
    {
        t.Collection("QueryTable", o => o.All.Count, (o, index) =>
        {
            var all = o.All;
            return ArgumentReading.Place(index, all.Count, i => all[i].Name) is >= 0 and var at ? new QueryTableObject(all[at]) : throw ExcelErrors.OutOfRange();
        });
        t.Method("Add(Connection, Destination As Range, [Sql]) As QueryTable", (o, a) =>
        {
            var place = a.Range(1);
            if (place.Sheet != o.Sheet)
                throw ExcelErrors.Invalid();
            if (a[0].AsObject is { } other)
                throw ExcelErrors.NotDone(other is QueryTableObject ? "QueryTables.Add of another query table" : "QueryTables.Add of a recordset, an object of ADO,");
            var text = ConnectionText.Joined(a[0]);
            // Nothing that names a kind is error 1004 here (measured) and 5 in Connections.Add2.
            if (!ConnectionText.Read(text, out _, out _))
                throw ExcelErrors.Failed();
            var connection = ConnectionText.Make(o.Book, null, text, a.Has(2) ? ConnectionText.Joined(a[2]) : "");
            return new QueryTableObject(connection.Reserve(o.Sheet, place.Area.First));
        });
        t.Inherits(Shared);
    });

    IReadOnlyList<QueryTable> All => [.. Sheet.QueryTables.Where(q => q.Table == null)];

    public override VbaType Type => Described;

    public override VbaObject? Parent => Excel.ObjectOf(Sheet);

    /// <summary>
    /// The table ListObjects.Add makes for a source outside (xlSrcExternal, xlSrcQuery): it stands there at once with one column that waits for the first refresh, and has the name Excel gives it.
    /// </summary>
    /// <param name="source">What it is of: the text of a connection, or a WorkbookConnection.</param>
    public static Table MakeTable(Worksheet sheet, VbaValue source, CellRef at)
    {
        var book = sheet.Workbook;
        var connection = source.AsObject is ConnectionObject known ? known.Connection : ConnectionText.Make(book, null, ConnectionText.Joined(source));
        var word = book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Tabelle_ExterneDaten_" : "Table_ExternalData_";
        var n = 1;
        while (book.Tables[word + n.ToString(System.Globalization.CultureInfo.InvariantCulture)] != null)
            n++;
        return connection.Reserve(sheet, at, word + n.ToString(System.Globalization.CultureInfo.InvariantCulture)).Table!;
    }
}

/// <summary>Parameters: what the command or address of a query table asks for.</summary>
sealed class QueryParametersObject(QueryTableObject table) : SheetPart(table.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<QueryParametersObject>("Parameters", t =>
    {
        t.Collection("Parameter", o => o.All.Count, (o, index) =>
        {
            var all = o.All;
            return ArgumentReading.Place(index, all.Count, i => all[i].Name) is >= 0 and var at ? new QueryParameterObject(o, at) : throw ExcelErrors.OutOfRange();
        });
        t.Method("Add(Name As String, [iDataType]) As Parameter", (o, a) =>
        {
            o.Owner.Connection.AddParameter(a[0].ToText()).SqlType = a.Whole(1, 0);
            return new QueryParameterObject(o, o.All.Count - 1);
        });
        t.Method("Delete", o => o.Owner.Connection.ClearParameters());
        t.Inherits(Shared);
    });

    public QueryTableObject Owner => table;

    public IReadOnlyList<ConnectionParameter> All => table.Table.Parameters;

    public override VbaType Type => Described;

    public override VbaObject? Parent => table;
}

/// <summary>Parameter: a value a query asks for each time, of the user, of a cell, or always the same.</summary>
sealed class QueryParameterObject(QueryParametersObject parameters, int place) : SheetPart(parameters.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<QueryParameterObject>("Parameter", t =>
    {
        t.Get("Name As String", o => o.Own.Name);
        t.Get("Type As XlParameterType", o => o.Own.Source switch { ParameterSource.Value => 1, ParameterSource.Cell => 2, _ => 0 });
        t.Get("PromptString As String", o => o.Own.Prompt ?? "");
        t.Get("Value", o => o.Own.Source == ParameterSource.Value ? CellValues.Of(o.Own.Value) : throw ExcelErrors.Failed());
        t.Get("SourceRange As Range", o => o.Own.Source == ParameterSource.Cell && o.Own.Cell is { } cell ? o.Excel.CellsOf(o.Sheet, cell) ?? throw ExcelErrors.Failed() : throw ExcelErrors.Failed());
        t.Get("DataType As XlParameterDataType", o => o.Own.SqlType);
        t.Get("RefreshOnChange As Boolean", o => o.Own.RefreshOnChange);
        t.Method("SetParam(Type As XlParameterType, Value)", (o, a) =>
        {
            switch (a[0].ToInt32())
            {
                case 0:
                    o.Own.Ask(a[1].ToText());
                    break;
                case 1:
                    o.Own.Set(CellValues.From(a[1]));
                    break;
                case 2:
                    var cells = a.Range(1);
                    o.Own.Follow(cells.Sheet, cells.Area.First);
                    break;
                default:
                    throw ExcelErrors.Failed();
            }
        });
        t.Inherits(Shared);
    });

    ConnectionParameter Own => parameters.All is var all && place < all.Count ? all[place] : throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override VbaObject? Parent => parameters;
}
