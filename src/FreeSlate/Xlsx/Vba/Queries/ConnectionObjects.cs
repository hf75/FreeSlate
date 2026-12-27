using FreeSlate.Vba;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate.Xlsx.Vba;

/// <summary>WorkbookConnection: a way to a database, a file, a page or a query. Measured: questions/vba/vbaexcel3/14-queries.</summary>
sealed class ConnectionObject(WorkbookConnection connection) : BookPart(connection.Workbook)
{
    public static readonly VbaType Described = VbaType.Of<ConnectionObject>("WorkbookConnection", t =>
    {
        foreach (var name in new[] { "Name", "_Default" })
            t.Property(name + " As String", o => o.Connection.Name, (o, value) => o.Connection.Name = value.ToText());
        t.Default("_Default");
        t.Hide("_Default");
        t.Property("Description As String", o => o.Connection.Description, (o, value) => o.Connection.Description = value.ToText());
        t.Get("Type As XlConnectionType", o => ConnectionText.Types.Of(o.Connection.Kind));
        t.Property("RefreshWithRefreshAll As Boolean", o => o.Connection.RefreshWithAll, (o, value) => o.Connection.RefreshWithAll = value.ToBoolean());
        t.Get("InModel As Boolean", o => o.Connection.Kind is ConnectionKind.Model or ConnectionKind.Worksheet || o.Book.HasModel && o.Book.Model.Tables.Any(x => string.Equals(x.Connection, o.Connection.Name, StringComparison.OrdinalIgnoreCase)));
        t.Get("ModelTables As ModelTables", o => new ModelTablesObject(new ModelObject(o.Book), o.Connection));
        t.Get("Ranges As Ranges", o => new ConnectionRangesObject(o));
        // Each kind has its own object, and asking for that of another is an error (measured: 1004).
        foreach (var kind in ConnectionPartObject.Kinds)
            t.Get($"{kind} As {kind}", o => ConnectionPartObject.NameOf(o.Connection.Kind) == kind ? new ConnectionPartObject(o, kind) : throw ExcelErrors.CannotGet(kind, "WorkbookConnection"));
        t.Method("Refresh", async (o, _) =>
        {
            if (o.Connection.Kind is ConnectionKind.Model or ConnectionKind.Worksheet)
                await new ModelObject(o.Book).RefreshAsync(null);
            else
                await HostSource.RefreshAsync(o.Excel, o.Book, () => o.Connection.RefreshAsync());
        });
        // A connection that fills tables of the model takes them along (measured).
        t.Method("Delete", o => o.Connection.Delete());
        t.Inherits(Shared);
    });

    public WorkbookConnection Connection => connection.Exists ? connection : throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override object Identity => (Book, nameof(ConnectionObject), connection.Id);

    /// <summary>Has a connection ask in another way: XlCmdType, whose numbers are those files use.</summary>
    public static void SetCommandType(WorkbookConnection connection, VbaValue value) =>
        connection.CommandKind = value.ToInt32() is >= 1 and <= 8 and var type ? (CommandKind)type : throw ExcelErrors.Failed();
}

/// <summary>OLEDBConnection, ODBCConnection, TextConnection, DataFeedConnection, WorksheetDataConnection, ModelConnection: what a connection says of a source of its kind.</summary>
sealed class ConnectionPartObject(ConnectionObject owner, string kind) : BookPart(owner.Book)
{
    public static readonly string[] Kinds = ["OLEDBConnection", "ODBCConnection", "TextConnection", "DataFeedConnection", "WorksheetDataConnection", "ModelConnection"];

    /// <summary>The object a kind has; null for one without.</summary>
    public static string? NameOf(ConnectionKind kind) => kind switch
    {
        ConnectionKind.OleDb or ConnectionKind.Other => "OLEDBConnection", ConnectionKind.Odbc => "ODBCConnection", ConnectionKind.Text => "TextConnection", ConnectionKind.DataFeed => "DataFeedConnection",
        ConnectionKind.Worksheet => "WorksheetDataConnection", ConnectionKind.Model => "ModelConnection", _ => null,
    };

    static readonly Choices<ConnectionCredentials> Ways = new((ConnectionCredentials.Integrated, 0), (ConnectionCredentials.None, 1), (ConnectionCredentials.Stored, 2));

    public static readonly Dictionary<string, VbaType> Described = Kinds.ToDictionary(k => k, k => VbaType.Of<ConnectionPartObject>(k, t =>
    {
        if (k is "WorksheetDataConnection")
        {
            // Where the cells are is told as the recorder writes it: the workbook, and the table in it (measured).
            t.Property("Connection", o => "WORKSHEET;" + (o.Book.FileName ?? o.Excel.NameOf(o.Book)), (_, _) => throw ExcelErrors.CannotSet("Connection", k));
            t.Property("CommandText", o => $"{o.Excel.NameOf(o.Book)}!{o.Loaded?.Source}", (_, _) => throw ExcelErrors.CannotSet("CommandText", k));
            t.Property("CommandType As XlCmdType", _ => 7, (_, _) => throw ExcelErrors.CannotSet("CommandType", k));
            t.Inherits(Shared);
            return;
        }
        if (k is not "ModelConnection")
            t.Property("Connection", o => ConnectionText.Told(o.Own), (o, value) => ConnectionText.Change(o.Own, ConnectionText.Joined(value)));
        if (k is "TextConnection")
        {
            DescribeText(t);
            t.Inherits(Shared);
            return;
        }
        t.Property("CommandText", o => o.Own.Command, (o, value) => o.Own.Command = ConnectionText.Joined(value));
        // One that fills tables of the model asks for tables, whatever it asks for (measured).
        t.Property("CommandType As XlCmdType", o => (int)(o.Own.Modeled.Count > 0 ? CommandKind.Tables : o.Own.CommandKind), (o, value) => ConnectionObject.SetCommandType(o.Own, value));
        if (k is "OLEDBConnection" or "ODBCConnection" or "DataFeedConnection")
        {
            // A connection alone cannot be refreshed: what it fills can (measured: False).
            t.Property("EnableRefresh As Boolean", o => o.Filled.Any(q => q.RefreshAllowed), (o, value) => o.Each(q => q.RefreshAllowed = value.ToBoolean()));
            t.Property("RefreshOnFileOpen As Boolean", o => o.Own.RefreshOnOpen, (o, value) => o.Own.RefreshOnOpen = value.ToBoolean());
            t.Property("RefreshPeriod As Long", o => o.Own.RefreshEvery, (o, value) => o.Own.RefreshEvery = value.ToInt32());
            t.Property("SavePassword As Boolean", o => o.Own.SavePassword, (o, value) => o.Own.SavePassword = value.ToBoolean());
            t.Property("AlwaysUseConnectionFile As Boolean", o => o.Own.AlwaysUseConnectionFile, (o, value) => o.Own.AlwaysUseConnectionFile = value.ToBoolean());
            t.Property("SourceConnectionFile As String", o => o.Own.ConnectionFile ?? "", (o, value) => o.Own.ConnectionFile = Said(value));
            t.Property("SourceDataFile As String", o => o.Own.SourceFile ?? "", (o, value) => o.Own.SourceFile = Said(value));
            t.Property("ServerCredentialsMethod As XlCredentialsMethod", o => Ways.Of(o.Own.Credentials), (o, value) => o.Own.Credentials = Ways.TryGet(value, out var way) ? way : throw ExcelErrors.Failed());
            t.Get("Refreshing As Boolean", _ => false);
            t.Get("RefreshDate As Date", _ => throw ExcelErrors.Failed());
            t.Method("CancelRefresh", _ => { });
            t.Harmless("CancelRefresh");
            t.Method("Refresh", (o, _) => HostSource.RefreshAsync(o.Excel, o.Book, () => o.Own.RefreshAsync()));
            t.Method("SaveAsODC(ODCFileName As String, [Description], [Keywords])", (o, a) => ConnectionText.Save(o.Excel, o.Own, a));
        }
        if (k is "OLEDBConnection" or "ODBCConnection")
        {
            // A cube is never asked in the background (measured).
            t.Property("BackgroundQuery As Boolean", o => o.Own.CommandKind == CommandKind.Cube ? throw ExcelErrors.Invalid() : o.Own.InBackground, (o, value) => o.Own.InBackground = value.ToBoolean());
            t.Property("ServerSSOApplicationID As String", o => o.Own.SignOnId ?? "", (o, value) => o.Own.SignOnId = Said(value));
            t.Kept("RobustConnect As XlRobustConnect", 0, o => o.Excel.KeptOf(o.Identity));
        }
        if (k is "ODBCConnection")
            t.Property("SourceData", _ => throw ExcelErrors.Failed(), (_, _) => throw ExcelErrors.Failed());
        if (k is "OLEDBConnection")
        {
            t.Property("MaintainConnection As Boolean", o => o.Own.KeepOpen, (o, value) => o.Own.KeepOpen = value.ToBoolean());
            t.Get("OLAP As Boolean", o => o.Own.CommandKind == CommandKind.Cube);
            t.Get("IsConnected As Boolean", _ => false);
            t.Kept("UseLocalConnection As Boolean", false, o => o.Excel.KeptOf(o.Identity));
            // What only cubes have (measured of others: 1004, for the colors and styles of a server 5).
            foreach (var name in new[] { "LocalConnection", "MaxDrillthroughRecords As Long", "RetrieveInOfficeUILang As Boolean", "LocaleID As Long" })
                t.Property(name, _ => throw ExcelErrors.CannotGet(name.Split(' ')[0], "OLEDBConnection"), (_, _) => throw ExcelErrors.CannotSet(name.Split(' ')[0], "OLEDBConnection"));
            foreach (var name in new[] { "ServerFillColor", "ServerFontStyle", "ServerNumberFormat", "ServerTextColor" })
                t.Property(name + " As Boolean", _ => throw ExcelErrors.Invalid(), (_, _) => throw ExcelErrors.Invalid());
            t.Refused("ADOConnection, MakeConnection, Reconnect", "opens a database, which is the program's to do");
        }
        if (k is "ModelConnection")
            t.Refused("ADOConnection", "opens a database, which is the program's to do");
        // The model's connection has the sets of its pivot tables; that of a cube has none here, as nobody asks it, and others have no such thing (measured: 1004).
        if (k is "ModelConnection" or "OLEDBConnection")
        {
            t.Get("CalculatedMembers As CalculatedMembers", o => k is "ModelConnection" && CalculatedMembersObject.Of(o.Book, o) is { } sets ? sets
                : k is "ModelConnection" || o.Own.CommandKind == CommandKind.Cube ? new NoCalculatedMembersObject(o) : throw ExcelErrors.CannotGet("CalculatedMembers", k));
        }
        t.Inherits(Shared);
    }));

    static void DescribeText(VbaTypeBuilder<ConnectionPartObject> t)
    {
        t.Property("TextFilePlatform As XlPlatform", o => QueryTableObject.PlatformOf(o.Text), (o, value) => QueryTableObject.SetPlatform(o.Text, value.ToInt32()));
        t.Property("TextFileStartRow As Long", o => o.Text.FirstRow, (o, value) => o.Text.FirstRow = value.ToInt32() is >= 1 and var row ? row : throw ExcelErrors.Failed());
        t.Property("TextFileParseType As XlTextParsingType", o => o.Text.Delimited ? 1 : 2, (o, value) => QueryTableObject.SetParsing(o.Text, value));
        t.Property("TextFileTextQualifier As XlTextQualifier", o => QueryTableObject.QuoteOf(o.Text), (o, value) => QueryTableObject.SetQuote(o.Text, value));
        t.Property("TextFileConsecutiveDelimiter As Boolean", o => o.Text.Joined, (o, value) => o.Text.Joined = value.ToBoolean());
        t.Property("TextFileTabDelimiter As Boolean", o => o.Text.Tab, (o, value) => o.Text.Tab = value.ToBoolean());
        t.Property("TextFileSemicolonDelimiter As Boolean", o => o.Text.Semicolon, (o, value) => o.Text.Semicolon = value.ToBoolean());
        t.Property("TextFileCommaDelimiter As Boolean", o => o.Text.Comma, (o, value) => o.Text.Comma = value.ToBoolean());
        t.Property("TextFileSpaceDelimiter As Boolean", o => o.Text.Space, (o, value) => o.Text.Space = value.ToBoolean());
        t.Property("TextFileOtherDelimiter As String", o => o.Text.Other?.ToString() ?? "", (o, value) => o.Text.Other = Said(value)?[0]);
        t.Property("TextFileDecimalSeparator As String", o => o.Text.DecimalSeparator, (o, value) => o.Text.DecimalSeparator = value.ToText());
        t.Property("TextFileThousandsSeparator As String", o => o.Text.ThousandsSeparator, (o, value) => o.Text.ThousandsSeparator = value.ToText());
        t.Property("TextFilePromptOnRefresh As Boolean", o => o.Text.AskForFile, (o, value) => o.Text.AskForFile = value.ToBoolean());
        t.Property("TextFileColumnDataTypes", o => QueryTableObject.KindsOf(o.Text), (o, value) => QueryTableObject.SetTypes(o.Text, value));
        t.Property("TextFileFixedColumnWidths", o => QueryTableObject.WidthsOf(o.Text), (o, value) => o.Text.Widths = QueryTableObject.Wholes(value));
        t.Kept("TextFileHeaderRow As Boolean", false, o => o.Excel.KeptOf(o.Identity));
        t.Kept("TextFileTrailingMinusNumbers As Boolean", false, o => o.Excel.KeptOf(o.Identity));
        t.Kept("TextFileVisualLayout As XlTextVisualLayoutType", 2, o => o.Excel.KeptOf(o.Identity));
    }

    WorkbookConnection Own => owner.Connection;

    /// <summary>The table of the data model the connection fills.</summary>
    Model.ModelTable? Loaded => Book.Model.Tables.FirstOrDefault(t => string.Equals(t.Connection, Own.Name, StringComparison.OrdinalIgnoreCase));

    TextSettings Text => Own.Text ?? throw ExcelErrors.Failed();

    IEnumerable<QueryTable> Filled => Own.Workbook.Sheets.SelectMany(s => s.QueryTables).Where(q => q.ConnectionId == Own.Id);

    void Each(Action<QueryTable> change)
    {
        foreach (var table in Filled.ToList())
            change(table);
    }

    static string? Said(VbaValue value) => value.ToText() is { Length: > 0 } text ? text : null;

    public override VbaType Type => Described[kind];

    public override VbaObject? Parent => owner;

    public override object Identity => (owner.Identity, kind);
}

/// <summary>The calculated members of a connection no pivot table shows: none, and none can be made.</summary>
sealed class NoCalculatedMembersObject(ConnectionPartObject connection) : BookPart(connection.Book)
{
    public static readonly VbaType Described = VbaType.Of<NoCalculatedMembersObject>("CalculatedMembers", t =>
    {
        t.Collection("CalculatedMember", _ => 0, (_, _) => throw ExcelErrors.Invalid());
        t.Method("Add(Name As String, Formula, [SolveOrder], [Type], [Dynamic], [DisplayFolder], [HierarchizeDistinct]) As CalculatedMember", (_, _) => throw ExcelErrors.Failed());
        t.Method("_Add(Name As String, Formula As String, [SolveOrder], [Type]) As CalculatedMember", (_, _) => throw ExcelErrors.Failed());
        t.Method("AddCalculatedMember(Name As String, Formula, [SolveOrder], [Type], [DisplayFolder], [MeasureGroup], [ParentHierarchy], [ParentMember], [NumberFormat]) As CalculatedMember",
            (_, _) => throw ExcelErrors.Failed());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => connection;
}

/// <summary>Connections: the connections of a workbook in the order of their names (measured).</summary>
sealed class ConnectionsObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ConnectionsObject>("Connections", t =>
    {
        t.Collection("WorkbookConnection", o => o.All.Count, (o, index) =>
        {
            var all = o.All;
            return ArgumentReading.Place(index, all.Count, i => all[i].Name) is >= 0 and var at ? new ConnectionObject(all[at]) : throw ExcelErrors.OutOfRange();
        });
        t.Method("Add2(Name As String, Description As String, ConnectionString, CommandText, [lCmdtype], [CreateModelConnection], [ImportRelationships]) As WorkbookConnection", (o, a) => o.Add(a));
        t.Method("Add(Name As String, Description As String, ConnectionString, CommandText, [lCmdtype]) As WorkbookConnection", (o, a) => o.Add(a));
        t.Method("AddFromFile(Filename As String, [CreateModelConnection], [ImportRelationships]) As WorkbookConnection", (o, a) => o.AddFile(a));
        t.Method("_AddFromFile(Filename As String) As WorkbookConnection", (o, a) => o.AddFile(a));
        t.Inherits(Shared);
    });

    /// <summary>Those that lead somewhere: one that was deleted while a table uses it stays in the file, but is counted no more, so that a loop over the first one ends (measured).</summary>
    List<WorkbookConnection> All => [.. Book.Connections.Where(c => c.Kind != ConnectionKind.None).OrderBy(c => c.Name, StringComparer.OrdinalIgnoreCase)];

    async ValueTask<VbaValue> Add(VbaArguments a)
    {
        var source = ConnectionText.Joined(a[2]);
        if (source.StartsWith("WORKSHEET;", StringComparison.OrdinalIgnoreCase))
            return Load(ConnectionText.Joined(a[3]));
        var (isOfModel, isRelated) = (a.Flag(5, false), a.Flag(6, false));
        var isKnown = ConnectionText.Read(source, out var kind, out var reached);
        // The model takes statements and the names of tables from providers of OLE DB alone (measured).
        if (isOfModel && (!isKnown || kind != ConnectionKind.OleDb || (CommandKind)a.Whole(4, (int)CommandKind.Sql) is not (CommandKind.Sql or CommandKind.Table or CommandKind.Tables)))
            throw ExcelErrors.Invalid();
        if (isOfModel && ConnectionWords.QueryOf(reached) is { } asked)
        {
            // As the recorder writes a query that is loaded into the model.
            var query = Book.Queries[asked] ?? throw ExcelErrors.Failed();
            var filled = await new ModelObject(Book).LoadAsync(() => query.LoadAsync(LoadPlace.Model));
            if (a[0].ToText() is { Length: > 0 } name && (Book.Connections[name] ?? filled) == filled)
                filled.Name = name;
            filled.Description = a[1].ToText();
            return new ConnectionObject(filled);
        }
        var made = ConnectionText.Make(Book, a[0].ToText(), source, ConnectionText.Joined(a[3]), a.Whole(4, 0), a[1].ToText());
        return isOfModel ? await LoadAsync(made, isRelated) : new ConnectionObject(made);
    }

    /// <summary>Adds the connection a file describes. One that is no such file, or not there, is error 1004.</summary>
    async ValueTask<VbaValue> AddFile(VbaArguments a)
    {
        var path = ExcelApplication.PathOf(a, a[0].ToText());
        var file = Excel.FileOf(path) ?? throw ExcelErrors.Failed();
        WorkbookConnection made;
        try
        {
            made = Book.Connections.AddFile(file, path);
        }
        catch (InvalidDataException)
        {
            throw ExcelErrors.Failed();
        }
        if (!a.Flag(1, false))
            return new ConnectionObject(made);
        if (made.Query is { } query)
            return new ConnectionObject(await new ModelObject(Book).LoadAsync(() => query.LoadAsync(LoadPlace.Model)));
        return await LoadAsync(made, a.Flag(2, false));
    }

    /// <summary>Loads what a new connection leads to into the data model; without its rows there is no connection either.</summary>
    async ValueTask<VbaValue> LoadAsync(WorkbookConnection made, bool isRelated)
    {
        try
        {
            return new ConnectionObject(await new ModelObject(Book).LoadAsync(() => ModelLoading.Load(made, isRelated, isCopied: false, null, default)));
        }
        catch (VbaException)
        {
            made.Delete();
            throw;
        }
    }

    /// <summary>
    /// "WORKSHEET;C:\Book.xlsm" with "Book.xlsm!Sales" loads a table or a range of the workbook into the data model, as the recorder writes it. The connection gets the name such ones have
    /// ("WorksheetConnection_Sales"), whatever was said.
    /// </summary>
    VbaValue Load(string command)
    {
        var name = command[(command.IndexOf('!') + 1)..].Trim();
        Excel.Settle(Book);
        Model.ModelTable? made = null;
        ModelPart.Try(() => made = Book.Tables[name] is { } table ? Book.Model.AddTable(table)
            : PivotPlaces.Read(Excel, Book.ActiveSheet, name) is { } cells && cells.Sheet.Workbook == Book ? Book.Model.AddTable(cells.Sheet, cells.Area) : throw new ArgumentException("neither a table nor cells"), () => ExcelErrors.Failed());
        Excel.Pend(Book);
        return new ConnectionObject(Book.Connections[made!.Connection!]!);
    }

    public override VbaType Type => Described;
}

/// <summary>Ranges: the cells a connection fills.</summary>
sealed class ConnectionRangesObject(ConnectionObject owner) : BookPart(owner.Book)
{
    public static readonly VbaType Described = VbaType.Of<ConnectionRangesObject>("Ranges", t =>
    {
        t.Collection("Range", o => o.All.Count, (o, index) =>
        {
            var all = o.All;
            return ArgumentReading.Place(index, all.Count, _ => null) is >= 0 and var at ? new RangeObject(all[at].Sheet, all[at].Range!.Value) : throw ExcelErrors.OutOfRange();
        });
        t.Inherits(Shared);
    });

    IReadOnlyList<QueryTable> All => [.. Book.Sheets.SelectMany(s => s.QueryTables).Where(q => q.ConnectionId == owner.Connection.Id && q.Range != null)];

    public override VbaType Type => Described;

    public override VbaObject? Parent => owner;
}
