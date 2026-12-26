using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Queries;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What a cache that no table shows yet is to summarize: a range, a table or a name, or ranges to consolidate, or what a connection fetches.</summary>
sealed record PivotOrigin(string Name, IReadOnlyList<PivotRange>? Ranges, WorkbookConnection? Through = null);

/// <summary>
/// The records pivot tables summarize, as macros see them. PivotCaches.Create gives one no table shows yet: the workbook has it once a table is made of it.
/// </summary>
sealed class PivotCacheObject : BookPart
{
    PivotCache? cache;
    PivotOrigin? pending;

    public PivotCacheObject(PivotCache cache) : base(cache.Workbook) => this.cache = cache;

    public PivotCacheObject(Workbook book, PivotOrigin source) : base(book) => pending = source;

    /// <summary>The version said when it was made, which its tables take, those of 1 the version 0 (measured); null for none, which is the newest.</summary>
    public int? Asked { get; init; }

    public static readonly VbaType Described = VbaType.Of<PivotCacheObject>("PivotCache", t =>
    {
        t.Method("CreatePivotTable(TableDestination, [TableName], [ReadData], [DefaultVersion]) As PivotTable", async (o, a) => await o.MakeAsync(null, a[0], a.Text(1), a.Has(3) ? a[3].ToInt32() : null));
        t.Method("CreatePivotChart(ChartDestination, [XlChartType], [Left], [Top], [Width], [Height]) As Shape", (o, a) => o.MakeChart(a));
        t.Method("Refresh", async (o, _) => { await o.RefreshAsync(); return default; });
        t.Get("Index As Long", o => IndexOf(o.Cache));
        t.Get("RecordCount As Long", o => o.Cache.RecordCount);
        t.Get("RefreshDate As Date", o => o.Cache.RefreshedDate is { } date ? VbaValue.Date(date) : throw ExcelErrors.CannotGet("RefreshDate", "PivotCache"));
        t.Get("RefreshName As String", o => o.Cache.RefreshedBy ?? "");
        t.Get("MemoryUsed As Long", o => 0);
        t.Property("SourceData", o => o.pending is { } source ? source.Name : PivotPlaces.Told(o.Cache, o.Book.Culture), (o, v) => o.TakeSource(v));
        t.Get("SourceType As XlPivotTableSourceType", o => o.pending != null ? o.pending.Through != null ? 2 : o.pending.Ranges != null ? 3 : 1 : o.Cache.SourceKind switch
        {
            PivotSourceKind.Consolidation => 3, PivotSourceKind.Scenario => 4, PivotSourceKind.External => 2, _ => 1,
        });
        Flag("RefreshOnFileOpen", c => c.RefreshOnLoad, (c, on) => c.RefreshOnLoad = on);
        Flag("EnableRefresh", c => c.AllowRefresh, (c, on) => c.AllowRefresh = on);
        Flag("OptimizeCache", c => c.OptimizeMemory, (c, on) => c.OptimizeMemory = on);
        Flag("UpgradeOnRefresh", c => c.UpgradeOnRefresh, (c, on) => c.UpgradeOnRefresh = on);
        t.Property("MissingItemsLimit As XlPivotTableMissingItems", o => o.Cache.MissingItemsLimit ?? -1, (o, v) => o.Set("MissingItemsLimit", () => o.Cache.MissingItemsLimit = v.ToInt32() is var limit && limit == -1 ? null : limit));
        t.Get("OLAP As Boolean", o => o.OnModel);
        // What only a source outside the workbook has raises 1004 for cells (measured).
        t.Property("IsConnected As Boolean", o => o.Outside("IsConnected").Kind == ConnectionKind.Model, (_, _) => throw ExcelErrors.CannotSet("IsConnected", "PivotCache"));
        t.Property("MaintainConnection As Boolean", o => o.Outside("MaintainConnection") != null, (o, v) => o.Outside("MaintainConnection").KeepOpen = v.ToBoolean());
        t.Get("QueryType As XlQueryType", o => o.Outside("QueryType").Kind switch { ConnectionKind.Odbc => 1, ConnectionKind.Web => 4, ConnectionKind.Text => 6, _ => 5 });
        t.Property("Connection", o => ConnectionText.Told(o.Outside("Connection")), (o, v) => ConnectionText.Change(o.Outside("Connection"), ConnectionText.Joined(v)));
        t.Property("CommandText", o => o.Outside("CommandText").Command, (o, v) => o.Outside("CommandText").Command = ConnectionText.Joined(v));
        t.Property("CommandType As XlCmdType", o => (int)o.Outside("CommandType").CommandKind, (o, v) => ConnectionObject.SetCommandType(o.Outside("CommandType"), v));
        t.Property("RefreshPeriod As Long", o => o.Outside("RefreshPeriod").RefreshEvery, (o, v) => o.Outside("RefreshPeriod").RefreshEvery = v.ToInt32());
        t.Get("WorkbookConnection As WorkbookConnection", o => new ConnectionObject(o.Outside("WorkbookConnection")));
        t.Kept("BackgroundQuery As Boolean", false);
        t.Kept("SavePassword As Boolean", false);
        t.Get("Version As XlPivotTableVersionList", o => PivotChoices.Version(o.Cache.Root, "createdVersion"));
        t.Fails("Sql, Recordset, ResetTimer, LocalConnection, UseLocalConnection, ADOConnection, MakeConnection, SourceConnectionFile, SourceDataFile, RobustConnect", () => ExcelErrors.Failed());
        t.Fails("SaveAsODC", ExcelErrors.Invalid);
        t.Inherits(Shared);

        void Flag(string name, Func<PivotCache, bool> read, Action<PivotCache, bool> write) =>
            t.Property(name + " As Boolean", o => read(o.Cache), (o, v) => o.Set(name, () => write(o.Cache, v.ToBoolean())));
    });

    public override VbaType Type => Described;

    /// <summary>Whether its records are those of the workbook's data model.</summary>
    bool OnModel => pending != null ? pending.Through?.Kind == ConnectionKind.Model : Cache.IsOnModel;

    public override object Identity => (object?)cache ?? pending!;

    /// <summary>What it is to summarize, as long as no table shows it; null from then on.</summary>
    public PivotOrigin? Pending => pending;

    /// <exception cref="VbaException">Error 1004: no table shows it yet, or none does any longer.</exception>
    public PivotCache Cache => cache is { } there && Book.PivotCaches.Contains(there) ? there : throw ExcelErrors.Failed();

    public void Became(PivotCache made) => (cache, pending) = (made, null);

    public static int IndexOf(PivotCache cache) => cache.Workbook.PivotCaches.ToList().IndexOf(cache) + 1;

    /// <summary>The connection of records from outside the workbook.</summary>
    /// <exception cref="VbaException">Error 1004: they are of cells.</exception>
    WorkbookConnection Outside(string property) => pending?.Through ?? (pending == null ? Cache.Connection : null) ?? throw ExcelErrors.CannotGet(property, "PivotCache");

    void Set(string property, Action change)
    {
        try
        {
            change();
        }
        catch (Exception e) when (e is ArgumentException or FormatException)
        {
            throw ExcelErrors.CannotSet(property, "PivotCache");
        }
    }

    void TakeSource(VbaValue source)
    {
        var name = PivotPlaces.Source(Excel, Book, source);
        if (pending != null)
            pending = new PivotOrigin(name, null);
        else
            Set("SourceData", () => Cache.SetSource(name));
        Excel.Pend(Book);
    }

    async ValueTask RefreshAsync()
    {
        var tables = Cache.PivotTables;
        if (Cache.Connection is { } through)
        {
            await HostSource.RefreshAsync(Excel, Book, () => through.RefreshAsync());
        }
        else
        {
            Excel.Settle(Book);
            Cache.Refresh();
            Excel.Pend(Book);
        }
        foreach (var table in tables.Where(t => t.OnSheet))
            await new PivotTableObject(table).UpdatedAsync();
    }

    /// <summary>
    /// Makes a chart of it that shows no table of a sheet, which only the data model has (measured, as the place and the size where none is said, and the name).
    /// </summary>
    VbaValue MakeChart(VbaArguments a)
    {
        if (!OnModel)
            throw ExcelErrors.MethodFailed("CreatePivotChart", "PivotCache");
        if ((a[0].AsObject switch { SheetObject given => given.Sheet, null => Book.Sheet(a[0].ToText()), _ => null }) is not { Kind: SheetKind.Worksheet } sheet)
            throw ExcelErrors.Invalid();
        var (kind, _) = ChartChoices.KindOf(a.Has(1) ? a[1] : 51) ?? (ChartKind.Column, null);
        var made = sheet.AddPivotChart(kind, Book.Model, "A1").Drawing;
        double At(int argument, double missing) => a.Has(argument) && !a[argument].IsEmpty ? a[argument].ToDouble() : missing;
        var shape = new ShapeObject(made);
        foreach (var (property, value) in new[] { ("Left", At(2, 0)), ("Top", At(3, 0)), ("Width", At(4, 360)), ("Height", At(5, 216)) })
            shape.Let(property, value);
        made.Name = "Chart " + made.Name[(made.Name.LastIndexOf(' ') + 1)..];
        if (pending != null && made.Chart!.PivotTable is { } table)
            Became(table.Cache);
        return shape;
    }

    /// <summary>Makes a pivot table of it.</summary>
    /// <param name="home">The sheet it goes to where the place names none.</param>
    /// <param name="place">The cell it begins in: a range, "Sheet2!R3C1"; an empty text for a new sheet, as old recorders wrote it.</param>
    /// <param name="name">Its name; null for the next one free.</param>
    /// <param name="version">Its version, as XlPivotTableVersionList numbers them; null for the one said for the cache, or the engine's own.</param>
    public async ValueTask<VbaValue> MakeAsync(Worksheet? home, VbaValue place, string? name, int? version)
    {
        var book = Book;
        // A table cannot be older than its cache (measured).
        if (version > 0 && version < (Asked ?? (cache == null ? 8 : 0)))
            throw ExcelErrors.Invalid();
        home ??= book.ActiveSheet;
        Worksheet sheet;
        string cell;
        if (place.IsMissing || place.IsText && place.ToText().Length == 0)
        {
            sheet = book.AddSheet(before: home);
            await Excel.ActivateAsync(sheet);
            cell = "A3";
        }
        else
        {
            var to = PivotPlaces.Read(Excel, home, place) ?? throw ExcelErrors.MethodFailed("CreatePivotTable", "PivotCache");
            if (to.Sheet.Workbook != book)
                throw ExcelErrors.MethodFailed("CreatePivotTable", "PivotCache");
            (sheet, cell) = (to.Sheet, to.Area.First.ToString());
        }
        Excel.Settle(book);
        PivotTable made;
        try
        {
            var called = string.IsNullOrEmpty(name) ? null : name;
            if (pending is { Through.Kind: ConnectionKind.Model })
            {
                made = sheet.AddPivotTable(cell, book.Model, called);
            }
            else if (pending is { Through: { } through })
            {
                // The rows come before the table stands, so that its fields are known (decided without measuring).
                var others = sheet.PivotTables.ToHashSet();
                using (new HostSource(Excel, book))
                    await through.LoadAsync(LoadPlace.PivotTable(sheet, cell, called));
                made = sheet.PivotTables.First(t => !others.Contains(t));
            }
            else if (pending is { Ranges: { } ranges })
            {
                made = sheet.AddPivotTable(cell, ranges, called);
            }
            else if (pending is { } source)
            {
                made = sheet.AddPivotTable(cell, source.Name, called);
            }
            else
            {
                made = sheet.AddPivotTable(cell, Cache, called);
            }
        }
        catch (Exception e) when (e is ArgumentException or FormatException)
        {
            throw ExcelErrors.MethodFailed("CreatePivotTable", "PivotCache");
        }
        if (pending != null)
            Became(made.Cache);
        if (made.Cache.SourceKind != PivotSourceKind.Consolidation)
            made.AsMacrosMakeIt(version ?? (Asked == 1 ? 0 : Asked), Asked);
        Excel.Pend(book);
        var table = new PivotTableObject(made);
        await table.UpdatedAsync();
        return table;
    }
}

/// <summary>PivotCaches: the caches of a workbook.</summary>
sealed class PivotCachesObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<PivotCachesObject>("PivotCaches", t =>
    {
        t.Collection("PivotCache", o => o.Book.PivotCaches.Count, (o, index) =>
            ArgumentReading.Place(index, o.Book.PivotCaches.Count) is >= 0 and var place ? new PivotCacheObject(o.Book.PivotCaches[place]) : throw ExcelErrors.CannotGet("Item", "PivotCaches"));
        t.Method("Create(SourceType As XlPivotTableSourceType, [SourceData], [Version]) As PivotCache", (o, a) => o.Make("Create", a));
        t.Method("Add(SourceType As XlPivotTableSourceType, [SourceData]) As PivotCache", (o, a) => o.Make("Add", a));
        t.Hide("Add");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (Origin, nameof(PivotCachesObject));

    VbaValue Make(string method, VbaArguments a)
    {
        // Add makes caches of the kind of Excel 2002 (measured).
        int? asked = method == "Add" ? 1 : a.Has(2) ? a[2].ToInt32() : null;
        switch (a[0].ToInt32())
        {
            case 1:
                return new PivotCacheObject(Book, new PivotOrigin(PivotPlaces.Source(Excel, Book, a[1]), null)) { Asked = asked };
            case 3:
                return new PivotCacheObject(Book, new PivotOrigin("", Consolidated(a[1])));
            case -4148:
                // Of another table: its cache is shared.
                var cells = PivotPlaces.Read(Excel, Book.ActiveSheet, a[1]);
                var table = a[1].AsObject is PivotTableObject given ? given.Table : cells?.Sheet.PivotTableAt(cells.Area.Row, cells.Area.Column) ?? (a[1].IsText ? Book.PivotTable(a[1].ToText()) : null);
                return new PivotCacheObject((table ?? throw ExcelErrors.MethodFailed(method, "PivotCaches")).Cache);
            case 2:
                // The recorder gives the connection itself: ActiveWorkbook.Connections("Query - Sales"); without a source it is said later, which is not done here.
                var through = a[1].AsObject is ConnectionObject outside ? outside.Connection : a[1].IsText ? Book.Connections[a[1].ToText()] : null;
                return new PivotCacheObject(Book, new PivotOrigin("", null, through ?? throw ExcelErrors.NotDone("a pivot table of a source that is no connection of the workbook"))) { Asked = asked };
            default:
                throw ExcelErrors.MethodFailed(method, "PivotCaches");
        }
    }

    /// <summary>Array("Sheet1!R1C1:R5C5", "North") for one range, or an array of such arrays.</summary>
    List<PivotRange> Consolidated(VbaValue source)
    {
        if (source.AsArray is not { } array)
            return [new PivotRange(PivotPlaces.Source(Excel, Book, source))];
        var all = Enumerable.Range(0, array.Length).Select(array.ElementAt).ToList();
        if (all.Count == 0)
            throw ExcelErrors.MethodFailed("Create", "PivotCaches");
        if (all[0].AsArray == null)
            return [One(all)];
        return [.. all.Select(v => v.AsArray is { } one ? One([.. Enumerable.Range(0, one.Length).Select(one.ElementAt)]) : throw ExcelErrors.MethodFailed("Create", "PivotCaches"))];

        PivotRange One(List<VbaValue> parts) => new(PivotPlaces.Source(Excel, Book, parts[0]), [.. parts.Skip(1).Select(p => p.IsMissing || p.IsEmpty ? null : p.ToText())]);
    }
}
