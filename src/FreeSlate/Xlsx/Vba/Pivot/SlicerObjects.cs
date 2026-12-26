using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx.Vba;

/// <summary>SlicerCaches: the filters slicers and timelines of a workbook show, those of slicers first.</summary>
sealed class SlicerCachesObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<SlicerCachesObject>("SlicerCaches", t =>
    {
        t.Collection("SlicerCache", o => o.All.Count, (o, index) => At(o.All, index, c => c.Name));
        t.Method("Add2(Source, SourceField, [Name], [SlicerCacheType]) As SlicerCache", (o, a) => o.Add(a));
        t.Method("Add(Source, SourceField, [Name]) As SlicerCache", (o, a) => o.Add(a));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public List<SlicerCacheObject> All => [.. Book.SlicerCaches.Select(c => new SlicerCacheObject(Book, c, null)), .. Book.TimelineCaches.Select(c => new SlicerCacheObject(Book, null, c))];

    /// <summary>The one of a list an index means: a number from 1, or a name; for another number it is error 9, for another name 5 (measured).</summary>
    internal static T At<T>(IReadOnlyList<T> all, VbaValue index, Func<T, string> name) => ArgumentReading.Place(index, all.Count, i => name(all[i])) is >= 0 and var at ? all[at]
        : throw (index.IsText ? ExcelErrors.Invalid() : ExcelErrors.OutOfRange());

    SlicerCacheObject Add(VbaArguments a)
    {
        var name = a.Text(2);
        if (name is "")
            name = null;
        try
        {
            if (a[0].AsObject is PivotTableObject { Table: var pivot })
            {
                var field = a[1].AsObject is PivotFieldObject given ? given.Call("SourceName").ToText() : a[1].ToText();
                // A field may be named by the caption it has in the table.
                field = pivot.Field(field)?.SourceName ?? field;
                return a.Whole(3, 1) == 2 ? new SlicerCacheObject(Book, null, Book.AddTimelineCache(pivot, field, name)) : new SlicerCacheObject(Book, Book.AddSlicerCache(pivot, field, name), null);
            }
            if (TableOf(a[0]) is { } table)
            {
                var column = a[1].AsObject is { } named ? named.Call("Name").ToText() : a[1].IsText ? a[1].ToText() : table.Columns.ElementAtOrDefault(a[1].ToInt32() - 1)?.Name ?? throw ExcelErrors.Invalid();
                return new SlicerCacheObject(Book, Book.AddSlicerCache(table, column, name), null);
            }
        }
        catch (ArgumentException)
        {
            throw ExcelErrors.Invalid();
        }
        throw a[0].IsText ? ExcelErrors.NotDone("SlicerCaches.Add2 of a connection") : ExcelErrors.Invalid();
    }

    Table? TableOf(VbaValue source) => source.AsObject is { Type.Name: "ListObject" } list ? Book.Tables[list.Call("Name").ToText()] : null;
}

/// <summary>SlicerCache: the filter slicers show, or the period of timelines.</summary>
sealed class SlicerCacheObject(Workbook book, SlicerCache? slicer, TimelineCache? timeline) : BookPart(book)
{
    static readonly Choices<SlicerSortOrder> Orders = new((SlicerSortOrder.Source, 1), (SlicerSortOrder.Ascending, 2), (SlicerSortOrder.Descending, 3));
    static readonly Choices<SlicerCrossFilter> Crossings = new((SlicerCrossFilter.None, 1), (SlicerCrossFilter.WithDataFirst, 2), (SlicerCrossFilter.InPlace, 3), (SlicerCrossFilter.Hidden, 4));

    public static readonly VbaType Described = VbaType.Of<SlicerCacheObject>("SlicerCache", t =>
    {
        t.Property("Name As String", o => o.Name, (o, value) => o.Rename(value.ToText()));
        t.Get("SourceName As String", o => o.slicer?.SourceName ?? o.timeline!.SourceName);
        t.Get("Index As Long", o => new SlicerCachesObject(o.Book).All.FindIndex(c => c.Name == o.Name) + 1);
        t.Get("SlicerCacheType As XlSlicerCacheType", o => o.timeline != null ? 2 : 1);
        t.Get("SourceType As XlPivotTableSourceType", o => o.slicer is { IsOlap: true } ? 2 : 1);
        t.Get("OLAP As Boolean", o => o.slicer is { IsOlap: true });
        t.Get("List As Boolean", o => o.slicer?.Table != null);
        t.Get("ListObject As ListObject", o => o.slicer?.Table is { } table ? new ListObjectObject(table) : throw ExcelErrors.CannotGet("ListObject", "SlicerCache"));
        t.Get("Slicers As Slicers", o => new SlicersObject(o.Book, o));
        t.Get("PivotTables As SlicerPivotTables", o => o.slicer?.Table != null ? throw ExcelErrors.CannotGet("PivotTables", "SlicerCache") : new SlicerPivotTablesObject(o));
        // Asked of a timeline it is error 445 (measured).
        t.Get("SlicerItems As SlicerItems", o => new SlicerItemsObject(o, (o.timeline != null ? null : o.Plain("SlicerItems").Items) ?? throw ExcelErrors.NotDone("SlicerCache.SlicerItems of a timeline")));
        t.Get("VisibleSlicerItems As SlicerItems", o => new SlicerItemsObject(o, [.. o.Box("VisibleSlicerItems").Items.Where(i => i.Chosen)]));
        // Of the data model the items go by their whole names, all of them together by "[Sales].[Region].[All]" (measured).
        t.Property("VisibleSlicerItemsList", o => o.slicer is { IsOlap: true } ? CellValues.List([.. o.Visible.Select(n => (VbaValue)n)]) : throw ExcelErrors.Invalid(), async (o, value) => await o.ShowOnlyAsync(value));
        t.Get("SlicerCacheLevels As SlicerCacheLevels", o => new SlicerLevelsObject(o.slicer is { IsOlap: true } ? o : throw ExcelErrors.CannotGet("SlicerCacheLevels", "SlicerCache")));
        t.Get("WorkbookConnection As WorkbookConnection", o => o.slicer is { IsOlap: true } && o.Book.Connections[Model.ModelParts.ModelConnection] is { } model ? new ConnectionObject(model)
            : throw ExcelErrors.CannotGet("WorkbookConnection", "SlicerCache"));
        t.Property("SortItems As XlSlicerSort", o => Orders.Of(o.Plain("SortItems").SortOrder), (o, value) => o.Box("SortItems").SortOrder = Orders.Get(value, "SortItems", "SlicerCache"));
        t.Property("SortUsingCustomLists As Boolean", o => o.Box("SortUsingCustomLists").SortByLists, (o, value) => o.Box("SortUsingCustomLists").SortByLists = value.ToBoolean());
        t.Property("CrossFilterType As XlSlicerCrossFilterType", o => Crossings.Of(o.Plain("CrossFilterType").CrossFilter), (o, value) => o.Box("CrossFilterType").CrossFilter = Crossings.Get(value, "CrossFilterType", "SlicerCache"));
        t.Property("ShowAllItems As Boolean", o => o.slicer is { IsOlap: true } ? throw ExcelErrors.Invalid() : o.Box("ShowAllItems").ShowsLostItems, (o, value) => o.Box("ShowAllItems").ShowsLostItems = value.ToBoolean());
        t.Get("FilterCleared As Boolean", o => !(o.slicer?.IsFiltered ?? o.timeline!.IsFiltered));
        t.Kept("RequireManualUpdate As Boolean", false);
        t.Get("TimelineState As TimelineState", o => new TimelineStateObject(o, o.timeline ?? throw ExcelErrors.CannotGet("TimelineState", "SlicerCache")));
        t.Method("ClearManualFilter", async (o, _) => await o.ClearAsync());
        t.Method("ClearAllFilters", async (o, _) => await o.ClearAsync());
        t.Method("ClearDateFilter", async (o, _) => await o.ClearAsync());
        t.Method("Delete", (o, _) => o.Delete());
        t.Inherits(Shared);
    });

    readonly SlicerCache? slicer = slicer;
    readonly TimelineCache? timeline = timeline;

    public override VbaType Type => Described;

    public string Name => slicer?.Name ?? timeline!.Name;

    public SlicerCache? Slicer => slicer;

    public TimelineCache? Timeline => timeline;

    public IReadOnlyList<PivotTable> PivotTables => slicer?.PivotTables ?? timeline!.PivotTables;

    /// <summary>The filter of slicers; a timeline has no such member.</summary>
    SlicerCache Box(string member) => slicer ?? throw ExcelErrors.CannotGet(member, "SlicerCache");

    /// <summary>The same for what the levels of the data model say instead (measured: 1004).</summary>
    SlicerCache Plain(string member) => Box(member) is { IsOlap: false } own ? own : throw ExcelErrors.CannotGet(member, "SlicerCache");

    /// <summary>The items of the data model that are shown, by their whole names.</summary>
    public IReadOnlyList<string> Visible => slicer!.IsFiltered ? [.. slicer.Items.Where(i => i.Chosen).Select(i => i.UniqueName ?? i.Caption)] : [slicer.SourceName + ".[All]"];

    async ValueTask ShowOnlyAsync(VbaValue value)
    {
        if (slicer is not { IsOlap: true })
            throw ExcelErrors.Invalid();
        var names = (PivotPlaces.Names(value) ?? []).Where(n => n.Length > 0 && !n.EndsWith(".[All]", StringComparison.OrdinalIgnoreCase)).ToList();
        if (names.Count == 0)
        {
            slicer.ClearFilter();
        }
        else
        {
            var chosen = names.Select(n => slicer.Items.FirstOrDefault(i => string.Equals(i.UniqueName ?? i.Caption, n, StringComparison.OrdinalIgnoreCase))?.Caption ?? throw ExcelErrors.CannotSet("VisibleSlicerItemsList", "SlicerCache"));
            slicer.Choose([.. chosen]);
        }
        await FilteredAsync();
    }

    public VbaValue Sorted
    {
        get => Orders.Of(slicer!.SortOrder);
        set => slicer!.SortOrder = Orders.Get(value, "SortItems", "SlicerCacheLevel");
    }

    public VbaValue Crossed
    {
        get => Crossings.Of(slicer!.CrossFilter);
        set => slicer!.CrossFilter = Crossings.Get(value, "CrossFilterType", "SlicerCacheLevel");
    }

    void Rename(string name)
    {
        try
        {
            if (slicer != null)
                slicer.Name = name;
            else
                timeline!.Name = name;
        }
        catch (ArgumentException)
        {
            throw ExcelErrors.CannotSet("Name", "SlicerCache");
        }
    }

    async ValueTask ClearAsync()
    {
        slicer?.ClearFilter();
        timeline?.ClearFilter();
        await FilteredAsync();
    }

    void Delete()
    {
        slicer?.Delete();
        timeline?.Delete();
        Excel.Pend(Book);
    }

    /// <summary>What follows a changed filter: formulas and the events of the pivot tables.</summary>
    public async ValueTask FilteredAsync()
    {
        Excel.Pend(Book);
        foreach (var table in PivotTables)
            await new PivotTableObject(table).UpdatedAsync();
    }
}

/// <summary>SlicerCacheLevels: the levels of a hierarchy of the data model; a column has one, and those of hierarchies made of several are filtered by their first here.</summary>
sealed class SlicerLevelsObject(SlicerCacheObject cache) : BookPart(cache.Book)
{
    public static readonly VbaType Described = VbaType.Of<SlicerLevelsObject>("SlicerCacheLevels", t =>
    {
        t.Get("Count As Long", _ => 1);
        t.Get("Item([Level]) As SlicerCacheLevel", (o, a) => o.At(a));
        t.Get("_Default([Level]) As SlicerCacheLevel", (o, a) => o.At(a));
        t.Default("_Default");
        t.Hide("_Default");
        t.Each(o => [new SlicerLevelObject(o.Cache)]);
        t.Inherits(Shared);
    });

    SlicerCacheObject Cache => cache;

    SlicerLevelObject At(VbaArguments a)
    {
        var level = new SlicerLevelObject(cache);
        return !a.Has(0) || (a[0].IsText ? string.Equals(a[0].ToText(), level.Name, StringComparison.OrdinalIgnoreCase) : a[0].ToInt32() == 1) ? level : throw ExcelErrors.OutOfRange();
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => cache;
}

/// <summary>SlicerCacheLevel: the items of one level.</summary>
sealed class SlicerLevelObject(SlicerCacheObject cache) : BookPart(cache.Book)
{
    public static readonly VbaType Described = VbaType.Of<SlicerLevelObject>("SlicerCacheLevel", t =>
    {
        t.Get("Name As String", o => o.Name);
        t.Get("Count As Long", o => o.Cache.Slicer!.Items.Count);
        t.Get("Ordinal As Long", _ => 1);
        t.Get("SlicerItems As SlicerItems", o => new SlicerItemsObject(o.Cache, o.Cache.Slicer!.Items));
        t.Property("CrossFilterType As XlSlicerCrossFilterType", o => o.Cache.Crossed, (o, value) => o.Cache.Crossed = value);
        t.Property("SortItems As XlSlicerSort", o => o.Cache.Sorted, (o, value) => o.Cache.Sorted = value);
        t.Get("VisibleSlicerItemsList", o => CellValues.List([.. o.Cache.Visible.Select(n => (VbaValue)n)]));
        t.Inherits(Shared);
    });

    SlicerCacheObject Cache => cache;

    public string Name => ModelFields.Of(Book)[cache.Slicer!.SourceName]?.Field(1) ?? cache.Slicer!.SourceName;

    public override VbaType Type => Described;

    public override VbaObject? Parent => cache;
}

/// <summary>A style of slicers or timelines, which macros find among those of tables: another description of TableStyle.</summary>
sealed class SlicerStyleObject(Workbook book, string name) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<SlicerStyleObject>("TableStyle", t =>
    {
        t.Get("Name As String", o => o.Own.Name);
        t.Get("_Default As String", o => o.Own.Name);
        t.Default("_Default");
        t.Get("NameLocal As String", o => o.Own.Builtin ? TableStyleObject.Local(o.Own.Name, o.Book.Culture) : o.Own.Name);
        t.Get("BuiltIn As Boolean", o => o.Own.Builtin);
        t.Get("ShowAsAvailableTableStyle As Boolean", _ => false);
        t.Get("ShowAsAvailablePivotTableStyle As Boolean", _ => false);
        t.Get("ShowAsAvailableSlicerStyle As Boolean", o => !o.Own.ForTimelines);
        t.Get("ShowAsAvailableTimelineStyle As Boolean", o => o.Own.ForTimelines);
        t.Unsupported("TableStyleElements As TableStyleElements", OfProgram);
        t.Unsupported("Duplicate([NewTableStyleName]) As TableStyle", OfProgram);
        t.Method("Delete", (o, _) => o.Delete());
        t.Inherits(Shared);
    });

    const string OfProgram = "cannot be done: styles of slicers are made and changed by the program here (Workbook.AddSlicerStyle)";

    SlicerStyle Own => Find(Book, name) ?? throw ExcelErrors.Deleted();

    void Delete() => throw ExcelErrors.NotDone("TableStyle.Delete of a style of slicers");

    public static SlicerStyle? Find(Workbook book, string name) => book.Styles.SlicerStyle(name) ?? book.Styles.TimelineStyle(name);

    /// <summary>The style a macro names for new slicers, or new timelines.</summary>
    /// <exception cref="VbaException">Error 5: there is no such style.</exception>
    public static string Named(Workbook book, VbaValue value, bool timelines) =>
        (value.AsObject is SlicerStyleObject given ? given.Own : Find(book, value.ToText())) is { } style && style.ForTimelines == timelines ? style.Name : throw ExcelErrors.Invalid();

    public override VbaType Type => Described;

    public override object Identity => (Origin, "slicers", name.ToUpperInvariant());
}

/// <summary>SlicerPivotTables: the pivot tables a filter works on.</summary>
sealed class SlicerPivotTablesObject(SlicerCacheObject cache) : BookPart(cache.Book)
{
    public static readonly VbaType Described = VbaType.Of<SlicerPivotTablesObject>("SlicerPivotTables", t =>
    {
        t.Collection("PivotTable", o => o.cache.PivotTables.Count, (o, index) => new PivotTableObject(SlicerCachesObject.At(o.cache.PivotTables, index, p => p.Name)));
        t.Method("AddPivotTable(PivotTable As PivotTable)", (o, a) => o.Link(a[0], true));
        t.Method("RemovePivotTable(PivotTable)", (o, a) => o.Link(a[0], false));
        t.Inherits(Shared);
    });

    readonly SlicerCacheObject cache = cache;

    public override VbaType Type => Described;

    public override VbaObject? Parent => cache;

    void Link(VbaValue value, bool linked)
    {
        var table = value.AsObject is PivotTableObject { Table: var given } ? given
            : SlicerCachesObject.At(cache.PivotTables, value, p => p.Name);
        try
        {
            if (linked)
            {
                cache.Slicer?.AddPivotTable(table);
                cache.Timeline?.AddPivotTable(table);
            }
            else
            {
                cache.Slicer?.RemovePivotTable(table);
                cache.Timeline?.RemovePivotTable(table);
            }
        }
        catch (ArgumentException)
        {
            throw ExcelErrors.MethodFailed(linked ? "AddPivotTable" : "RemovePivotTable", "SlicerPivotTables");
        }
        Excel.Pend(Book);
    }
}

/// <summary>SlicerItems: the items of a filter, all or those chosen.</summary>
sealed class SlicerItemsObject(SlicerCacheObject cache, IReadOnlyList<SlicerItem> items) : BookPart(cache.Book)
{
    public static readonly VbaType Described = VbaType.Of<SlicerItemsObject>("SlicerItems", t =>
    {
        // Those of the data model go by their whole names, "[Sales].[Region].&[East]".
        t.Collection("SlicerItem", o => o.items.Count, (o, index) => new SlicerItemObject(o.cache,
            (index.IsText && o.items.FirstOrDefault(i => string.Equals(i.UniqueName, index.ToText(), StringComparison.OrdinalIgnoreCase)) is { } whole ? whole : SlicerCachesObject.At(o.items, index, i => i.Caption)).Caption));
        t.Inherits(Shared);
    });

    readonly SlicerCacheObject cache = cache;
    readonly IReadOnlyList<SlicerItem> items = items;

    public override VbaType Type => Described;

    public override VbaObject? Parent => cache;
}

/// <summary>SlicerItem: an item of a filter. It is found again by its caption each time, as the filter's items are read anew after every change.</summary>
sealed class SlicerItemObject(SlicerCacheObject cache, string caption) : BookPart(cache.Book)
{
    public static readonly VbaType Described = VbaType.Of<SlicerItemObject>("SlicerItem", t =>
    {
        t.Get("Name As String", o => o.Item.UniqueName ?? o.Item.Caption);
        t.Get("Caption As String", o => o.Item.Caption);
        t.Get("Value As String", o => o.Item.Caption);
        t.Default("Value");
        t.Get("SourceName", o => o.Item.Caption);
        t.Get("SourceNameStandard As String", o => o.Item.Caption);
        t.Get("HasData As Boolean", o => o.Item.HasData);
        t.Property("Selected As Boolean", o => o.Item.Chosen, async (o, value) =>
        {
            var item = o.Item;
            if (item.Chosen == value.ToBoolean())
                return;
            item.Chosen = value.ToBoolean();
            await o.cache.FilteredAsync();
        });
        t.Inherits(Shared);
    });

    readonly SlicerCacheObject cache = cache;

    SlicerItem Item => cache.Slicer?.Item(caption) ?? throw ExcelErrors.Gone();

    public override VbaType Type => Described;

    public override VbaObject? Parent => cache;
}

/// <summary>TimelineState: the period timelines let through.</summary>
sealed class TimelineStateObject(SlicerCacheObject cache, TimelineCache timeline) : BookPart(cache.Book)
{
    public static readonly VbaType Described = VbaType.Of<TimelineStateObject>("TimelineState", t =>
    {
        t.Get("StartDate", o => o.Day(o.timeline.Start, "StartDate"));
        t.Get("EndDate", o => o.Day(o.timeline.End, "EndDate"));
        t.Get("FilterValue1", o => o.Day(o.timeline.Start, "FilterValue1"));
        t.Get("FilterValue2", o => o.Day(o.timeline.End, "FilterValue2"));
        // One day is a filter "equals", more a filter "between", as the file has them.
        t.Get("FilterType As XlPivotFilterType", o => !o.timeline.IsFiltered ? throw ExcelErrors.CannotGet("FilterType", "TimelineState") : o.timeline.Start == o.timeline.End ? 29 : 35);
        t.Get("SingleRangeFilterState As Boolean", o => o.timeline.Start != null);
        t.Method("SetFilterDateRange(StartDate, EndDate) As XlFilterStatus", async (o, a) => await o.SetAsync(a[0], a[1]));
        t.Inherits(Shared);
    });

    readonly TimelineCache timeline = timeline;

    public override VbaType Type => Described;

    public override VbaObject? Parent => cache;

    VbaValue Day(DateTime? day, string member) => day is { } known ? VbaValue.Date(known) : throw ExcelErrors.CannotGet(member, "TimelineState");

    // What it answers: 0 where it was done, 1 for an end before the start, 2 for days with hours, 3 for what is no date.
    async ValueTask<VbaValue> SetAsync(VbaValue start, VbaValue end)
    {
        double first, last;
        try
        {
            (first, last) = (VbaRegion.Current.ToDate(start), VbaRegion.Current.ToDate(end));
        }
        catch (VbaException)
        {
            return 3;
        }
        if (first != Math.Floor(first) || last != Math.Floor(last))
            return 2;
        if (last < first)
            return 1;
        timeline.SetRange(VbaDates.ToDateTime(first), VbaDates.ToDateTime(last));
        await cache.FilteredAsync();
        return 0;
    }
}

/// <summary>Slicers: those that show one filter, or those that filter a pivot table or a table of cells.</summary>
sealed class SlicersObject(Workbook book, SlicerCacheObject? cache, PivotTable? table = null, Table? list = null) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<SlicersObject>("Slicers", t =>
    {
        t.Collection("Slicer", o => o.All.Count, (o, index) => SlicerCachesObject.At(o.All, index, s => s.Name));
        t.Method("Add(SlicerDestination, [Level], [Name], [Caption], [Top], [Left], [Width], [Height]) As Slicer", (o, a) => o.Add(a));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => cache ?? (table != null ? new PivotTableObject(table) : list != null ? new ListObjectObject(list) : base.Parent);

    /// <summary>Whether a filter works on the pivot table or the table these are of.</summary>
    bool IsOf(IReadOnlyList<PivotTable> tables, Table? filtered) => table != null && tables.Contains(table) || list != null && ReferenceEquals(filtered, list);

    List<SlicerObject> All =>
    [
        .. (cache != null ? cache.Slicer?.Slicers ?? [] : Book.SlicerCaches.Where(c => IsOf(c.PivotTables, c.Table)).SelectMany(c => c.Slicers)).Select(s => new SlicerObject(s, null)),
        .. (cache != null ? cache.Timeline?.Timelines ?? [] : Book.TimelineCaches.Where(c => IsOf(c.PivotTables, null)).SelectMany(c => c.Timelines)).Select(s => new SlicerObject(null, s)),
    ];

    SlicerObject Add(VbaArguments a)
    {
        if (cache == null)
            throw ExcelErrors.MethodFailed("Add", "Slicers");
        var sheet = a[0].AsObject is WorksheetObject { Sheet: var given } ? given : Book.Sheet(a[0].ToText()) ?? throw ExcelErrors.Invalid();
        if (sheet.Workbook != Book)
            throw ExcelErrors.MethodFailed("Add", "Slicers");
        var (name, caption) = (a.Text(2) is { Length: > 0 } text ? text : null, a.Has(3) ? a.Text(3) : null);
        double? width = a.Has(6) ? a.Number(6, 0) : null, height = a.Has(7) ? a.Number(7, 0) : null;
        try
        {
            // Without a place it goes into the middle of the window, as charts do; the sizes are those slicers and timelines begin with.
            var middle = ChartMaking.Middle(Excel, sheet, width ?? (cache.Slicer != null ? 144 : 262.5), height ?? (cache.Slicer != null ? 194.25 : 108));
            var (left, top) = (a.Has(5) ? a.Number(5, 0) : middle.Left, a.Has(4) ? a.Number(4, 0) : middle.Top);
            return cache.Slicer is { } slicer ? new SlicerObject(sheet.AddSlicer(slicer, left, top, width, height, name, caption), null)
                : new SlicerObject(null, sheet.AddTimeline(cache.Timeline!, left, top, width, height, name, caption));
        }
        catch (ArgumentException)
        {
            throw ExcelErrors.MethodFailed("Add", "Slicers");
        }
    }
}

/// <summary>Slicer: a box of buttons, or a timeline.</summary>
sealed class SlicerObject(Slicer? slicer, Timeline? timeline) : SheetPart(slicer?.Sheet ?? timeline!.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<SlicerObject>("Slicer", t =>
    {
        t.Property("Name As String", o => o.Name, (o, value) => o.Set("Name", () => o.Rename(value.ToText())));
        t.Property("Caption As String", o => o.slicer?.Caption ?? o.timeline!.Caption, (o, value) => o.Set("Caption", () =>
        {
            if (o.slicer != null)
                o.slicer.Caption = value.ToText();
            else
                o.timeline!.Caption = value.ToText();
        }));
        t.Property("Left As Double", o => o.Drawing.Left, (o, value) => o.Set("Left", () => o.Drawing.Left = value.ToDouble()));
        t.Property("Top As Double", o => o.Drawing.Top, (o, value) => o.Set("Top", () => o.Drawing.Top = value.ToDouble()));
        t.Property("Width As Double", o => o.Drawing.Width, (o, value) => o.Set("Width", () => o.Drawing.Width = value.ToDouble()));
        t.Property("Height As Double", o => o.Drawing.Height, (o, value) => o.Set("Height", () => o.Drawing.Height = value.ToDouble()));
        // The height files name for slicers nobody changed is told as 27 pixels (measured).
        t.Property("RowHeight As Double", o => o.Box("RowHeight").RowHeight is var height && Math.Abs(height - 19) < 0.001 ? 20.25 : height, (o, value) => o.Set("RowHeight", () => o.Box("RowHeight").RowHeight = value.ToDouble()));
        t.Property("ColumnWidth As Double", o => o.Box("ColumnWidth").ColumnWidth, (o, value) => o.Set("ColumnWidth", () => o.Box("ColumnWidth").ColumnWidth = value.ToDouble()));
        t.Property("NumberOfColumns As Long", o => o.Box("NumberOfColumns").Columns, (o, value) => o.Set("NumberOfColumns", () => o.Box("NumberOfColumns").Columns = value.ToInt32()));
        t.Property("DisplayHeader As Boolean", o => o.Box("DisplayHeader").ShowHeader, (o, value) =>
        {
            if (o.slicer != null)
                o.slicer.ShowHeader = value.ToBoolean();
            else
                o.timeline!.ShowHeader = value.ToBoolean();
        });
        t.Property("DisableMoveResizeUI As Boolean", o => o.slicer?.LockedPosition ?? false, (o, value) => o.Box("DisableMoveResizeUI").LockedPosition = value.ToBoolean());
        t.Property("Locked As Boolean", o => o.Drawing.Locked, (o, value) => o.Drawing.Locked = value.ToBoolean());
        t.Property("Style", o => StyleOf(o.Book, o.StyleName), (o, value) => o.Set("Style", () => o.StyleName = value.AsObject is { } style ? style.Call("Name").ToText() : value.ToText()));
        t.Get("SlicerCache As SlicerCache", o => o.Cache);
        t.Get("SlicerCacheType As XlSlicerCacheType", o => o.timeline != null ? 2 : 1);
        t.Get("SlicerCacheLevel As SlicerCacheLevel", o => o.Cache is { Slicer.IsOlap: true } own ? new SlicerLevelObject(own) : throw ExcelErrors.CannotGet("SlicerCacheLevel", "Slicer"));
        t.Get("Shape As Shape", o => new ShapeObject(o.Drawing));
        t.Get("ActiveItem As SlicerItem", o => o.Box("ActiveItem").Items is [var first, ..] ? new SlicerItemObject(o.Cache, first.Caption) : throw ExcelErrors.CannotGet("ActiveItem", "Slicer"));
        t.Get("TimelineViewState As TimelineViewState", o => new TimelineViewStateObject(o, o.timeline ?? throw ExcelErrors.CannotGet("TimelineViewState", "Slicer")));
        t.Method("Delete", (o, _) => o.Delete());
        t.Method("Copy", async (o, _) => await DrawingClips.CopyAsync(o.Excel, [o.Drawing], false));
        t.Method("Cut", async (o, _) => await DrawingClips.CopyAsync(o.Excel, [o.Drawing], true));
        t.Inherits(Shared);
    });

    readonly Slicer? slicer = slicer;
    readonly Timeline? timeline = timeline;

    public override VbaType Type => Described;

    public string Name => slicer?.Name ?? timeline!.Name;

    /// <summary>The slicer or timeline an object on a sheet shows; null for others.</summary>
    public static SlicerObject? Of(SheetDrawing drawing) => drawing.Home.Slicers.FirstOrDefault(s => s.Drawing.Number == drawing.Number) is { } slicer ? new(slicer, null)
        : drawing.Home.Timelines.FirstOrDefault(t => t.Drawing.Number == drawing.Number) is { } timeline ? new(null, timeline) : null;

    SheetDrawing Drawing => slicer?.Drawing ?? timeline!.Drawing;

    SlicerCacheObject Cache => slicer != null ? new SlicerCacheObject(Book, slicer.Cache, null) : new SlicerCacheObject(Book, null, timeline!.Cache);

    string StyleName
    {
        get => slicer != null ? slicer.StyleName ?? Book.DefaultSlicerStyle : timeline!.StyleName ?? Book.DefaultTimelineStyle;
        set
        {
            if (slicer != null)
                slicer.StyleName = value;
            else
                timeline!.StyleName = value;
        }
    }

    Slicer Box(string member) => slicer ?? throw ExcelErrors.CannotGet(member, "Slicer");

    /// <summary>A style by its name as the object Excel gives for it; the name where there is no such object.</summary>
    internal static VbaValue StyleOf(Workbook book, string name)
    {
        return SlicerStyleObject.Find(book, name) is { } style ? new SlicerStyleObject(book, style.Name) : name;
    }

    void Set(string property, Action change)
    {
        try
        {
            change();
        }
        catch (ArgumentException)
        {
            throw ExcelErrors.CannotSet(property, "Slicer");
        }
    }

    void Rename(string name)
    {
        if (slicer != null)
            slicer.Name = name;
        else
            timeline!.Name = name;
    }

    void Delete()
    {
        slicer?.Delete();
        timeline?.Delete();
        Excel.Pend(Book);
    }
}

/// <summary>TimelineViewState: what a timeline shows of itself.</summary>
sealed class TimelineViewStateObject(SlicerObject owner, Timeline timeline) : SheetPart(timeline.Sheet)
{
    static readonly Choices<TimelineLevel> Levels = new((TimelineLevel.Years, 0), (TimelineLevel.Quarters, 1), (TimelineLevel.Months, 2), (TimelineLevel.Days, 3));

    public static readonly VbaType Described = VbaType.Of<TimelineViewStateObject>("TimelineViewState", t =>
    {
        t.Property("ShowHeader As Boolean", o => o.timeline.ShowHeader, (o, value) => o.timeline.ShowHeader = value.ToBoolean());
        t.Property("ShowSelectionLabel As Boolean", o => o.timeline.ShowSelectionLabel, (o, value) => o.timeline.ShowSelectionLabel = value.ToBoolean());
        t.Property("ShowTimeLevel As Boolean", o => o.timeline.ShowTimeLevel, (o, value) => o.timeline.ShowTimeLevel = value.ToBoolean());
        t.Property("ShowHorizontalScrollbar As Boolean", o => o.timeline.ShowScrollBar, (o, value) => o.timeline.ShowScrollBar = value.ToBoolean());
        t.Property("Level As XlTimelineLevel", o => Levels.Of(o.timeline.Level), (o, value) => o.timeline.Level = Levels.Get(value, "Level", "TimelineViewState"));
        t.Inherits(Shared);
    });

    readonly Timeline timeline = timeline;

    public override VbaType Type => Described;

    public override VbaObject? Parent => owner;
}

static partial class ExcelLibrary
{
    static partial void AddSlicers(VbaLibrary l)
    {
        foreach (var type in new[]
        {
            SlicerCachesObject.Described, SlicerCacheObject.Described, SlicerPivotTablesObject.Described, SlicerItemsObject.Described, SlicerItemObject.Described, SlicersObject.Described,
            SlicerObject.Described, TimelineStateObject.Described, TimelineViewStateObject.Described, SlicerLevelsObject.Described, SlicerLevelObject.Described, SlicerStyleObject.Described,
        })
        {
            l.Add(type);
        }
    }
}

sealed partial class WorkbookObject
{
    static partial void AddSlicers(VbaTypeBuilder<WorkbookObject> t)
    {
        t.Get("SlicerCaches As SlicerCaches", o => new SlicerCachesObject(o.Book));
        t.Get("ActiveSlicer As Slicer", o => o.Excel.SelectedOn(o.Book.ActiveSheet) is IDrawn { Drawings: [{ IsSlicer: true } box] } && SlicerObject.Of(box) is { } slicer ? slicer : VbaValue.Nothing);
        // A name nobody knows is error 5 (measured).
        t.Property("DefaultSlicerStyle", o => new SlicerStyleObject(o.Book, o.Book.DefaultSlicerStyle), (o, value) => o.Book.DefaultSlicerStyle = SlicerStyleObject.Named(o.Book, value, false));
        t.Property("DefaultTimelineStyle", o => new SlicerStyleObject(o.Book, o.Book.DefaultTimelineStyle), (o, value) => o.Book.DefaultTimelineStyle = SlicerStyleObject.Named(o.Book, value, true));
    }
}

sealed partial class PivotTableObject
{
    static partial void DescribeOthers(VbaTypeBuilder<PivotTableObject> t) => t.Get("Slicers As Slicers", o => new SlicersObject(o.Book, null, o.Table));
}
