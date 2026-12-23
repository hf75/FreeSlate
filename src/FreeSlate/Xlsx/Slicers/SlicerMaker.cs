using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;
using static FreeSlate.Xlsx.Slicers.SlicerMarkup;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>Makes filters, and the slicers and timelines that show them, as Excel 16 does.</summary>
static class SlicerMaker
{
    /// <summary>The root of a new filter's part.</summary>
    static XElement Named(Workbook book, FilterKind kind, string source, string? name)
    {
        if (name != null)
            SlicerParts.CheckName(book, name, "");
        var root = kind == FilterKind.Timeline ? SlicerParts.Root("timelineCacheDefinition", X15) : SlicerParts.Root("slicerCacheDefinition", X14);
        root.Add(new XAttribute("name", PivotMarkup.Encode(name ?? SlicerParts.CacheName(book, kind, source))), new XAttribute(Xr10 + "uid", SlicerParts.NewUid()), new XAttribute("sourceName", PivotMarkup.Encode(source)));
        return root;
    }

    /// <summary>The filter of a column of a table: the one it has, or a new one, which chooses what the table's own filter lets through.</summary>
    public static SlicerCache Filter(Table table, string column, string? name)
    {
        var book = table.Sheet.Workbook;
        var found = table.Columns.FirstOrDefault(c => string.Equals(c.Name, column, StringComparison.OrdinalIgnoreCase)) ?? throw new ArgumentException($"The table {table.Name} has no column {column}.", nameof(column));
        if (book.SlicerCaches.FirstOrDefault(c => c.OfTable && c.Table?.Part == table.Part && c.Column?.Id == found.Id) is { } there)
            return there;
        var root = Named(book, FilterKind.TableSlicer, found.Name, name);
        root.Add(new XElement(X14 + "extLst", new XElement(Main + "ext", new XAttribute("uri", TableCache), new XAttribute(XNamespace.Xmlns + "x15", X15.NamespaceName),
            new XElement(X15 + "tableSlicerCache", new XAttribute("tableId", PivotMarkup.Text(SlicerCache.TableId(table))), new XAttribute("column", PivotMarkup.Text(found.Id))))));
        var part = SlicerParts.AddCache(book, FilterKind.TableSlicer, root);
        return book.SlicerCaches.First(c => c.Part == part);
    }

    /// <summary>A field of a pivot table by its name or its caption, for a filter that is to be made of it.</summary>
    static PivotField Field(PivotTable table, string name)
    {
        if (table.Field(name) is not { IsValues: false } field)
            throw new ArgumentException($"The pivot table has no field {name}.", nameof(name));
        if (table.Cache.SourceKind == PivotSourceKind.External && !table.Cache.HasRecords)
            throw new InvalidOperationException("Only the server of an OLAP source knows the items of its fields.");
        if (!table.Cache.HasRecords)
            throw new InvalidOperationException(PivotTable.NoData);
        if (table.Cache.Fields[field.Index].IsCalculated)
            throw new InvalidOperationException($"{field.SourceName} is a calculated field, which has no items.");
        return field;
    }

    /// <summary>The filter slicers have of a field of a pivot table; null where there is none.</summary>
    public static SlicerCache? Known(PivotTable table, string field) => table.IsOnModel ? table.Workbook.SlicerCaches.FirstOrDefault(c => IsOf(c.SourceName, c.IsOlap, c.PivotTables, table, field)) : table.Field(field) is { IsValues: false } found
        ? table.Workbook.SlicerCaches.FirstOrDefault(c => !c.OfTable && string.Equals(c.SourceName, found.SourceName, StringComparison.OrdinalIgnoreCase) && c.PivotTables.Contains(table)) : null;

    /// <summary>Whether a filter is that of a hierarchy of the data model a name means, and filters the table.</summary>
    static bool IsOf(string source, bool olap, IReadOnlyList<PivotTable> tables, PivotTable table, string field) =>
        olap && string.Equals(source, table.Meant(field).Entry.Unique, StringComparison.OrdinalIgnoreCase) && tables.Contains(table);

    /// <summary>
    /// A new filter of a hierarchy of the data model: slicers show its members, or timelines its dates, whether the table shows the hierarchy or not.
    /// It names a cache of its own that has no fields (measured).
    /// </summary>
    static string ModelFilter(PivotTable table, FilterKind kind, string field, string? name)
    {
        var (book, (entry, level)) = (table.Workbook, table.Meant(field));
        if (entry.IsMeasure)
            throw new InvalidOperationException($"The measure {entry.Caption} has no items to choose from.");
        if (kind == FilterKind.Timeline && (entry.IsMade || entry.Hierarchy!.Levels[1].Column?.Model is not { Type: Model.ModelType.Date }))
            throw new InvalidOperationException($"A timeline is made of a column of dates, which {field} is not.");
        if (kind == FilterKind.Timeline ? KnownTimeline(table, field) != null : Known(table, field) != null)
            throw new InvalidOperationException($"The pivot table {table.Name} has a filter of the field {field} already.");
        var root = Named(book, kind, entry.Unique, name ?? SlicerParts.CacheName(book, kind, entry.IsMade ? entry.Caption : entry.FieldCaption(level), olap: true));
        var data = PivotMaker.SlicerData(book, kind == FilterKind.Timeline);
        var id = data.Identifier!.Value;
        root.Add(kind == FilterKind.Timeline
            ? new XElement(X15 + "state", new XAttribute("minimalRefreshVersion", "6"), new XAttribute("lastRefreshVersion", "6"), new XAttribute("pivotCacheId", id), new XAttribute("filterType", "unknown"))
            : new XElement(X14 + "data", new XElement(X14 + "olap", new XAttribute("pivotCacheId", id), new XElement(X14 + "levels", new XAttribute("count", "0")), new XElement(X14 + "selections", new XAttribute("count", "0")))));
        try
        {
            var part = Tied(table, kind, root, id, () =>
            {
                if (kind == FilterKind.Timeline)
                    table.Root.SetAttributeValue("minRefreshableVersion", "5");
            });
            data.RenewSlicerData();
            return part;
        }
        catch
        {
            SlicerParts.Settle(data);
            throw;
        }
    }

    /// <summary>The filter timelines have of a field of a pivot table; null where there is none.</summary>
    public static TimelineCache? KnownTimeline(PivotTable table, string field) => table.IsOnModel ? table.Workbook.TimelineCaches.FirstOrDefault(c => IsOf(c.SourceName, true, c.PivotTables, table, field)) : table.Field(field) is { IsValues: false } found
        ? table.Workbook.TimelineCaches.FirstOrDefault(c => string.Equals(c.SourceName, found.SourceName, StringComparison.OrdinalIgnoreCase) && c.PivotTables.Contains(table)) : null;

    /// <summary>
    /// A new filter of a field of a pivot table. It takes over what the table hides of the field, also what is left of a
    /// filter deleted before (measured). The table lists the field's items from then on, whether it shows the field or not.
    /// </summary>
    public static SlicerCache Filter(PivotTable table, string field, string? name)
    {
        if (table.IsOnModel)
        {
            var made = ModelFilter(table, FilterKind.PivotSlicer, field, name);
            return table.Workbook.SlicerCaches.First(c => c.Part == made);
        }
        var (book, found) = (table.Workbook, Field(table, field));
        if (Known(table, field) != null)
            throw new InvalidOperationException($"The pivot table {table.Name} has a filter of the field {found.SourceName} for slicers already.");
        var id = table.Cache.Identifier ?? PivotCache.FreeIdentifier(book);
        var root = Named(book, FilterKind.PivotSlicer, found.SourceName, name);
        root.Add(new XElement(X14 + "data", new XElement(X14 + "tabular", new XAttribute("pivotCacheId", id), new XElement(X14 + "items", new XAttribute("count", "0")))));
        var part = Tied(table, FilterKind.PivotSlicer, root, id, () => table.ListItems(found.Index));
        return book.SlicerCaches.First(c => c.Part == part);
    }

    /// <summary>A new filter of dates of a field of a pivot table, which shows the period the table's own filter of dates lets through.</summary>
    public static TimelineCache Timeline(PivotTable table, string field, string? name)
    {
        if (table.IsOnModel)
        {
            var made = ModelFilter(table, FilterKind.Timeline, field, name);
            return table.Workbook.TimelineCaches.First(c => c.Part == made);
        }
        var (book, found) = (table.Workbook, Field(table, field));
        if (!TimelineCache.HasDates(table.Cache, found.Index))
            throw new InvalidOperationException($"A timeline is made of a field of dates, which {found.SourceName} is not.");
        var id = table.Cache.Identifier ?? PivotCache.FreeIdentifier(book);
        var root = Named(book, FilterKind.Timeline, found.SourceName, name);
        root.Add(new XElement(X15 + "state", new XAttribute("minimalRefreshVersion", "6"), new XAttribute("lastRefreshVersion", "6"), new XAttribute("pivotCacheId", id), new XAttribute("filterType", "unknown")));
        var part = Tied(table, FilterKind.Timeline, root, id, () =>
        {
            table.Cache.Share(found.Index);
            table.ListItems(found.Index);
            table.Root.SetAttributeValue("minRefreshableVersion", "5");
        });
        return book.TimelineCaches.First(c => c.Part == part);
    }

    /// <summary>Adds a filter of a pivot table to the workbook and lays the table out with it.</summary>
    static string Tied(PivotTable table, FilterKind kind, XElement root, uint id, Action prepare)
    {
        var book = table.Workbook;
        root.AddFirst(new XElement(root.Name.Namespace + "pivotTables", new XElement(root.Name.Namespace + "pivotTable",
            new XAttribute("tabId", PivotMarkup.Text(book.IdOf(table.Sheet))), new XAttribute("name", PivotMarkup.Encode(table.Name)))));
        var part = SlicerParts.AddCache(book, kind, root);
        try
        {
            PivotChange.Run(book, [table], table.Cache, () =>
            {
                if (!table.IsOnModel)
                    table.Cache.Identify(id);
                prepare();
            });
        }
        catch
        {
            SlicerParts.RemoveCache(book, part, SlicerMarkup.Text(root, "name")!);
            throw;
        }
        return part;
    }

    /// <summary>What a new slicer or timeline is called: as its column, or the name its field has in the first of the reports (measured: "Area" for the field Region renamed so).</summary>
    static string Title(string source, IReadOnlyList<PivotTable> tables, ModelEntry? entry = null, int level = 1) => entry != null ? entry.FieldCaption(level) : tables.Count > 0 && tables[0].Field(source) is { IsValues: false, Caption: { Length: > 0 } caption } ? caption : source;

    /// <summary>The name of a new slicer or timeline: the one asked for, refused where another has it, or the next one free after that of its field.</summary>
    static string NameOf(Workbook book, string source, string? name)
    {
        if (name == null)
            return SlicerParts.FreeName(book, source);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (SlicerParts.NameTaken(book, name))
            throw new InvalidOperationException($"Another slicer or timeline is called {name} already.");
        return name;
    }

    /// <summary>
    /// Puts a slicer on a sheet. Without a size it is 144 points wide and as high as its header and eight items (measured:
    /// 198.75 points in a workbook of Calibri 11), its items 1.25 lines of the workbook's font and 1.5 points high.
    /// </summary>
    /// <param name="level">The level of a hierarchy of the data model whose members it shows; null for that of the slicers there are.</param>
    public static Slicer Show(Worksheet sheet, SlicerCache cache, double left, double top, double? width, double? height, string? name, string? caption, int? level = null)
    {
        var shown = level ?? cache.Slicers.FirstOrDefault()?.Level ?? 1;
        var (book, title) = (Ready(sheet, cache.Workbook, name), Title(cache.SourceName, cache.PivotTables, cache.IsOnModel ? cache.Entry : null, shown));
        var called = NameOf(book, title, name);
        var usual = SlicerFormats.Usual(book.Styles);
        var kind = cache.OfTable ? FilterKind.TableSlicer : FilterKind.PivotSlicer;
        sheet.AddFrame(kind, called, left, top, width ?? 144, height ?? usual.Height, () => SlicerFrames.Slicer(called, cache, caption ?? title, usual.Row, shown));
        // The members of a level are listed once a slicer shows it.
        if (cache.IsOnModel)
            cache.RenewMembers();
        return sheet.Slicer(called)!;
    }

    /// <summary>Puts a timeline on a sheet: 262.5 by 108 points without another size or style, scrolled to the last day or to the period chosen.</summary>
    public static Timeline Show(Worksheet sheet, TimelineCache cache, double left, double top, double? width, double? height, string? name, string? caption)
    {
        var (book, title) = (Ready(sheet, cache.Workbook, name), Title(cache.SourceName, cache.PivotTables, cache.IsOnModel ? cache.Entry : null));
        var called = NameOf(book, title, name);
        sheet.AddFrame(FilterKind.Timeline, called, left, top, width ?? 262.5, height ?? SlicerFormats.UsualTimeline(book.Styles), () => SlicerFrames.Timeline(called, cache, caption ?? title));
        var timeline = sheet.Timeline(called)!;
        timeline.Reveal();
        return timeline;
    }

    /// <summary>Refuses a sheet no slicer can stand on, and a name another one has.</summary>
    public static Workbook Ready(Worksheet sheet, Workbook book, string? name)
    {
        if (sheet.Workbook != book)
            throw new ArgumentException("The filter is one of another workbook.");
        sheet.Drawable();
        if (name != null)
            NameOf(book, name, name);
        return book;
    }
}
