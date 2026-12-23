using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>The order the items of a slicer stand in.</summary>
public enum SlicerSortOrder
{
    /// <summary>Numbers and dates from the smallest, texts in the order of the alphabet.</summary>
    Ascending,
    Descending,
    /// <summary>As the source has them: for slicers of OLAP sources alone.</summary>
    Source,
}

/// <summary>What slicers do with the items that other filters leave without data.</summary>
public enum SlicerCrossFilter
{
    /// <summary>They look like all others.</summary>
    None,

    /// <summary>They are pale and stand behind those with data.</summary>
    WithDataFirst,

    /// <summary>They are pale and stay in their places.</summary>
    InPlace,

    /// <summary>They are not shown.</summary>
    Hidden,
}

/// <summary>
/// The filter slicers show and set: of a column of a table, or of a field of pivot tables that summarize the same cache.
/// Several slicers may show one filter. It is a view of its part of the file; what it filters is the table's own filter,
/// or that of the pivot tables' field.
/// </summary>
public sealed partial class SlicerCache
{
    internal SlicerCache(Workbook workbook, string part) => (Workbook, Part) = (workbook, part);

    public Workbook Workbook { get; }

    internal string Part { get; }

    internal XElement Root => SlicerMarkup.Read(Workbook, Part, "slicerCacheDefinition") ?? throw new InvalidOperationException("The filter is no longer part of the workbook.");

    /// <summary>The filter's name, one of the names of the workbook too: Slicer_Region.</summary>
    public string Name => SlicerMarkup.Text(Root, "name") ?? "";

    /// <summary>The name of the column or the field it filters.</summary>
    public string SourceName => SlicerMarkup.Text(Root, "sourceName") ?? "";

    /// <summary>What ties the filter to a column of a table; null for one of pivot tables.</summary>
    XElement? TableLink => Root.Child("extLst").Children("ext").Select(e => e.Child("tableSlicerCache")).FirstOrDefault(e => e != null);

    /// <summary>Whether the filter is one of a table's column.</summary>
    internal bool OfTable => TableLink != null;

    /// <summary>The table whose column it filters; null for a filter of pivot tables, and where the table is gone.</summary>
    public Table? Table => TableLink is { } link && PivotMarkup.Int(link, "tableId") is { } id ? Workbook.Tables.FirstOrDefault(t => TableId(t) == id) : null;

    /// <summary>The column it filters; null for a filter of pivot tables, and where the column is gone.</summary>
    public TableColumn? Column => TableLink is { } link && PivotMarkup.Int(link, "column") is { } id ? Table?.Columns.FirstOrDefault(c => c.Id == id) : null;

    /// <summary>The number files name a table by; -1 where it has none.</summary>
    internal static int TableId(Table table) => SlicerMarkup.Read(table.Sheet.Workbook, table.Part, "table") is { } root && PivotMarkup.Int(root, "id") is { } id ? id : -1;

    /// <summary>The pivot tables whose field it filters, all at once; none for a filter of a table.</summary>
    public IReadOnlyList<PivotTable> PivotTables => Linked(Workbook, Root);

    /// <summary>The pivot tables a part names by their sheets' numbers and their names.</summary>
    internal static List<PivotTable> Linked(Workbook book, XElement root)
    {
        var tables = new List<PivotTable>();
        foreach (var entry in root.Child("pivotTables").Children("pivotTable"))
        {
            var name = SlicerMarkup.Text(entry, "name");
            if (PivotMarkup.Int(entry, "tabId") is { } id && book.SheetOf(id) is { } sheet && sheet.PivotTables.FirstOrDefault(t => t.Name == name) is { } table && !tables.Contains(table))
                tables.Add(table);
        }
        return tables;
    }

    /// <summary>
    /// The pivot cache the filter's items are of; null for a filter of a table, and where the workbook has none of the
    /// number the file gives.
    /// </summary>
    public PivotCache? PivotCache => Data is { } data && PivotMarkup.UInt(data, "pivotCacheId") is { } id
        ? PivotTables.Select(t => t.CacheOrNull).FirstOrDefault(c => c != null) ?? Workbook.PivotCaches.FirstOrDefault(c => c.Identifier == id) : null;

    /// <summary>What the file says of a filter of pivot tables: tabular for one of records, olap for one of an OLAP source.</summary>
    XElement? Data => Root.Child("data")?.Elements().FirstOrDefault(e => e.Name.LocalName is "tabular" or "olap");

    /// <summary>
    /// Whether the filter is one of an OLAP source or of the data model: its items are those the file keeps, and only the
    /// server could answer another choice.
    /// </summary>
    public bool IsOlap => Data?.Name.LocalName == "olap";

    /// <summary>The element that holds what the filter says of its items: their order and what becomes of those without data.</summary>
    XElement? Settings => TableLink ?? Data;

    /// <summary>The order of the items.</summary>
    public SlicerSortOrder SortOrder => (string?)(IsOlap ? Level(0) : Settings)?.Attribute("sortOrder") switch
    {
        "descending" => SlicerSortOrder.Descending,
        "natural" => SlicerSortOrder.Source,
        null when IsOlap => SlicerSortOrder.Source,
        _ => SlicerSortOrder.Ascending,
    };

    /// <summary>Whether texts that are in one of the lists of the program (the days, the months) come in the list's order.</summary>
    public bool SortByLists => Settings is not { } settings || PivotMarkup.Flag(settings, "customListSort", true);

    /// <summary>What becomes of the items other filters leave without data.</summary>
    public SlicerCrossFilter CrossFilter => HidesItems ? SlicerCrossFilter.Hidden : (string?)(IsOlap ? Level(0) : Settings)?.Attribute("crossFilter") switch
    {
        "none" => SlicerCrossFilter.None,
        "showItemsWithNoData" => SlicerCrossFilter.InPlace,
        _ => SlicerCrossFilter.WithDataFirst,
    };

    bool HidesItems => Root.Child("extLst").Children("ext").Any(e => e.Child("slicerCacheHideItemsWithNoData") != null);

    /// <summary>Whether a filter of pivot tables shows the items the source no longer has and the cache still knows.</summary>
    public bool ShowsLostItems => Data is not { Name.LocalName: "tabular" } data || PivotMarkup.Flag(data, "showMissing", true);

    /// <summary>The slicers that show the filter, sheet by sheet.</summary>
    public IReadOnlyList<Slicer> Slicers => [.. Workbook.Sheets.SelectMany(s => s.Slicers).Where(s => string.Equals(s.CacheName, Name, StringComparison.OrdinalIgnoreCase))];

    public override string ToString() => $"SlicerCache {Name}";
}
