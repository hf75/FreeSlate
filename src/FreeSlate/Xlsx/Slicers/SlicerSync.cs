using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// What ties pivot tables together that slicers and timelines filter at once: whichever of them is changed, the others
/// hide the same items and have the same filter of dates, and the parts of the filters say what is chosen now and which
/// items have data (measured: an item hidden in one report is hidden in the other, its slicer shows it bare; a filter of
/// dates set in the second report filters the first and shows in the timeline).
/// </summary>
static class SlicerSync
{
    static bool None(Workbook book) => book.SlicerCaches.Count == 0 && book.TimelineCaches.Count == 0;

    /// <summary>The fields of a table that slicers filter, or timelines, by their places in its cache.</summary>
    public static IReadOnlyCollection<int> Fields(PivotTable table, bool timelines)
    {
        if (table.IsOnModel)
            return [];
        var names = timelines
            ? table.Workbook.TimelineCaches.Where(c => c.PivotTables.Contains(table)).Select(c => c.SourceName).ToList()
            : table.Workbook.SlicerCaches.Where(c => !c.OfTable && c.PivotTables.Contains(table)).Select(c => c.SourceName).ToList();
        if (names.Count == 0)
            return [];
        var fields = table.Cache.Fields;
        var count = table.Definition.Fields.Count;
        return [.. names.Select(name => IndexOf(fields, name)).Where(f => f >= 0 && f < count).Distinct()];
    }

    /// <summary>The hierarchies of the data model slicers filter a table by, or timelines, by their names in MDX: [Products].[Color].</summary>
    public static List<string> Hierarchies(PivotTable table, bool timelines = false) => None(table.Workbook) ? [] : timelines
        ? [.. table.Workbook.TimelineCaches.Where(c => c.PivotTables.Contains(table)).Select(c => c.SourceName)]
        : [.. table.Workbook.SlicerCaches.Where(c => c.IsOlap && c.PivotTables.Contains(table)).Select(c => c.SourceName)];

    /// <summary>Whether slicers or timelines filter a table by a field of a name.</summary>
    public static bool Filters(PivotTable table, string field) =>
        table.Workbook.SlicerCaches.Any(c => !c.OfTable && string.Equals(c.SourceName, field, StringComparison.OrdinalIgnoreCase) && c.PivotTables.Contains(table))
        || table.Workbook.TimelineCaches.Any(c => string.Equals(c.SourceName, field, StringComparison.OrdinalIgnoreCase) && c.PivotTables.Contains(table));

    /// <summary>The place of a field among a cache's, by its name; -1 for none.</summary>
    public static int IndexOf(IReadOnlyList<PivotCacheField> fields, string name)
    {
        for (var f = 0; f < fields.Count; f++)
        {
            if (string.Equals(fields[f].Name, name, StringComparison.OrdinalIgnoreCase))
                return f;
        }
        return -1;
    }

    /// <summary>The parts of the filters that name a table, with their entries for it.</summary>
    static List<(string Part, XElement Entry)> Entries(PivotTable table)
    {
        var book = table.Workbook;
        if (None(book))
            return [];
        var (id, name) = (book.IdOf(table.Sheet), table.Name);
        return [.. book.SlicerCaches.Select(c => (c.Part, c.Root)).Concat(book.TimelineCaches.Select(c => (c.Part, c.Root)))
            .SelectMany(c => c.Root.Child("pivotTables").Children("pivotTable").Where(e => PivotMarkup.Int(e, "tabId") == id && SlicerMarkup.Text(e, "name") == name).Select(e => (c.Part, e)))];
    }

    /// <summary>A table is about to get another name: its filters name it by that.</summary>
    public static void Renamed(PivotTable table, string name)
    {
        foreach (var (part, entry) in Entries(table))
        {
            entry.SetAttributeValue("name", PivotMarkup.Encode(name));
            table.Workbook.Parts.Write(part, entry.Document!);
        }
    }

    /// <summary>
    /// A table is about to go: its filters name it no longer. They stay with what they show, also where they have no table
    /// any more (measured: with the report cleared off its sheet its slicer keeps items and choice, and does nothing).
    /// </summary>
    public static void Gone(PivotTable table)
    {
        foreach (var (part, entry) in Entries(table))
        {
            var document = entry.Document!;
            var list = entry.Parent!;
            entry.Remove();
            if (!list.HasElements)
                list.Remove();
            table.Workbook.Parts.Write(part, document);
        }
    }

    /// <summary>
    /// Refuses another source for a table that filters connect to others: their items are those of one cache (measured:
    /// make p14, "one of two tables gets another source, a slicer for both").
    /// </summary>
    public static void Alone(PivotTable table)
    {
        if (Entries(table).Exists(e => SlicerCache.Linked(table.Workbook, e.Entry.Document!.Root!).Count > 1))
            throw new InvalidOperationException("The source of a PivotTable report that slicers or timelines connect to other reports cannot be changed: disconnect them from it or from the others first.");
    }

    /// <summary>A table summarizes another cache: its filters go along (measured: make p14, "… gets another source, its slicer its own"); part of the change.</summary>
    public static void Moved(PivotTable table, PivotCache cache)
    {
        if (Entries(table) is not { Count: > 0 } entries)
            return;
        var id = cache.Identifier ?? PivotCache.FreeIdentifier(table.Workbook);
        cache.Identify(id);
        foreach (var (part, entry) in entries)
        {
            var root = entry.Document!.Root!;
            (root.Child("data")?.Child("tabular") ?? root.Child("state"))?.SetAttributeValue("pivotCacheId", id);
            table.Workbook.Parts.Write(part, root.Document!);
        }
    }

    /// <summary>Whether slicers or timelines show a cache's fields.</summary>
    public static bool Keeps(PivotCache cache) => !None(cache.Workbook) && cache.Identifier is { } id
        && (cache.Workbook.SlicerCaches.Any(c => c.CacheId == id) || cache.Workbook.TimelineCaches.Any(c => c.CacheId == id));

    /// <summary>
    /// Has the tables that share slicers and timelines with some that were changed hide what those hide now; part of the
    /// change.
    /// </summary>
    /// <param name="book">The workbook.</param>
    /// <param name="changed">The tables that were changed; those that follow them join the list.</param>
    /// <param name="keep">Keeps a table before it is changed.</param>
    public static void Follow(Workbook book, IReadOnlyList<PivotTable> changed, Action<PivotTable> keep)
    {
        if (None(book))
            return;
        foreach (var table in changed)
        {
            foreach (var field in Fields(table, timelines: false).Union(Fields(table, timelines: true)))
            {
                if (table.Definition.Fields[field].Axis == PivotAxis.None)
                    table.Arrange(field);
            }
        }
        foreach (var cache in book.SlicerCaches.Where(c => !c.OfTable && !c.IsOlap))
            Share(cache.PivotTables, cache.SourceName, (table, field) => table.Picked(field), (a, b) => a == null ? b == null : b != null && a.SetEquals(b), (table, field, picked) => table.Pick(field, picked));
        foreach (var cache in book.SlicerCaches.Where(c => c.IsOnModel))
        {
            var tied = cache.PivotTables;
            if (tied.Count < 2 || cache.Entry is not { } entry || tied.FirstOrDefault(changed.Contains) is not { } first)
                continue;
            var (names, except) = first.Choice(entry);
            foreach (var table in tied)
            {
                if (table == first || table.Choice(entry) is var (own, without) && without == except && own.ToHashSet().SetEquals(names))
                    continue;
                keep(table);
                table.Choose(entry, names.Count > 0 ? ModelRenewal.LevelOf(entry, names[0]) : 1, names, except);
            }
        }
        foreach (var cache in book.TimelineCaches.Where(c => c.IsOnModel))
        {
            var tied = cache.PivotTables;
            if (tied.Count < 2 || cache.Entry is not { } entry || tied.FirstOrDefault(changed.Contains) is not { } first)
                continue;
            var wanted = first.DateFilter(entry);
            foreach (var table in tied)
            {
                if (table == first || SameFilter(table.DateFilter(entry), wanted))
                    continue;
                keep(table);
                table.FilterDates(ModelRenewal.Join(table.Cache, entry)[0], wanted == null ? null : new XElement(wanted));
            }
        }
        foreach (var cache in book.TimelineCaches.Where(c => !c.IsOnModel))
            Share(cache.PivotTables, cache.SourceName, (table, field) => table.DateFilter(field), SameFilter, (table, field, filter) => table.FilterDates(field, filter));

        void Share<T>(IReadOnlyList<PivotTable> tables, string name, Func<PivotTable, int, T?> what, Func<T?, T?, bool> same, Action<PivotTable, int, T?> give) where T : class
        {
            if (tables.Count < 2 || tables.FirstOrDefault(changed.Contains) is not { } first || IndexOf(first.Cache.Fields, name) is var field && field < 0)
                return;
            var wanted = what(first, field);
            foreach (var table in tables)
            {
                if (table == first || field >= table.Definition.Fields.Count || same(what(table, field), wanted))
                    continue;
                if (!changed.Contains(table))
                    keep(table);
                give(table, field, wanted);
            }
        }
    }

    /// <summary>Whether two filters of dates ask the same, whatever numbers they have.</summary>
    static bool SameFilter(XElement? a, XElement? b)
    {
        if (a == null || b == null)
            return a == b;
        var name = a.Name.Namespace + "autoFilter";
        return (string?)a.Attribute("type") == (string?)b.Attribute("type") && XNode.DeepEquals(a.Element(name), b.Element(name));
    }

    /// <summary>Has the filters say what the tables that were changed show now; where the field of one is gone, it goes too with all that shows it.</summary>
    public static void Finish(Workbook book, IReadOnlyCollection<PivotTable> changed)
    {
        if (None(book))
            return;
        foreach (var cache in book.SlicerCaches.Where(c => !c.OfTable && !c.IsOlap && c.PivotTables.Any(changed.Contains)).ToList())
            cache.Renew();
        foreach (var cache in book.SlicerCaches.Where(c => c.IsOnModel && c.PivotTables.Any(changed.Contains)).ToList())
            cache.RenewMembers();
        foreach (var cache in book.TimelineCaches.Where(c => c.PivotTables.Any(changed.Contains)).ToList())
            cache.Renew();
    }
}
