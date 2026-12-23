using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>What becomes of slicers and timelines when the tables, the pivot tables and the sheets they belong to are changed, copied or deleted.</summary>
static class SlicerEdits
{
    /// <summary>
    /// Tables were changed. A filter whose column is gone goes with its slicers, wherever they stand: the column was
    /// deleted, the table made a range, cleared or resized without it, or its sheet deleted. A column with another name
    /// gives it to its filter, and to the captions that were the old one; the names of the filter and the slicers stay
    /// (all measured).
    /// </summary>
    public static void Settle(Workbook book)
    {
        foreach (var cache in book.SlicerCaches.Where(c => c.OfTable).ToList())
        {
            if (cache.Column is { } column)
                cache.Follow(column.Name);
            else
                cache.Remove();
        }
    }

    /// <summary>
    /// A sheet is about to be deleted: its slicers and timelines go, and the filters nothing shows any more, as with the
    /// last of their slicers deleted; other filters let go of its pivot tables (measured).
    /// </summary>
    public static void Deleting(Worksheet sheet)
    {
        var book = sheet.Workbook;
        if (book.SlicerCaches.Count == 0 && book.TimelineCaches.Count == 0)
            return;
        foreach (var table in sheet.PivotTables)
            SlicerSync.Gone(table);
        foreach (var slicer in sheet.Slicers)
        {
            var cache = slicer.CacheOrNull;
            slicer.Take();
            if (cache is { Slicers.Count: 0 })
                End(cache.Delete, cache.Remove);
        }
        foreach (var timeline in sheet.Timelines)
        {
            var cache = timeline.CacheOrNull;
            timeline.Take();
            if (cache is { Timelines.Count: 0 })
                End(cache.Delete, cache.Remove);
        }

        // A report on a protected sheet that would have to be laid out anew stays as it is.
        static void End(Action delete, Action remove)
        {
            try
            {
                delete();
            }
            catch (InvalidOperationException)
            {
                remove();
            }
        }
    }

    /// <summary>
    /// A sheet was copied. The slicers of the copy get names of their own, the first with a number no other has: "Region 1".
    /// Those that show the filter of a table or a pivot table copied with them get a filter of their own, which filters the
    /// copies and has the same items chosen; the others show the same filter as the slicers they were copied from. The
    /// filters of slicers on other sheets filter a pivot table's copy too, but no copy of a table (all measured).
    /// </summary>
    /// <param name="sheet">The sheet that was copied.</param>
    /// <param name="copy">The copy, a sheet of the workbook already.</param>
    /// <param name="copies">The parts made, by those they were copied from.</param>
    public static void Copied(Worksheet sheet, Worksheet copy, IReadOnlyDictionary<string, string> copies)
    {
        var book = copy.Workbook;
        var made = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var slicer in copy.Slicers)
        {
            if (!made.TryGetValue(slicer.CacheName, out var filter))
                made[slicer.CacheName] = filter = slicer.CacheOrNull is not { } cache ? slicer.CacheName : cache.OfTable ? CopyOfTable(cache) : CopyOfReports(cache.Root, cache.Name, cache.SourceName, FilterKind.PivotSlicer, cache.IsOlap);
            slicer.Become(SlicerParts.CopyName(book, slicer.Name), filter);
        }
        foreach (var cache in book.SlicerCaches.Where(c => !c.OfTable && !Apart(made, c.Name)))
            Join(cache.Part, cache.Root);
        made.Clear();
        foreach (var timeline in copy.Timelines)
        {
            if (!made.TryGetValue(timeline.CacheName, out var filter))
                made[timeline.CacheName] = filter = timeline.CacheOrNull is not { } cache ? timeline.CacheName : CopyOfReports(cache.Root, cache.Name, cache.SourceName, FilterKind.Timeline, false);
            timeline.Become(SlicerParts.CopyName(book, timeline.Name), filter);
        }
        foreach (var cache in book.TimelineCaches.Where(c => !Apart(made, c.Name)))
            Join(cache.Part, cache.Root);

        // Whether a filter has a copy that filters the copies, or is one.
        static bool Apart(Dictionary<string, string> made, string name) => made.Any(m => !string.Equals(m.Key, m.Value, StringComparison.OrdinalIgnoreCase)
            && (string.Equals(m.Key, name, StringComparison.OrdinalIgnoreCase) || string.Equals(m.Value, name, StringComparison.OrdinalIgnoreCase)));

        // Ties the copies of pivot tables to a filter the pivot tables are tied to.
        void Join(string part, XElement root)
        {
            var (from, to) = (book.IdOf(sheet), book.IdOf(copy));
            var entries = root.Child("pivotTables").Children("pivotTable").Where(e => PivotMarkup.Int(e, "tabId") == from).ToList();
            if (entries.Count == 0)
                return;
            foreach (var entry in entries)
            {
                var tied = new XElement(entry);
                tied.SetAttributeValue("tabId", PivotMarkup.Text(to));
                entry.Parent!.Add(tied);
            }
            book.Parts.Write(part, root.Document!);
        }

        string CopyOfTable(SlicerCache cache)
        {
            if (cache.Table is not { } table || table.Sheet != sheet || !copies.TryGetValue(table.Part, out var part) || book.Tables.FirstOrDefault(t => string.Equals(t.Part, part, StringComparison.OrdinalIgnoreCase)) is not { } copied)
                return cache.Name;
            var root = Anew(cache.Root, SlicerParts.CacheName(book, FilterKind.TableSlicer, cache.SourceName));
            root.Descendants().First(e => e.Name.LocalName == "tableSlicerCache").SetAttributeValue("tableId", PivotMarkup.Text(SlicerCache.TableId(copied)));
            SlicerParts.AddCache(book, FilterKind.TableSlicer, root);
            return SlicerMarkup.Text(root, "name")!;
        }

        string CopyOfReports(XElement original, string name, string source, FilterKind kind, bool olap)
        {
            var (from, to) = (book.IdOf(sheet), book.IdOf(copy));
            if (!original.Child("pivotTables").Children("pivotTable").Any(e => PivotMarkup.Int(e, "tabId") == from))
                return name;
            var root = Anew(original, SlicerParts.CacheName(book, kind, source, olap));
            foreach (var entry in root.Child("pivotTables").Children("pivotTable").ToList())
            {
                if (PivotMarkup.Int(entry, "tabId") == from)
                    entry.SetAttributeValue("tabId", PivotMarkup.Text(to));
                else
                    entry.Remove();
            }
            SlicerParts.AddCache(book, kind, root);
            return SlicerMarkup.Text(root, "name")!;
        }

        static XElement Anew(XElement original, string name)
        {
            var root = new XElement(original);
            root.SetAttributeValue("name", PivotMarkup.Encode(name));
            if (SlicerMarkup.Uid(root) != null)
                root.SetAttributeValue(SlicerMarkup.Xr10 + "uid", SlicerParts.NewUid());
            return root;
        }
    }
}
