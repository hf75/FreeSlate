using System.Xml.Linq;
using FreeSlate.Xlsx.Slicers;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Pivot;

// The records slicers and timelines keep out of a table, and the items the other filters leave data.
sealed partial class PivotLayout
{
    /// <summary>The field whose own filter is left out where it is asked which of its items have data; -1 for none.</summary>
    readonly int apart = -1;

    /// <summary>The records of a table that all filters let through but that of one field: nothing is laid out.</summary>
    PivotLayout(PivotTable table, int apart)
    {
        (this.table, this.apart) = (table, apart);
        definition = table.Definition;
        cache = table.Cache;
        cacheFields = cache.Fields;
        records = cache.Records;
        book = table.Workbook;
        words = PivotWords.For(book.Culture);
        places = new int[]?[definition.Fields.Count];
        Included = Filter();
        Rows = Columns = new Axis();
    }

    /// <summary>The items of a field, by their places in the cache, of which the filters of the table's other fields leave records.</summary>
    internal static HashSet<int> WithData(PivotTable table, int field)
    {
        var layout = new PivotLayout(table, field);
        var group = layout.Grouping(field);
        var found = new HashSet<int>();
        foreach (var record in layout.Included)
            found.Add(layout.CacheItem(record, field, group));
        return found;
    }

    /// <summary>Whether a filter of dates asks the records themselves: that of a timeline does so for a field grouped by days, months or years, whose items are no dates.</summary>
    bool AsksRecords(int field) => cacheFields[field].Group is { By: not PivotGroupBy.Items };

    /// <summary>
    /// Adds what slicers and timelines ask of fields the table does not show: it is filtered by them as long as there is
    /// a slicer or a timeline (measured: with the slicer deleted the report shows everything again, though the file still
    /// marks the items that were hidden). A field above the table keeps its filter of dates also without a timeline.
    /// </summary>
    void Sliced(List<(int[] Places, bool[] Hidden, int Chosen)> tests)
    {
        foreach (var f in SlicerSync.Fields(table, timelines: false))
        {
            if (f != apart && definition.Fields[f].Axis == PivotAxis.None && Hidden(f) is var hidden && hidden.Contains(true))
                tests.Add((Places(f), hidden, -1));
        }
        var timed = SlicerSync.Fields(table, timelines: true);
        foreach (var filter in definition.Filters.Where(d => d.Criteria != null && (uint)d.Field < (uint)definition.Fields.Count && d.Field != apart && TimelineCache.IsOfDates(d.Type)))
        {
            // The items on the rows and the columns are asked themselves (Hidden).
            var (f, axis) = (filter.Field, definition.Fields[filter.Field].Axis);
            if (axis is PivotAxis.Row or PivotAxis.Column && !AsksRecords(f) || axis == PivotAxis.None && !timed.Contains(f) || FilterColumns.Values(table.Sheet, filter.Criteria!) is not { } test)
                continue;
            var passing = new int[records.Count];
            for (var r = 0; r < passing.Length; r++)
            {
                var value = records.Value(r, f, cacheFields[f].Items);
                passing[r] = test(Asked(filter, value), value.Kind == PivotValueKind.Date) ? 0 : -1;
            }
            tests.Add((passing, [false], -1));
        }
    }

    /// <summary>What a filter compares of a value: of a date the day alone where the filter goes by whole days, as those of timelines do.</summary>
    static CellValue Asked(FilterDefinition filter, PivotValue value) =>
        value.Kind == PivotValueKind.Date && WholeDays(filter.Criteria) ? Math.Floor(value.Number) : value.ToCell();

    internal static bool WholeDays(XElement? criteria) =>
        criteria?.Ancestors().FirstOrDefault(a => a.Name.LocalName == "filter").Child("extLst").Children("ext").Any(e => e.Child("pivotFilter") is { } own && PivotMarkup.Flag(own, "useWholeDay", false)) ?? false;
}
