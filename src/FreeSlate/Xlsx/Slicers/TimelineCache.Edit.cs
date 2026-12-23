using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

// The pivot tables tied to the filter of timelines, and its end.
public sealed partial class TimelineCache
{
    /// <summary>
    /// Has the filter filter another pivot table too: its period becomes that of the timelines, whatever it was before. It
    /// has to summarize the same records.
    /// </summary>
    /// <exception cref="InvalidOperationException">The pivot table summarizes other records, or its sheet is protected.</exception>
    public void AddPivotTable(PivotTable table)
    {
        ArgumentNullException.ThrowIfNull(table);
        var tables = PivotTables;
        if (tables.Contains(table))
            return;
        if (Entry is { } entry)
        {
            if (!table.IsOnModel || table.Workbook != Workbook)
                throw new InvalidOperationException($"The pivot table {table.Name} is not on the data model the filter {Name} is of.");
            SlicerParts.Whole(Workbook, Part, () => PivotChange.Run(Workbook, [table], null, () =>
            {
                var asked = tables.Count > 0 ? tables[0].DateFilter(entry) is { } other ? new XElement(other) : null : Filter(table);
                SlicerParts.Tie(Workbook, Part, Root, table);
                table.FilterDates(ModelRenewal.Join(table.Cache, entry)[0], asked);
                table.Root.SetAttributeValue("minRefreshableVersion", "5");
            }));
            return;
        }
        SlicerParts.CheckTie(Workbook, table, CacheId, Name);
        var field = SlicerSync.IndexOf(table.Cache.Fields, SourceName);
        if (field < 0)
            throw new InvalidOperationException($"The field of the filter {Name} is gone.");
        SlicerParts.Whole(Workbook, Part, () => PivotChange.Run(Workbook, [table], null, () =>
        {
            var filter = tables.Count > 0 ? tables[0].DateFilter(field) is { } other ? new XElement(other) : null : Filter(table);
            SlicerParts.Tie(Workbook, Part, Root, table);
            table.ListItems(field);
            table.FilterDates(field, filter);
            table.Root.SetAttributeValue("minRefreshableVersion", "5");
        }));
    }

    /// <summary>The filter of a pivot table that asks what the part says: of a filter that lost all its tables.</summary>
    XElement? Filter(PivotTable table)
    {
        if (Period is var (first, last) && FilterType is "dateBetween" or "dateEqual")
            return Between(table, first, last);
        if (Root.Child("timelinePivotFilter").Child("autoFilter") is not { } asked)
            return null;
        var main = table.Main;
        return new XElement(main + "filter", new XAttribute("fld", "0"), new XAttribute("type", FilterType), new XAttribute("evalOrder", "-1"), new XAttribute("id", "0"),
            new XElement(main + "autoFilter", new XAttribute("ref", "A1"), asked.Elements().Select(e => In(main, e))));
    }

    /// <summary>
    /// Lets go of a pivot table: it keeps the period as long as it shows the field, and shows everything again where it does
    /// not (measured). The timelines keep the period, also without any table.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet of the pivot table is protected.</exception>
    public void RemovePivotTable(PivotTable table)
    {
        ArgumentNullException.ThrowIfNull(table);
        if (!PivotTables.Contains(table))
            return;
        SlicerParts.Whole(Workbook, Part, () => Untie([table]));
        Renew();
    }

    void Untie(IReadOnlyList<PivotTable> tables)
    {
        var field = FieldOf(tables[0]);
        if (Entry is { } entry)
        {
            SlicerParts.Release(Workbook, Part, Root, tables, [.. tables.Where(t => t.DateFilter(entry) != null)]);
            return;
        }
        var filtered = field < 0 ? [] : tables.Where(t => t.Definition.Fields[field].Axis == PivotAxis.None && t.DateFilter(field) != null).ToList();
        SlicerParts.Release(Workbook, Part, Root, tables, filtered);
    }

    /// <summary>
    /// Takes the filter out of the workbook, with all timelines that show it, its name among the workbook's, and the pivot
    /// cache where neither a pivot table nor another filter needs it. A pivot table keeps the period where it shows the
    /// field, and shows everything where it does not.
    /// </summary>
    /// <exception cref="InvalidOperationException">A timeline is locked on a protected sheet, or a pivot table that has to be laid out anew stands on one.</exception>
    public void Delete()
    {
        foreach (var timeline in Timelines)
            timeline.Changeable();
        if (PivotTables is { Count: > 0 } tables)
            SlicerParts.Whole(Workbook, Part, () => Untie(tables));
        Remove();
    }

    /// <summary>The pivot cache the filter's dates are of; null where the workbook has none of the number the file gives.</summary>
    public PivotCache? PivotCache => PivotTables.Select(t => t.CacheOrNull).FirstOrDefault(c => c != null) ?? (CacheId is { } id ? Workbook.PivotCaches.FirstOrDefault(c => c.Identifier == id) : null);

    /// <summary>Takes away what the file has of the filter and its timelines; whatever it filters stays as it is.</summary>
    internal void Remove()
    {
        // On the data model timelines have a cache of their own.
        var cache = IsOnModel ? Workbook.PivotCaches.FirstOrDefault(c => c.Identifier == CacheId) : PivotCache;
        foreach (var timeline in Timelines)
            timeline.Take();
        SlicerParts.RemoveCache(Workbook, Part, Name);
        SlicerParts.Settle(cache);
    }
}
