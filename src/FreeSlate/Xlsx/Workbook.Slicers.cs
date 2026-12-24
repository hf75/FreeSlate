using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate;

// Slicers and timelines: the filters of the workbook, and the slicers on its sheets that show them.
public sealed partial class Workbook
{
    readonly Dictionary<string, SlicerCache> slicerCaches = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, TimelineCache> timelineCaches = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The filters slicers show, in the order the workbook lists them: those of pivot tables, then those of tables.</summary>
    public IReadOnlyList<SlicerCache> SlicerCaches => Listed("slicerCache", "slicerCacheDefinition", slicerCaches, name => new SlicerCache(this, name));

    /// <summary>The filters timelines show, in the order the workbook lists them.</summary>
    public IReadOnlyList<TimelineCache> TimelineCaches => Listed("timelineCache", "timelineCacheDefinition", timelineCaches, name => new TimelineCache(this, name));

    /// <summary>The slicer of a name on any sheet (letters in either case); null where there is none.</summary>
    public Slicer? Slicer(string name) => sheets.SelectMany(s => s.Slicers).FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>The timeline of a name on any sheet (letters in either case); null where there is none.</summary>
    public Timeline? Timeline(string name) => sheets.SelectMany(s => s.Timelines).FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// The filter slicers have of a column of a table, made where the workbook has none yet; a slicer shows it once it is
    /// put on a sheet (<see cref="Worksheet.AddSlicer(SlicerCache, double, double, double?, double?, string?, string?)"/>).
    /// </summary>
    /// <param name="table">The table.</param>
    /// <param name="column">The column's name.</param>
    /// <param name="name">The name of a new filter among the names of the workbook; null for "Slicer_" and the column's.</param>
    /// <exception cref="ArgumentException">The table has no such column, or no name can be like the one given.</exception>
    /// <exception cref="InvalidOperationException">The workbook has the name already.</exception>
    public SlicerCache AddSlicerCache(Table table, string column, string? name = null)
    {
        ArgumentNullException.ThrowIfNull(table);
        ArgumentNullException.ThrowIfNull(column);
        return SlicerMaker.Filter(table, column, name);
    }

    /// <summary>Makes the filter of a field of a pivot table that slicers show.</summary>
    /// <param name="table">The pivot table.</param>
    /// <param name="field">The field by its name or its caption.</param>
    /// <param name="name">The filter's name among the names of the workbook; null for "Slicer_" and the field's.</param>
    /// <exception cref="ArgumentException">The table has no such field, or no name can be like the one given.</exception>
    /// <exception cref="InvalidOperationException">The table has a filter of the field for slicers already, its sheet is protected, or the workbook has the name.</exception>
    public SlicerCache AddSlicerCache(PivotTable table, string field, string? name = null)
    {
        ArgumentNullException.ThrowIfNull(table);
        ArgumentNullException.ThrowIfNull(field);
        return SlicerMaker.Filter(table, field, name);
    }

    /// <summary>Makes a filter of a field of dates of a pivot table that timelines show.</summary>
    /// <param name="table">The pivot table.</param>
    /// <param name="field">The field by its name or its caption.</param>
    /// <param name="name">The filter's name among the names of the workbook; null for "NativeTimeline_" and the field's.</param>
    /// <exception cref="ArgumentException">The table has no such field, or no name can be like the one given.</exception>
    /// <exception cref="InvalidOperationException">The field holds other values than dates, the table's sheet is protected, or the workbook has the name.</exception>
    public TimelineCache AddTimelineCache(PivotTable table, string field, string? name = null)
    {
        ArgumentNullException.ThrowIfNull(table);
        ArgumentNullException.ThrowIfNull(field);
        return SlicerMaker.Timeline(table, field, name);
    }

    /// <summary>What the workbook names by relationships of a kind: in the order its extensions list them, then the others. A part that cannot be read is left out.</summary>
    IReadOnlyList<T> Listed<T>(string kind, string root, Dictionary<string, T> known, Func<string, T> make)
    {
        var related = Package.Relationships(part).Where(r => r.Is(kind) && !r.External).ToList();
        if (related.Count == 0)
            return [];
        var order = new List<string>();
        foreach (var entry in markup.Root!.Child("extLst")?.Descendants().Where(e => e.Name.LocalName == kind || e.Name.LocalName == kind + "Ref") ?? [])
        {
            if (RelationshipId(entry) is { } id)
                order.Add(id);
        }
        var list = new List<T>();
        foreach (var relationship in related.OrderBy(r => order.IndexOf(r.Id) is >= 0 and var at ? at : int.MaxValue))
        {
            if (SlicerMarkup.Read(this, relationship.Target, root) == null)
                continue;
            if (!known.TryGetValue(relationship.Target, out var made))
                known[relationship.Target] = made = make(relationship.Target);
            if (!list.Contains(made))
                list.Add(made);
        }
        return list;
    }

    /// <summary>Changes the extensions of the workbook, which stand at the end of its part; one left empty goes.</summary>
    internal void ChangeExtensions(Action<XElement> change)
    {
        var root = markup.Root!;
        var extensions = root.Child("extLst");
        if (extensions == null)
            root.Add(extensions = new XElement(root.Name.Namespace + "extLst"));
        change(extensions);
        if (!extensions.HasElements)
            extensions.Remove();
        Package.Replace(part, WorkbookPart());
    }

    /// <summary>Forgets a filter whose part was taken away.</summary>
    internal void ForgetFilter(string gone)
    {
        slicerCaches.Remove(gone);
        timelineCaches.Remove(gone);
        Parts.Renewed();
    }

    /// <summary>The entry of a pivot cache no pivot table summarizes, but slicers show, among the workbook's extensions; null where it is none.</summary>
    XElement? KeptCacheEntry(string relationshipId) =>
        markup.Root!.Child("extLst").Children("ext").Where(e => (string?)e.Attribute("uri") is { } uri && (uri.Equals(SlicerMarkup.KeptCaches, StringComparison.OrdinalIgnoreCase) || uri.Equals(SlicerMarkup.KeptTimelineCaches, StringComparison.OrdinalIgnoreCase) || IsOfCharts(uri)))
            .SelectMany(e => e.Descendants()).FirstOrDefault(e => e.Name.LocalName == "pivotCache" && RelationshipId(e) == relationshipId);

    /// <summary>
    /// Lists a pivot cache where it belongs: among the others as long as a pivot table summarizes it, among the workbook's
    /// extensions where only slicers show it (measured: with the last report cleared off its sheet the cache goes there with
    /// its number), or only a table behind a chart that stands on no sheet, which has a list of its own.
    /// </summary>
    internal void ListPivotCache(PivotCache cache)
    {
        if (Package.Relationships(part).FirstOrDefault(r => !r.External && string.Equals(r.Target, cache.Part, StringComparison.OrdinalIgnoreCase)) is not { } relationship)
            return;
        var (used, kept) = (cache.PivotTables.Any(t => t.OnSheet), KeptCacheEntry(relationship.Id));
        var (charts, listed) = (!used && cache.PivotTables.Count > 0, IsOfCharts((string?)kept?.Ancestors().FirstOrDefault(e => e.Name.LocalName == "ext")?.Attribute("uri")));
        if (used == (kept == null) && charts == listed || PivotCacheEntry(relationship.Id) is not { } entry)
            return;
        var number = (string?)entry.Attribute("cacheId") ?? "0";
        if (charts)
        {
            RemovePivotCacheEntry(relationship.Id);
            ChangeExtensions(e => SlicerParts.ListChartCache(e, relationship.Id, number));
        }
        else if (used)
        {
            SlicerParts.Unlist(kept!.Ancestors().First(e => e.Name.LocalName == "extLst"), relationship.Id);
            AddPivotCacheEntry(relationship.Id, number);
        }
        else
        {
            RemovePivotCacheEntry(relationship.Id);
            ChangeExtensions(e => SlicerParts.KeepCache(e, relationship.Id, number, cache.IsTimelineData));
        }
    }

    static bool IsOfCharts(string? uri) => string.Equals(uri, SlicerMarkup.ChartCaches, StringComparison.OrdinalIgnoreCase);

    /// <summary>The number files name a sheet by (sheetId), which stays the same when it is moved or renamed.</summary>
    internal int IdOf(Worksheet sheet)
    {
        SheetsChanging();
        // A sheet that is new gets its number where the list of sheets is written.
        if (!sheetEntries!.ContainsKey(sheet))
            WriteSheets();
        return sheetEntries.TryGetValue(sheet, out var entry) && int.TryParse((string?)entry.Attribute("sheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) ? id : 0;
    }

    /// <summary>The sheet of a number files name it by; null where there is none.</summary>
    internal Worksheet? SheetOf(int id) => sheets.Find(s => IdOf(s) == id);
}
