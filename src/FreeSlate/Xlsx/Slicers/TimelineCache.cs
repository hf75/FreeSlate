using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// The filter timelines show and set: a period of a field of dates of pivot tables that summarize the same cache. Several
/// timelines may show one filter. It is a view of its part of the file.
/// </summary>
public sealed partial class TimelineCache
{
    internal TimelineCache(Workbook workbook, string part) => (Workbook, Part) = (workbook, part);

    public Workbook Workbook { get; }

    internal string Part { get; }

    internal XElement Root => SlicerMarkup.Read(Workbook, Part, "timelineCacheDefinition") ?? throw new InvalidOperationException("The filter is no longer part of the workbook.");

    /// <summary>The filter's name, one of the names of the workbook too: NativeTimeline_Date.</summary>
    public string Name => SlicerMarkup.Text(Root, "name") ?? "";

    /// <summary>The name of the field of dates it filters.</summary>
    public string SourceName => SlicerMarkup.Text(Root, "sourceName") ?? "";

    /// <summary>The pivot tables whose field it filters, all at once.</summary>
    public IReadOnlyList<PivotTable> PivotTables => SlicerCache.Linked(Workbook, Root);

    XElement? State => Root.Child("state");

    /// <summary>What the filter asks, as files name it: dateBetween, dateEqual, thisYear; "unknown" where it filters nothing or what a timeline cannot show.</summary>
    internal string FilterType => (string?)State?.Attribute("filterType") ?? "unknown";

    (DateTime Start, DateTime End)? Range(string name) =>
        State.Child(name) is { } range && SlicerMarkup.Day((string?)range.Attribute("startDate")) is { } start && SlicerMarkup.Day((string?)range.Attribute("endDate")) is { } end ? (start, end) : null;

    /// <summary>The first day of the period the filter lets through; null where it filters nothing.</summary>
    public DateTime? Start => Range("selection")?.Start;

    /// <summary>The last day of the period the filter lets through; null where it filters nothing.</summary>
    public DateTime? End => Range("selection")?.End;

    /// <summary>The days a timeline reaches over: from the first of January of the first year with a date to the end of the last year.</summary>
    public (DateTime First, DateTime Last) Bounds => Range("bounds") is { } range ? (range.Start, range.End > range.Start ? range.End.AddDays(-1) : range.End) : (new DateTime(1900, 1, 1), new DateTime(1900, 12, 31));

    /// <summary>The timelines that show the filter, sheet by sheet.</summary>
    public IReadOnlyList<Timeline> Timelines => [.. Workbook.Sheets.SelectMany(s => s.Timelines).Where(t => string.Equals(t.CacheName, Name, StringComparison.OrdinalIgnoreCase))];

    public override string ToString() => $"TimelineCache {Name}";
}
