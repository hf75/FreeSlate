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
    /// <exception cref="ArgumentException">No name can be written like that.</exception>
    /// <exception cref="InvalidOperationException">The workbook has a filter or a name of that name already.</exception>
    public string Name
    {
        get => SlicerMarkup.Text(Root, "name") ?? "";
        set
        {
            var before = Name;
            SlicerParts.CheckName(Workbook, value, before);
            if (value == before)
                return;
            var timelines = Timelines;
            Root.SetAttributeValue("name", PivotMarkup.Encode(value));
            Workbook.Parts.Write(Part, Root.Document!);
            foreach (var timeline in timelines)
                timeline.Follow(value);
            SlicerParts.Renamed(Workbook, before, value);
        }
    }

    /// <summary>The name of the field of dates it filters.</summary>
    public string SourceName => SlicerMarkup.Text(Root, "sourceName") ?? "";

    /// <summary>The pivot tables whose field it filters, all at once.</summary>
    public IReadOnlyList<PivotTable> PivotTables => SlicerCache.Linked(Workbook, Root);

    XElement? State => Root.Child("state");

    /// <summary>Whether the filter is one of dates of the workbook's data model.</summary>
    internal bool IsOnModel => Workbook.HasModel && PivotCache is { IsOnModel: true };

    /// <summary>The column of the model whose dates it filters; null where the model has it no more, and for other filters.</summary>
    internal ModelEntry? Entry => IsOnModel && ModelFields.Of(Workbook)[SourceName] is { IsMeasure: false } entry ? entry : null;

    /// <summary>What the filter lets through as a set, which its name stands for in cube functions (measured by what ConvertToFormulas writes).</summary>
    internal string AsSet => Period is not var (first, last) ? $"{{{SourceName}.[All]}}"
        : $"Filter({{{SourceName}.Levels(1).Members}}, ({SourceName}.CurrentMember.MemberValue>=CDate(\"{Iso(first)}\") AND {SourceName}.CurrentMember.MemberValue<CDate(\"{Iso(last.AddDays(1))}\")))";

    static string Iso(DateTime day) => day.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>The place of its field among those of a pivot table's cache; -1 where the cache has none.</summary>
    int FieldOf(PivotTable table) => SlicerSync.IndexOf(table.Cache.Fields, Entry is { } entry ? entry.Field(1) : SourceName);

    /// <summary>The number of the pivot cache, as the file gives it.</summary>
    internal uint? CacheId => State is { } state ? PivotMarkup.UInt(state, "pivotCacheId") : null;

    /// <summary>What the filter asks, as files name it: dateBetween, dateEqual, thisYear; "unknown" where it filters nothing or what a timeline cannot show.</summary>
    internal string FilterType => (string?)State?.Attribute("filterType") ?? "unknown";

    (DateTime Start, DateTime End)? Range(string name) =>
        State.Child(name) is { } range && SlicerMarkup.Day((string?)range.Attribute("startDate")) is { } start && SlicerMarkup.Day((string?)range.Attribute("endDate")) is { } end ? (start, end) : null;

    /// <summary>
    /// Whether the filter lets not all dates through. Only what a filter of dates in the report says counts: items hidden
    /// there one by one do not show in timelines.
    /// </summary>
    public bool IsFiltered => FilterType != "unknown";

    /// <summary>
    /// The first and the last day the filter lets through; null where it filters nothing, or asks for something else than a
    /// period ("before 1 May"). Files name the day after the last one for the periods that go with the calendar (this month).
    /// </summary>
    internal (DateTime First, DateTime Last)? Period =>
        !IsFiltered || Range("selection") is not { } range ? null : (range.Start, FilterType is "dateBetween" or "dateEqual" || range.End <= range.Start ? range.End : range.End.AddDays(-1));

    /// <summary>The first day of the period the filter lets through; null where it filters nothing.</summary>
    public DateTime? Start => Period?.First;

    /// <summary>The last day of the period the filter lets through; null where it filters nothing.</summary>
    public DateTime? End => Period?.Last;

    /// <summary>What a timeline writes of the period, which was chosen in steps of a level, or of a filter that is none.</summary>
    internal string PeriodName(TimelineWords words, TimelineLevel level) =>
        !IsFiltered ? words.All : Period is var (first, last) ? words.Period(first, last, level) : words.Other(FilterType, Asked) ?? words.All;

    /// <summary>The days a filter of the report that is no period asks for: those of its criteria.</summary>
    List<DateTime> Asked
    {
        get
        {
            var days = new List<DateTime>();
            foreach (var criterion in State.Child("timelinePivotFilter").Child("autoFilter").Children("filterColumn").SelectMany(c => c.Child("customFilters").Children("customFilter")))
            {
                if (PivotMarkup.Double(criterion, "val") is { } serial && DateSerial.ToDateTime(serial, Workbook.Date1904) is { } day)
                    days.Add(day);
            }
            return days;
        }
    }

    /// <summary>The days a timeline reaches over: from the first of January of the first year with a date to the end of the last year.</summary>
    public (DateTime First, DateTime Last) Bounds => Range("bounds") is { } range ? (range.Start, range.End > range.Start ? range.End.AddDays(-1) : range.End) : (new DateTime(1900, 1, 1), new DateTime(1900, 12, 31));

    /// <summary>The timelines that show the filter, sheet by sheet.</summary>
    public IReadOnlyList<Timeline> Timelines => [.. Workbook.Sheets.SelectMany(s => s.Timelines).Where(t => string.Equals(t.CacheName, Name, StringComparison.OrdinalIgnoreCase))];

    public override string ToString() => $"TimelineCache {Name}";
}
