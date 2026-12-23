using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>What a tile of a timeline stands for.</summary>
public enum TimelineLevel
{
    Years,
    Quarters,
    Months,
    Days,
}

/// <summary>
/// A timeline on a sheet: a band of tiles for years, quarters, months or days, on which a period is chosen that filters
/// pivot tables (<see cref="Cache"/>). It is a view of its part of the file; its place is that of an object on the
/// sheet (<see cref="Drawing"/>).
/// </summary>
public sealed partial class Timeline
{
    readonly SlicerEntry entry;

    internal Timeline(Worksheet sheet, string part, XElement element) => (Sheet, entry) = (sheet, new SlicerEntry(sheet, part, "timelines", element));

    public Worksheet Sheet { get; }

    internal XElement Element => entry.Element;

    /// <summary>The timeline's name, unique among the workbook's: that of its object on the sheet too.</summary>
    public string Name => SlicerMarkup.Text(Element, "name") ?? "";

    /// <summary>The name of the filter it shows.</summary>
    internal string CacheName => SlicerMarkup.Text(Element, "cache") ?? "";

    /// <summary>The filter the timeline shows and sets.</summary>
    /// <exception cref="InvalidOperationException">The file has none of the name the timeline gives.</exception>
    public TimelineCache Cache => CacheOrNull ?? throw new InvalidOperationException($"The timeline {Name} has no filter.");

    internal TimelineCache? CacheOrNull => CacheName is var name ? Sheet.Workbook.TimelineCaches.FirstOrDefault(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)) : null;

    /// <summary>The text in the header; empty for none.</summary>
    public string Caption => SlicerMarkup.Text(Element, "caption") ?? "";

    /// <summary>Whether the header is shown: the caption and the button that clears the filter.</summary>
    public bool ShowHeader => PivotMarkup.Flag(Element, "showHeader", true);

    /// <summary>Whether the period chosen is named above the tiles.</summary>
    public bool ShowSelectionLabel => PivotMarkup.Flag(Element, "showSelectionLabel", true);

    /// <summary>Whether the level is named above the tiles, with the button that changes it.</summary>
    public bool ShowTimeLevel => PivotMarkup.Flag(Element, "showTimeLevel", true);

    /// <summary>Whether there is a scroll bar below the tiles.</summary>
    public bool ShowScrollBar => PivotMarkup.Flag(Element, "showHorizontalScrollbar", true);

    static TimelineLevel LevelOf(int? level) => (TimelineLevel)Math.Clamp(level ?? 2, 0, 3);

    /// <summary>What the tiles stand for.</summary>
    public TimelineLevel Level => LevelOf(PivotMarkup.Int(Element, "level"));

    /// <summary>What the tiles stood for when the period was chosen.</summary>
    internal TimelineLevel SelectionLevel => LevelOf(PivotMarkup.Int(Element, "selectionLevel"));

    /// <summary>The first day in sight; null where the timeline was not scrolled.</summary>
    public DateTime? ScrollPosition => SlicerMarkup.Day((string?)Element.Attribute("scrollPosition"));

    /// <summary>The name of the timeline's style; null for the one the workbook has for new timelines.</summary>
    public string? StyleName => SlicerMarkup.Text(Element, "style");

    /// <summary>The timeline as an object on its sheet: its place, its size, what becomes of it when cells move.</summary>
    /// <exception cref="InvalidOperationException">The sheet's drawing has no object for it.</exception>
    public SheetDrawing Drawing => DrawingOrNull ?? throw new InvalidOperationException($"The timeline {Name} has no place on the sheet.");

    internal SheetDrawing? DrawingOrNull => Name is var name ? Sheet.Drawings.FirstOrDefault(d => string.Equals(d.TimelineName, name, StringComparison.OrdinalIgnoreCase)) : null;

    public override string ToString() => $"Timeline {Name} {Sheet.Name}";
}
