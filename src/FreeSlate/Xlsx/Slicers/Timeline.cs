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

    /// <summary>The attributes in the order Excel writes them.</summary>
    internal static readonly string[] Order =
        ["name", "uid", "cache", "caption", "showHeader", "showSelectionLabel", "showTimeLevel", "showHorizontalScrollbar", "level", "selectionLevel", "scrollPosition", "style"];

    void Change(string name, string? value)
    {
        Changeable();
        Set(name, value);
    }

    void Set(string name, string? value) => entry.Change(e => SlicerParts.Set(e, Order, name, value));

    /// <summary>Refuses to change a timeline that is locked on a protected sheet.</summary>
    internal void Changeable() => Slicer.Changeable(Sheet, DrawingOrNull);

    /// <summary>Whether it is locked on a protected sheet, so that its tiles do not answer in a window.</summary>
    internal bool IsHeld => Slicer.IsHeldOn(Sheet, DrawingOrNull);

    /// <summary>The timeline's name, unique among the workbook's: that of its object on the sheet too.</summary>
    /// <exception cref="InvalidOperationException">Another timeline or slicer has the name.</exception>
    public string Name
    {
        get => SlicerMarkup.Text(Element, "name") ?? "";
        set
        {
            if (!Slicer.Renames(Sheet.Workbook, Name, value))
                return;
            var drawing = DrawingOrNull;
            Change("name", PivotMarkup.Encode(value));
            drawing?.Rename(value);
        }
    }

    /// <summary>The name of the filter it shows.</summary>
    internal string CacheName => SlicerMarkup.Text(Element, "cache") ?? "";

    /// <summary>The filter it shows has another name.</summary>
    internal void Follow(string cache) => Set("cache", PivotMarkup.Encode(cache));

    /// <summary>The timeline is a copy of another: it gets a name and a number of its own, and the filter it shows.</summary>
    internal void Become(string name, string cache)
    {
        var drawing = DrawingOrNull;
        entry.Change(e => SlicerParts.Become(e, name, cache));
        drawing?.Rename(name);
        drawing?.Renumber();
    }

    /// <summary>The filter the timeline shows and sets.</summary>
    /// <exception cref="InvalidOperationException">The file has none of the name the timeline gives.</exception>
    public TimelineCache Cache => CacheOrNull ?? throw new InvalidOperationException($"The timeline {Name} has no filter.");

    internal TimelineCache? CacheOrNull => CacheName is var name ? Sheet.Workbook.TimelineCaches.FirstOrDefault(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)) : null;

    /// <summary>The text in the header; where it is empty the header shows the name of the filter's column.</summary>
    public string Caption
    {
        get => SlicerMarkup.Text(Element, "caption") ?? "";
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            // Excel writes an empty one too, unlike that of a slicer.
            Change("caption", PivotMarkup.Encode(value));
        }
    }

    /// <summary>Whether the header is shown: the caption and the button that clears the filter.</summary>
    public bool ShowHeader
    {
        get => PivotMarkup.Flag(Element, "showHeader", true);
        set => Show("showHeader", value);
    }

    /// <summary>Whether the period chosen is named above the tiles.</summary>
    public bool ShowSelectionLabel
    {
        get => PivotMarkup.Flag(Element, "showSelectionLabel", true);
        set => Show("showSelectionLabel", value);
    }

    /// <summary>Whether the level is named above the tiles, with the button that changes it.</summary>
    public bool ShowTimeLevel
    {
        get => PivotMarkup.Flag(Element, "showTimeLevel", true);
        set => Show("showTimeLevel", value);
    }

    /// <summary>Whether there is a scroll bar below the tiles.</summary>
    public bool ShowScrollBar
    {
        get => PivotMarkup.Flag(Element, "showHorizontalScrollbar", true);
        set => Show("showHorizontalScrollbar", value);
    }

    /// <summary>
    /// Shows a part or hides it. The timeline is as much higher or lower then as the part is, as in Excel (measured: a new
    /// one of 144 pixels has 117 without its header, 124 without its scroll bar, 143 without the period's name, 144
    /// without the level's, and 70 without all four).
    /// </summary>
    void Show(string name, bool value)
    {
        if (value == PivotMarkup.Flag(Element, name, true))
            return;
        var before = PartsHeight;
        Change(name, value ? null : "0");
        if (DrawingOrNull is { } drawing)
            drawing.Height = Math.Max(0, drawing.Height + PartsHeight - before);
    }

    /// <summary>The height of the parts that can be hidden, in points.</summary>
    double PartsHeight => ((ShowHeader ? SlicerFormats.Header(Sheet.Workbook.Styles, this) : 0) + (ShowSelectionLabel ? 27 : ShowTimeLevel ? 26 : 0) + (ShowScrollBar ? 20 : 0)) * 0.75;

    static TimelineLevel LevelOf(int? level) => (TimelineLevel)Math.Clamp(level ?? 2, 0, 3);

    /// <summary>What the tiles stand for.</summary>
    public TimelineLevel Level
    {
        get => LevelOf(PivotMarkup.Int(Element, "level"));
        set
        {
            if (value is < TimelineLevel.Years or > TimelineLevel.Days)
                throw new ArgumentOutOfRangeException(nameof(value), value, "A tile stands for a year, a quarter, a month or a day.");
            if (value == Level)
                return;
            Change("level", PivotMarkup.Text((int)value));
            Reveal();
        }
    }

    /// <summary>What the tiles stood for when the period was chosen.</summary>
    internal TimelineLevel SelectionLevel => LevelOf(PivotMarkup.Int(Element, "selectionLevel"));

    /// <summary>A period of tiles of a level was chosen, or the filter cleared.</summary>
    internal void Selected(TimelineLevel level)
    {
        if (level != SelectionLevel)
            Set("selectionLevel", PivotMarkup.Text((int)level));
    }

    /// <summary>The first day in sight; null where the timeline was not scrolled.</summary>
    public DateTime? ScrollPosition
    {
        get => SlicerMarkup.Day((string?)Element.Attribute("scrollPosition"));
        set => Change("scrollPosition", value is { } day ? SlicerMarkup.Text(day.Date) : null);
    }

    /// <summary>
    /// Scrolls to the period chosen where nothing of it is in sight: its middle comes to the middle, no further than the
    /// first and the last day (measured: May 2024 in a timeline from 2023 to 2025 that shows 238 days begins on 18 January
    /// 2024, on 11 May 2024 where it shows 11 days; the first quarter in part in sight stays where it is). Without a period
    /// all stays as it is, also where another level leaves room behind the last day. A new timeline ends with that day as one
    /// of months does, also where the period chosen already gives it another level.
    /// Excel does so for a new timeline and another level only when it draws them.
    /// </summary>
    /// <param name="chosen">Whether another period was chosen: then no room is left behind the last day (measured: the years of a timeline that was scrolled as one of months begin with the first).</param>
    internal void Reveal(bool chosen = false)
    {
        if (CacheOrNull is not { } cache || DrawingOrNull is not { } drawing)
            return;
        var (first, final) = cache.Bounds;
        var days = (final - first).Days + 1;
        // In whole pixels: a box from 26.7 to 376.7 is 351 of them wide, one from 400 to 750 is 350.
        var (left, right) = (Math.Round(drawing.Left / 0.75, 3), Math.Round((drawing.Left + drawing.Width) / 0.75, 3));
        double Sight(TimelineLevel level) => TimelineLayout.DaysIn(Math.Ceiling(right) - Math.Floor(left), level);
        // The first day that shows the last one, with a day more where all of them fit exactly (370 of 1096 days begin with the 728th).
        double Latest(TimelineLevel level) => Math.Clamp(Math.Floor(Math.Round(days - Sight(level), 6)) + 1, 0, days - 1);
        var at = ScrollPosition is { } now ? (now - first).Days : Latest(TimelineLevel.Months);
        if (cache.Period is var (from, last) && last >= first && from <= final)
        {
            var (start, end, sight) = ((from - first).Days, (last - first).Days + 1, Sight(Level));
            if (chosen)
                at = Math.Min(at, Latest(Level));
            if (start >= at + sight || end <= at)
                at = Math.Clamp(start + (end - start) / 2 - Math.Floor(sight / 2), 0, Latest(Level));
        }
        if (first.AddDays(at) is var day && day != ScrollPosition)
            Scroll(day);
    }

    /// <summary>The first day in sight is another: what a window shows is written without asking whether the sheet is protected.</summary>
    internal void Scroll(DateTime day) => Set("scrollPosition", SlicerMarkup.Text(day.Date));

    /// <summary>The name of the timeline's style, one of Excel's or the workbook's own; null for the one the workbook has for new timelines.</summary>
    /// <exception cref="ArgumentException">There is no style of the name for timelines.</exception>
    public string? StyleName
    {
        get => SlicerMarkup.Text(Element, "style");
        set
        {
            if (value != null && Sheet.Workbook.Styles.TimelineStyle(value) == null)
                throw new ArgumentException($"The workbook has no timeline style {value}.", nameof(value));
            Change("style", value == null || string.Equals(value, Sheet.Workbook.Styles.DefaultTimelineStyle, StringComparison.OrdinalIgnoreCase) ? null : PivotMarkup.Encode(value));
        }
    }

    /// <summary>The styles of the workbook changed: the timeline names another one, whether its sheet is protected or not.</summary>
    internal void Restyle(string? name) => entry.Change(e => SlicerParts.Set(e, Order, "style", name));

    /// <summary>The timeline as an object on its sheet: its place, its size, what becomes of it when cells move.</summary>
    /// <exception cref="InvalidOperationException">The sheet's drawing has no object for it.</exception>
    public SheetDrawing Drawing => DrawingOrNull ?? throw new InvalidOperationException($"The timeline {Name} has no place on the sheet.");

    internal SheetDrawing? DrawingOrNull => Name is var name ? Sheet.Drawings.FirstOrDefault(d => string.Equals(d.TimelineName, name, StringComparison.OrdinalIgnoreCase)) : null;

    /// <summary>
    /// Takes the timeline off its sheet. The last one of a filter takes the filter with it: the pivot tables keep their
    /// filter as long as they show the field (<see cref="TimelineCache.Delete"/>).
    /// </summary>
    public void Delete()
    {
        Changeable();
        if (CacheOrNull is { } cache && cache.Timelines.Count == 1)
            cache.Delete();
        else
            Take();
    }

    /// <summary>Takes away what the file has of the timeline: its object and its entry in the sheet's part.</summary>
    internal void Take()
    {
        DrawingOrNull?.Take();
        SlicerParts.RemoveEntry(Sheet, entry.Part, entry.Element);
    }

    public override string ToString() => $"Timeline {Name} {Sheet.Name}";
}
