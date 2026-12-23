using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Slicers;

/// <summary>
/// A slicer on a sheet: a box with a button for each item of a table's column or of a field of pivot tables, which filters
/// them (<see cref="Cache"/>). It is a view of its part of the file; its place is that of an object on the sheet
/// (<see cref="Drawing"/>).
/// </summary>
public sealed partial class Slicer
{
    readonly SlicerEntry entry;

    internal Slicer(Worksheet sheet, string part, XElement element) => (Sheet, entry) = (sheet, new SlicerEntry(sheet, part, "slicers", element));

    public Worksheet Sheet { get; }

    internal XElement Element => entry.Element;

    /// <summary>The attributes in the order Excel writes them.</summary>
    internal static readonly string[] Order = ["name", "uid", "cache", "caption", "startItem", "columnCount", "showCaption", "level", "style", "lockedPosition", "rowHeight"];

    void Change(string name, string? value)
    {
        Changeable();
        entry.Change(e => SlicerParts.Set(e, Order, name, value));
    }

    /// <summary>Refuses to change a slicer that is locked on a protected sheet, or one of a shared workbook.</summary>
    internal void Changeable() => Changeable(Sheet, DrawingOrNull);

    internal static void Changeable(Worksheet sheet, SheetDrawing? drawing)
    {
        RangeEditor.Ready(sheet);
        Refusals.Unshared(sheet.Workbook);
        if (IsHeldOn(sheet, drawing))
            throw new InvalidOperationException(Refusals.Protected);
    }

    /// <summary>Whether it is locked on a protected sheet: it cannot be changed then, and its buttons do not answer in a window (measured).</summary>
    internal bool IsHeld => IsHeldOn(Sheet, DrawingOrNull);

    internal static bool IsHeldOn(Worksheet sheet, SheetDrawing? drawing) =>
        drawing is not { Locked: false } && Refusals.Protection(sheet) is { } protection && SheetSections.Flag(protection, "objects", false);

    /// <summary>Whether a slicer gets another name; refused where another one of the workbook has it.</summary>
    internal static bool Renames(Workbook book, string name, string value)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(value);
        if (!string.Equals(value, name, StringComparison.OrdinalIgnoreCase) && SlicerParts.NameTaken(book, value))
            throw new InvalidOperationException($"Another slicer or timeline is called {value} already.");
        return value != name;
    }

    /// <summary>The slicer's name, unique among the workbook's: that of its object on the sheet too.</summary>
    /// <exception cref="InvalidOperationException">Another slicer or timeline has the name.</exception>
    public string Name
    {
        get => SlicerMarkup.Text(Element, "name") ?? "";
        set
        {
            if (!Renames(Sheet.Workbook, Name, value))
                return;
            var drawing = DrawingOrNull;
            Change("name", PivotMarkup.Encode(value));
            drawing?.Rename(value);
        }
    }

    /// <summary>The name of the filter it shows.</summary>
    internal string CacheName => SlicerMarkup.Text(Element, "cache") ?? "";

    /// <summary>The filter it shows has another name.</summary>
    internal void Follow(string cache) => entry.Change(e => e.SetAttributeValue("cache", PivotMarkup.Encode(cache)));

    /// <summary>The slicer is a copy of another: it gets a name and a number of its own, and the filter it shows.</summary>
    internal void Become(string name, string cache)
    {
        var drawing = DrawingOrNull;
        entry.Change(e => SlicerParts.Become(e, name, cache));
        drawing?.Rename(name);
        drawing?.Renumber();
    }

    /// <summary>The column it shows has another name: a caption that was the old one follows.</summary>
    internal void Follow(string before, string now)
    {
        if (Caption == before)
            entry.Change(e => SlicerParts.Set(e, Order, "caption", PivotMarkup.Encode(now)));
    }

    /// <summary>The filter the slicer shows and sets.</summary>
    /// <exception cref="InvalidOperationException">The file has none of the name the slicer gives.</exception>
    public SlicerCache Cache => CacheOrNull ?? throw new InvalidOperationException($"The slicer {Name} has no filter.");

    internal SlicerCache? CacheOrNull => CacheName is var name ? Sheet.Workbook.SlicerCaches.FirstOrDefault(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)) : null;

    /// <summary>The text above the items; empty for none. It follows the name of a table's column as long as it is the same.</summary>
    public string Caption
    {
        get => SlicerMarkup.Text(Element, "caption") ?? "";
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Change("caption", value.Length == 0 ? null : PivotMarkup.Encode(value));
        }
    }

    /// <summary>Whether the header is shown: the caption, the button for several items and the one that clears the filter.</summary>
    public bool ShowHeader
    {
        get => PivotMarkup.Flag(Element, "showCaption", true);
        set => Change("showCaption", value ? null : "0");
    }

    /// <summary>In how many columns the items stand, 1 to 20,000.</summary>
    public int Columns
    {
        get => Math.Clamp(PivotMarkup.Int(Element, "columnCount") ?? 1, 1, MostColumns);
        set
        {
            if (value is < 1 or > MostColumns)
                throw new ArgumentOutOfRangeException(nameof(value), value, "A slicer has 1 to 20,000 columns.");
            Change("columnCount", value == 1 ? null : PivotMarkup.Text(value));
        }
    }

    internal const int MostColumns = 20000;

    /// <summary>The height of an item in points.</summary>
    public double RowHeight
    {
        get => Math.Clamp(PivotMarkup.Double(Element, "rowHeight") ?? 241300, 0, 1e8) / 12700;
        set
        {
            if (!(value >= 0 && value <= 409.5))
                throw new ArgumentOutOfRangeException(nameof(value), value, "The height of a button is given in points, up to 409.5.");
            Change("rowHeight", PivotMarkup.Text((int)Math.Round(value * 12700)));
        }
    }

    // The room beside the items and between them, in points: 9 pixels at either side, 3 between columns, 22 for a scroll bar.
    const double Aside = 13.5, Between = 2.25, Bar = 16.5;

    /// <summary>
    /// The width of an item in points, which follows from the slicer's own width, its columns and whether it has a scroll
    /// bar; another one makes the slicer wider or narrower.
    /// </summary>
    public double ColumnWidth
    {
        get => (Drawing.Width - Beside) / Columns;
        set
        {
            if (!(value >= 0 && value < 1e6))
                throw new ArgumentOutOfRangeException(nameof(value), value, "The width of a button is given in points.");
            Drawing.Width = value * Columns + Beside;
        }
    }

    double Beside
    {
        get
        {
            var (columns, drawing) = (Columns, Drawing);
            // Rows in whole pixels with 3 between them, in the room the header and the margins leave.
            var rows = (Items.Count + columns - 1) / columns;
            var room = drawing.Height / 0.75 - 9 - (ShowHeader ? SlicerFormats.Header(Sheet.Workbook.Styles, this) + 5 : 9);
            return Aside + (columns - 1) * Between + (rows * Math.Round(RowHeight / 0.75 + 3) - 3 > room ? Bar : 0);
        }
    }

    /// <summary>The name of the slicer's style, one of Excel's or the workbook's own; null for the one the workbook has for new slicers.</summary>
    /// <exception cref="ArgumentException">There is no style of the name for slicers.</exception>
    public string? StyleName
    {
        get => SlicerMarkup.Text(Element, "style");
        set
        {
            if (value != null && Sheet.Workbook.Styles.SlicerStyle(value) == null)
                throw new ArgumentException($"The workbook has no slicer style {value}.", nameof(value));
            // The style new slicers get is not named: a file of Excel's has none then either.
            Change("style", value == null || string.Equals(value, Sheet.Workbook.Styles.DefaultSlicerStyle, StringComparison.OrdinalIgnoreCase) ? null : PivotMarkup.Encode(value));
        }
    }

    /// <summary>The styles of the workbook changed: the slicer names another one, whether its sheet is protected or not.</summary>
    internal void Restyle(string? name) => entry.Change(e => SlicerParts.Set(e, Order, "style", name));

    /// <summary>Whether the slicer cannot be moved and changed in its size with the mouse.</summary>
    public bool LockedPosition
    {
        get => PivotMarkup.Flag(Element, "lockedPosition", false);
        set
        {
            var drawing = DrawingOrNull;
            Change("lockedPosition", value ? "1" : null);
            drawing?.Fix(value);
        }
    }

    /// <summary>How many items are scrolled out of sight before the first one shown.</summary>
    public int FirstItem
    {
        get => Math.Max(0, PivotMarkup.Int(Element, "startItem") ?? 0);
        set
        {
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            Change("startItem", value == 0 ? null : PivotMarkup.Text(value));
        }
    }

    /// <summary>The level of an OLAP hierarchy the slicer shows, from 0; 0 for all others.</summary>
    public int Level => Math.Max(0, PivotMarkup.Int(Element, "level") ?? 0);

    /// <summary>
    /// The items the slicer shows, in their order: those of its filter, of an OLAP source those of its level, without the
    /// ones that are not to be shown (<see cref="SlicerCrossFilter.Hidden"/>, <see cref="SlicerCache.ShowsLostItems"/>).
    /// </summary>
    public IReadOnlyList<SlicerItem> Items => CacheOrNull is { } cache ? cache.ShownOf(Level) : [];

    /// <summary>The slicer as an object on its sheet: its place, its size, what becomes of it when cells move.</summary>
    /// <exception cref="InvalidOperationException">The sheet's drawing has no object for it.</exception>
    public SheetDrawing Drawing => DrawingOrNull ?? throw new InvalidOperationException($"The slicer {Name} has no place on the sheet.");

    internal SheetDrawing? DrawingOrNull => Name is var name ? Sheet.Drawings.FirstOrDefault(d => string.Equals(d.SlicerName, name, StringComparison.OrdinalIgnoreCase)) : null;

    /// <summary>
    /// Takes the slicer off its sheet. The last one of a filter takes the filter with it: a table keeps what it filters by,
    /// a pivot table as long as it shows the field (<see cref="SlicerCache.Delete"/>).
    /// </summary>
    public void Delete()
    {
        Changeable();
        if (CacheOrNull is { } cache && cache.Slicers.Count == 1)
            cache.Delete();
        else
            Take();
    }

    /// <summary>Takes away what the file has of the slicer: its object and its entry in the sheet's part.</summary>
    internal void Take()
    {
        DrawingOrNull?.Take();
        SlicerParts.RemoveEntry(Sheet, entry.Part, entry.Element);
    }

    public override string ToString() => $"Slicer {Name} {Sheet.Name}";
}
