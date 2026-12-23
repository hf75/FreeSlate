using System.Xml.Linq;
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

    /// <summary>The slicer's name, unique among the workbook's: that of its object on the sheet too.</summary>
    public string Name => SlicerMarkup.Text(Element, "name") ?? "";

    /// <summary>The name of the filter it shows.</summary>
    internal string CacheName => SlicerMarkup.Text(Element, "cache") ?? "";

    /// <summary>The filter the slicer shows and sets.</summary>
    /// <exception cref="InvalidOperationException">The file has none of the name the slicer gives.</exception>
    public SlicerCache Cache => CacheOrNull ?? throw new InvalidOperationException($"The slicer {Name} has no filter.");

    internal SlicerCache? CacheOrNull => CacheName is var name ? Sheet.Workbook.SlicerCaches.FirstOrDefault(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)) : null;

    /// <summary>The text above the items; empty for none.</summary>
    public string Caption => SlicerMarkup.Text(Element, "caption") ?? "";

    /// <summary>Whether the header is shown: the caption, the button for several items and the one that clears the filter.</summary>
    public bool ShowHeader => PivotMarkup.Flag(Element, "showCaption", true);

    /// <summary>In how many columns the items stand.</summary>
    public int Columns => Math.Clamp(PivotMarkup.Int(Element, "columnCount") ?? 1, 1, MostColumns);

    internal const int MostColumns = 20000;

    /// <summary>The height of an item in points.</summary>
    public double RowHeight => Math.Clamp(PivotMarkup.Double(Element, "rowHeight") ?? 241300, 0, 1e8) / 12700;

    /// <summary>The name of the slicer's style; null for the one the workbook has for new slicers.</summary>
    public string? StyleName => SlicerMarkup.Text(Element, "style");

    /// <summary>Whether the slicer can be moved and changed in its size with the mouse.</summary>
    public bool LockedPosition => PivotMarkup.Flag(Element, "lockedPosition", false);

    /// <summary>How many items are scrolled out of sight before the first one shown.</summary>
    public int FirstItem => Math.Max(0, PivotMarkup.Int(Element, "startItem") ?? 0);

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

    public override string ToString() => $"Slicer {Name} {Sheet.Name}";
}
