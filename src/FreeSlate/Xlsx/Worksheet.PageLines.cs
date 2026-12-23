using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx;

/// <summary>What a line of the preview of the page breaks stands for.</summary>
public enum PageLineKind
{
    /// <summary>A page is full there; drawn in dashes.</summary>
    Automatic,
    /// <summary>A break set by hand.</summary>
    ByHand,
    /// <summary>The upper or left edge of what prints.</summary>
    FirstEdge,
    /// <summary>The lower or right edge of what prints.</summary>
    LastEdge,
}

/// <summary>A line of the preview of the page breaks, between two pages or around what prints.</summary>
/// <param name="Area">The cells that print it belongs to: the print area or one of its ranges, else all that prints.</param>
/// <param name="Rows">Whether it lies between rows; else it lies between columns.</param>
/// <param name="At">The row or the column that begins behind it, from 0.</param>
public readonly record struct PageLine(RangeRef Area, bool Rows, int At, PageLineKind Kind);

// The lines of the preview of the page breaks, and what dragging them does.
public sealed partial class Worksheet
{
    /// <summary>
    /// The lines Excel's preview of the page breaks shows: first those between pages, then the edges of what prints, of each
    /// range of the print area for itself.
    /// </summary>
    public IReadOnlyList<PageLine> PageLines => HasCells ? new PageBreaks(this).Lines : [];

    /// <summary>
    /// Moves a line of the page breaks before another row or column, as dragging it does in Excel's preview:
    /// <list type="bullet">
    /// <item>A break becomes one set by hand at its new place (measured: the automatic one before row 51 moved to row 41 is one
    /// by hand there, and the pages behind it are cut anew from it); moved to the edge of what prints or beyond it goes, one
    /// that comes by itself then comes again.</item>
    /// <item>Where the page before it gets more than the paper holds, the sheet's scale falls to the whole percentage at which
    /// that page fits. A sheet made to fit pages keeps the scale that gave it, and is no longer made to fit. (After Microsoft's
    /// description, not measured.)</item>
    /// <item>An edge makes the print area larger or smaller, which other ranges of it keep to.</item>
    /// </list>
    /// </summary>
    /// <param name="to">The row or column that is to begin behind the line, from 0.</param>
    /// <exception cref="InvalidOperationException">The sheet has no such line, or an edge would leave nothing to print.</exception>
    public void MovePageLine(PageLine line, int to)
    {
        var count = line.Rows ? Grid.Rows : Grid.Columns;
        if (to < 0 || to > count)
            throw new ArgumentOutOfRangeException(nameof(to), to, "The sheet has no such row or column.");
        var breaks = HasCells ? new PageBreaks(this) : null;
        if (breaks == null || !breaks.Lines.Contains(line))
            throw new InvalidOperationException("The sheet has no such line between its pages.");
        if (to == line.At)
            return;
        var area = line.Area;
        var (first, end) = line.Rows ? (area.Row, area.LastRow + 1) : (area.Column, area.LastColumn + 1);
        if (line.Kind is PageLineKind.FirstEdge or PageLineKind.LastEdge)
        {
            (first, end) = line.Kind == PageLineKind.FirstEdge ? (to, end) : (first, to);
            if (first >= end)
                throw new InvalidOperationException("Something of the sheet has to print: an edge cannot be moved over the one across from it.");
            var moved = line.Rows ? new RangeRef(first, area.Column, end - 1, area.LastColumn) : new RangeRef(area.Row, first, area.LastRow, end - 1);
            SetPrintArea(string.Join(",", breaks.Areas.Select(a => a == area ? moved : a)));
            return;
        }
        // What begins the page before the line, as the other lines cut it.
        var begin = breaks.Lines.Where(l => l != line && l.Area == area && l.Rows == line.Rows && l.Kind != PageLineKind.LastEdge && l.At < to).Select(l => l.At).DefaultIfEmpty(first).Max();
        var setup = PageSetup;
        var scale = breaks.Scale;
        if (to > first && to < end)
            scale = Math.Min(scale, new SheetPrint(this).ScaleFor(line.Rows, begin, to - 1));
        if (setup.Fit != null || scale != setup.Scale)
            PageSetup = setup with { Fit = null, Scale = scale };
        if (line.Kind == PageLineKind.ByHand)
            Set(line.At, false);
        if (to > first && to < end)
            Set(to, true);

        void Set(int at, bool add) => Break(line.Rows ? "rowBreaks" : "colBreaks", at, count, line.Rows ? Grid.Columns - 1 : Grid.Rows - 1, add);
    }
}
