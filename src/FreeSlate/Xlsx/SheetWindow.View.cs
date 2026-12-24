using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx;

/// <summary>What the window shows of its sheet as the workbook keeps it: each of a workbook's windows has a view of every sheet, with panes and a selection of its own.</summary>
public sealed partial class SheetWindow
{
    int window;

    /// <summary>
    /// Which of the workbook's windows this one is, by its place in <see cref="FreeSlate.Workbook.Windows"/>: 0 for the first, whose view of the sheet is
    /// <see cref="Worksheet.View"/>. Closing one moves those behind it up; a window that stays is given its new place then, and keeps its zoom and where it is scrolled to.
    /// </summary>
    public int Window
    {
        get => window;
        set
        {
            Sheet.CheckWindow(value);
            (window, layout) = (value, null);
        }
    }

    /// <summary>
    /// How the window shows the sheet: with gridlines, headings, formulas or zeros, as cells or as pages. Setting it changes the sheet's view in this window
    /// (<see cref="Worksheet.ViewIn"/>) and nothing in the others: <c>window.View = window.View with { GridLines = false }</c>. The window takes over the zoom and the first cell where they are
    /// others than the view had; its own <see cref="Zoom"/> and scrolling do not change the view until <see cref="Keep"/> is called.
    /// </summary>
    public SheetView View
    {
        get => Sheet.ViewIn(window);
        set
        {
            var had = View;
            Sheet.ChangeView(window, value);
            var now = View;
            if (now.Zoom != had.Zoom || now.ZoomToFit != had.ZoomToFit)
                (zoom, zoomToFit, layout) = (Math.Clamp(now.Zoom, 10, 400), Sheet.Kind == SheetKind.Chart && now.ZoomToFit, null);
            if (now.TopLeft != had.TopLeft || now.Mode != had.Mode)
                Scrolled(Sheet.ScrolledIn(window));
        }
    }

    /// <summary>Begins with the zoom and the place a view has.</summary>
    void Follow(SheetView view)
    {
        (zoom, zoomToFit) = (Math.Clamp(view.Zoom, 10, 400), Sheet.Kind == SheetKind.Chart && view.ZoomToFit);
        Scrolled(Sheet.ScrolledIn(window));
    }

    void Scrolled(CellRef corner)
    {
        (firstRow, firstColumn, offsetX, offsetY, layout) = (corner.Row, corner.Column, 0, 0, null);
        (pagesX, pagesY, toCell) = (0, 0, corner != default ? corner : null);
    }

    /// <summary>
    /// Gives the sheet's view in this window the zoom the window has now and the cell it is scrolled to: what Excel saves of its windows. As scrolling is none, this is no change of
    /// the workbook (<see cref="FreeSlate.Workbook.Saved"/>), and nothing its <see cref="FreeSlate.Workbook.History"/> takes back.
    /// </summary>
    public void Keep()
    {
        if (Sheet.Kind != SheetKind.Chart)
            _ = Current;
        Sheet.Workbook.Quietly(() =>
        {
            var view = View;
            if (Sheet.Kind == SheetKind.Chart)
            {
                Sheet.ChangeView(window, view with { Zoom = zoom, ZoomToFit = zoomToFit });
                return;
            }
            if (view.Zoom != zoom)
                Sheet.ChangeView(window, view with { Zoom = zoom });
            Sheet.ScrollIn(window, new CellRef(firstRow, firstColumn));
        });
    }

    // ---------------------------------------------------------------- panes and what is selected

    /// <summary>The ranges selected in the window.</summary>
    public IReadOnlyList<RangeRef> Selection => Sheet.SelectionIn(window);

    /// <summary>The cell of the window that takes what is typed: one of the cells selected.</summary>
    public CellRef ActiveCell => Sheet.ActiveCellIn(window);

    /// <summary>Selects ranges in the window; the active cell is one of theirs, the first where none is given. The other windows keep what is selected in them.</summary>
    public void Select(IReadOnlyList<RangeRef> ranges, CellRef? active = null)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        Sheet.SelectIn(window, ranges, active ?? (ranges.Count > 0 ? ranges[0].First : default));
    }

    /// <summary>Freezes the first rows and columns in the window, as <see cref="Worksheet.FreezePanes"/> does in the first one; 0 and 0 let all of them move again.</summary>
    public void FreezePanes(int rows, int columns)
    {
        Sheet.FreezeIn(window, rows, columns);
        Scrolled(Sheet.ScrolledIn(window));
    }

    /// <summary>Splits the window into panes that are scrolled each on its own, as <see cref="Worksheet.SplitPanes"/> does the first one; 0 and 0 make it one again.</summary>
    public void SplitPanes(int rows, int columns)
    {
        Sheet.SplitIn(window, rows, columns);
        Scrolled(Sheet.ScrolledIn(window));
    }
}
