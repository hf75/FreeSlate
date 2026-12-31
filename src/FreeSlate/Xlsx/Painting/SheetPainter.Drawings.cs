using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The sheet's drawings on a page: pictures, shapes, text boxes and charts over the cells, each where its anchor puts
/// it. Measured with tests/corpus/xlsx/print/d-objects and d-extent:
/// <list type="bullet">
/// <item>The drawings lie 4 pixels left of and above the cells: their columns and rows begin at the margins, where the
/// cells begin 4 pixels further in.</item>
/// <item>An offset into a cell is as much of the printed cell as of the cell on the screen; an object anchored by one
/// cell keeps its own size on paper, scaled with the sheet.</item>
/// <item>The page cuts them 4 pixels beyond its last column and row, at the margins before its first.</item>
/// <item>Objects in print titles print on every page with them (d-layout's L4); a hidden column or row takes no room
/// under an object (L5).</item>
/// <item>On a sheet from right to left they stand at the turned places as they are, not mirrored.</item>
/// </list>
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>What keeps the pictures of the page's drawings (see SheetDrawings.Pictures), or null.</summary>
    protected object? keeps;

    /// <summary>How far right of and below a line between cells what is drawn over the cells begins.</summary>
    protected virtual int Shift => -4;

    /// <summary>The same for drawings: on paper those of another program's file begin where the lines do (measured with LibreOffice 26.8).</summary>
    protected int DrawingShift => Exact(device) ? 0 : Shift;

    /// <summary>Whether what lies over the cells keeps to the lengths the file says: on paper in a file of another program.</summary>
    static bool Exact(SheetDevice device) => device.OnPaper && device.Sheet.Workbook.Said != null;

    /// <summary>How far right of its turned place a drawing stands on a sheet from right to left.</summary>
    protected virtual double DrawingsAside => 0;

    protected virtual void Drawings()
    {
        if (rows.Length == 0 || columns.Length == 0 || device.Drawings is not { } drawings)
            return;
        // In files of other programs what reaches over the page's cells ends with them (measured with LibreOffice 26.8).
        var over = Exact(device) ? 0 : 4;
        var (pageLeft, pageTop, pageRight, pageBottom) = (xs[0] - over, ys[0] - over, xs[^1] + over, ys[^1] + over);
        var any = false;
        double At(double left, double right) => flow.X(left, right - left) + DrawingsAside;
        foreach (var anchor in drawings.Anchors)
        {
            var (left, top, right, bottom) = Place(device, anchor, rows, ys, columns, xs, DrawingShift);
            if (double.IsNaN(left + top + right + bottom) || anchor.Covers(left, top, right, bottom) is var covers && (covers.Right < pageLeft || covers.Left > pageRight || covers.Bottom < pageTop || covers.Top > pageBottom))
                continue;
            var (said, off) = Said(anchor);
            if (said != null)
                (left, top, right, bottom) = (left + SheetDrawings.Size(off.Left, device), top + SheetDrawings.Size(off.Top, device), right + SheetDrawings.Size(off.Right, device), bottom + SheetDrawings.Size(off.Bottom, device));
            right = Math.Max(left, right);
            // A line to sign on, which stands in the VML alone, is not moved aside (o-turned).
            var aside = flow.FromRight && anchor.Kept is { Kind: KeptKind.Picture } ? 1 : DrawingsAside;
            var (x, width) = (Turned(device, flow, anchor, rows, ys, columns, xs, DrawingShift, left, right) + aside, right - left);
            List<SceneItem> drawn = [];
            if (said != null)
                drawn = Scaled(drawings, said, x * Pt, top * Pt, width * Pt, Math.Max(0, bottom - top) * Pt);
            else if (anchor.Kept is { Kind: KeptKind.Control } control)
            {
                drawn = ControlPainter.OnPaper(device, new SheetControl(device.Sheet, control.Id), x, top, x + width, bottom);
                // In black and white controls are gray, their fills too (o-controls given that option).
                if (device.BlackAndWhite)
                    SceneColors.Change(drawn, SceneColors.Gray);
            }
            else if (!Turned(anchor, left, top, right, bottom, drawn))
                drawn = Scaled(drawings, anchor, x * Pt, top * Pt, width * Pt, Math.Max(0, bottom - top) * Pt);
            if (drawn.Count == 0)
                continue;
            items.Add(new ClipItem(At(pageLeft, pageRight) * Pt, pageTop * Pt, (pageRight - pageLeft) * Pt, (pageBottom - pageTop) * Pt, drawn));
            Met(items.Count - 1, anchor, x, top, width, Math.Max(0, bottom - top));
            any = true;
        }
        // Only now all of them have been taken.
        if (any)
            Keep(drawings.Pictures);
    }

    /// <summary>Takes note of what has been drawn for an object since, and of its place.</summary>
    protected virtual void Met(int from, SheetDrawings.Anchor anchor, double x, double y, double width, double height)
    {
    }

    /// <summary>
    /// A control that prints as the program shows it that wrote the file, as long as it is what the file says, and by how much its
    /// edges lie beside those of its place; null for any other object.
    /// </summary>
    (SheetDrawings.Anchor? Shown, (long Left, long Top, long Right, long Bottom) Off) Said(SheetDrawings.Anchor anchor) =>
        device.OnPaper && anchor.Kept is { Kind: KeptKind.Control or KeptKind.ActiveX } control && device.Sheet.Workbook.Said is { } said
        && said.Controls.TryGetValue((device.Sheet, control.Id), out var look) && look.State == control.State
            ? (anchor with { Shape = look.Shape, Kept = null, Look = null, Source = null }, look.Off) : (null, default);

    /// <summary>An object at a rectangle in points: on a page printed smaller or larger as at its own size, all of it scaled, its letters and lines too (c-scaledobjects).</summary>
    protected List<SceneItem> Scaled(SheetDrawings drawings, SheetDrawings.Anchor anchor, double x, double y, double width, double height)
    {
        if (!device.OnPaper)
            return drawings.Render(anchor, paint, x, y, width, height);
        var scale = device.Percent / 100.0;
        var (left, top) = scale == 1 ? (0, 0) : (x, y);
        // The bits of patterns are 0.75 pt large at any scale and lie as if the paper began as far before its corner as the
        // cells begin behind it, in charts of the newer kinds from its corner on (c-chartpatterns).
        var bits = new PatternGrid(-left / 0.75 / scale, -top / 0.75 / scale, 1 / scale, 1 / scale);
        (paint.NewerPatterns, paint.Patterns) = (bits, bits.From((xs[0] - 4) * Pt / 0.75 / scale, (ys[0] - 4) * Pt / 0.75 / scale));
        try
        {
            if (scale == 1)
                return drawings.Render(anchor, paint, x, y, width, height);
            var drawn = drawings.Render(anchor, paint, 0, 0, width / scale, height / scale);
            return drawn.Count == 0 ? drawn : [new TransformItem(Matrix.Translate(x / 0.75, y / 0.75).Then(Matrix.Scale(scale, scale)), drawn)];
        }
        finally
        {
            (paint.NewerPatterns, paint.Patterns) = (null, null);
        }
    }

    /// <summary>
    /// Where an object begins that is laid out between two places: on a sheet from right to left it is turned round with the
    /// columns, but for what lies in a group, which keeps its place in that.
    /// </summary>
    protected static double Turned(SheetDevice device, SheetFlow flow, SheetDrawings.Anchor anchor, int[] rows, double[] ys, int[] columns, double[] xs, int shift, double left, double right)
    {
        if (!flow.FromRight || anchor.Group is not { } group)
            return flow.X(left, right - left);
        var (from, _, to, _) = Place(device, group, rows, ys, columns, xs, shift);
        return double.IsNaN(from + to) ? flow.X(left, right - left) : flow.X(from, to - from) + left - from;
    }

    /// <summary>Whether what is drawn is a slicer or a timeline over the cells: its lines stand where they are turned to.</summary>
    protected bool overCells;

    /// <summary>Draws a slicer or a timeline, which are turned round with the columns, at the place objects have beside the cells (l-slicers turned round).</summary>
    bool Turned(SheetDrawings.Anchor anchor, double left, double top, double right, double bottom, List<SceneItem> drawn)
    {
        var cells = flow;
        (flow, overCells) = (cells with { Width = cells.Width + DrawingsAside }, true);
        var panel = Panel(anchor, left, top, right, bottom, drawn);
        (flow, overCells) = (cells, false);
        return panel;
    }

    /// <summary>Where an object lies among lines of rows and columns, in the device's pixels; NaN for an edge between print titles and a page's own cells.</summary>
    protected static (double Left, double Top, double Right, double Bottom) Place(SheetDevice device, SheetDrawings.Anchor anchor, int[] rows, double[] ys, int[] columns, double[] xs, int shift)
    {
        // What goes with no cell stands on paper as far from the sheet's corner as it says, however wide the columns print (c-circles).
        if (device.OnPaper && anchor.At is var (across, down))
        {
            var (x, y) = (LineAt(0, false, columns, xs, device.ColumnWidth) + shift + SheetDrawings.Size(across, device), LineAt(0, false, rows, ys, device.RowHeight) + shift + SheetDrawings.Size(down, device));
            return (x, y, x + SheetDrawings.Size(anchor.Width, device), y + SheetDrawings.Size(anchor.Height, device));
        }
        double Into(long offset, int printed, double screen) => Exact(device) ? Math.Min(printed, SheetDrawings.Size(offset, device)) : SheetDrawings.Offset(offset, printed, screen);
        var left = LineAt(anchor.Column, false, columns, xs, device.ColumnWidth) + shift + Into(anchor.ColumnOffset, device.ColumnWidth(anchor.Column), device.ScreenWidth(anchor.Column));
        var top = LineAt(anchor.Row, false, rows, ys, device.RowHeight) + shift + Into(anchor.RowOffset, device.RowHeight(anchor.Row), device.ScreenHeight(anchor.Row));
        if (anchor.Sized)
            return (left, top, left + SheetDrawings.Size(anchor.Width, device), top + SheetDrawings.Size(anchor.Height, device));
        return (left, top,
            LineAt(anchor.ToColumn, anchor.ToColumnOffset == 0, columns, xs, device.ColumnWidth)
            + shift + Into(anchor.ToColumnOffset, device.ColumnWidth(anchor.ToColumn), device.ScreenWidth(anchor.ToColumn)),
            LineAt(anchor.ToRow, anchor.ToRowOffset == 0, rows, ys, device.RowHeight)
            + shift + Into(anchor.ToRowOffset, device.RowHeight(anchor.ToRow), device.ScreenHeight(anchor.ToRow)));
    }

    /// <summary>
    /// Where a sheet column or row begins on the page (lines are the page's, at their places), also for those before and
    /// after the page's and for hidden ones among them; NaN for one between print titles and the page's own, unless an
    /// object ends where it begins (ending) and that is where the titles end.
    /// </summary>
    protected static double LineAt(int line, bool ending, int[] lines, double[] at, Func<int, int> size)
    {
        var i = Array.BinarySearch(lines, line);
        if (i >= 0)
            return at[i];
        i = ~i;
        if (i == 0)
        {
            var edge = at[0];
            for (var k = line; k < lines[0]; k++)
                edge -= size(k);
            return edge;
        }
        if (i == lines.Length)
        {
            var edge = at[^1];
            for (var k = lines[^1] + 1; k < line; k++)
                edge += size(k);
            return edge;
        }
        var hidden = true;
        for (var k = line; k < lines[i] && hidden; k++)
            hidden = size(k) == 0;
        if (hidden)
            return at[i];
        for (var k = lines[i - 1] + 1; k < line && ending; k++)
            ending = size(k) == 0;
        return ending ? at[i] : double.NaN;
    }
}
