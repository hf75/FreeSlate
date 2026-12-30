using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Auditing;

namespace FreeSlate.Xlsx.Painting;

// The arrows between formulas and what they read, and the circles around cells that break their rules. Places, widths and colors are those Excel gives the shapes these are
// as long as they show; how the sign of another sheet and the heads look is decided.
sealed partial class WindowPainter
{
    /// <summary>How many rows or columns out of sight are added up one by one; what lies beyond is taken to be as large as the sheet's lines are.</summary>
    const int Measured = 2_000;

    /// <summary>What lies on the cells of a pane.</summary>
    void Traces(Track rows, Track columns)
    {
        if (device.Sheet.Marks is not { } marks || rows.Lines.Length == 0 || columns.Lines.Length == 0)
            return;
        // The arrows from errors lie over the others (measured by the order of the shapes).
        foreach (var arrow in marks.Arrows.OrderBy(a => a.IsError))
            Trace(arrow, rows, columns);
        foreach (var range in marks.Circles)
            Circle(range, rows, columns);
    }

    /// <summary>The first and the last place at which rows stand: their own, but for those a named view sorts.</summary>
    static (int First, int Last) PlacesOf(Track rows, int first, int last) => rows.Order?.Span(first, last) ?? (first, last);

    /// <summary>Where a column or the row at a place begins, in or out of sight, in the pixels of the window.</summary>
    double Edge(Track track, int line, bool vertical)
    {
        int Size(int i) => vertical ? device.RowHeight(track.Order?.Row(i) ?? i) : device.ColumnWidth(i);
        var (first, last) = (track.Places[0], track.Places[^1]);
        if (line >= first && line <= last)
            return track.At[track.Index(line)];
        var (from, to) = line < first ? (line, first) : (last + 1, line);
        double sum = 0;
        for (var i = 0; i < Math.Min(to - from, Measured); i++)
            sum += Size(line < first ? to - 1 - i : from + i);
        if (to - from > Measured)
            sum *= (to - from) / (double)Measured;
        return line < first ? track.At[0] - sum : track.At[^1] + sum;
    }

    /// <summary>Where arrows of a cell begin and end: a quarter of its width from its left edge, in the middle of its height (measured with columns 14 to 214 points wide; a merged cell counts by its first).</summary>
    (double X, double Y) Knot(CellRef cell, Track rows, Track columns)
    {
        var (left, top) = (Edge(columns, cell.Column, false), Edge(rows, PlacesOf(rows, cell.Row, cell.Row).First, true));
        return (left + Math.Floor(device.ColumnWidth(cell.Column) / 4.0), top + device.RowHeight(cell.Row) / 2.0);
    }

    void Trace(SheetMarks.Arrow arrow, Track rows, Track columns)
    {
        if (arrow.Direction != TraceDirection.Cells)
        {
            Abroad(arrow, rows, columns);
            return;
        }
        var color = Rgb(arrow.IsError ? 0xFF0000u : 0x0000FFu);
        var single = arrow.From.IsSingleCell;
        if (!single)
        {
            var (upper, lower) = PlacesOf(rows, arrow.From.Row, arrow.From.LastRow);
            var (left, top) = (Edge(columns, arrow.From.Column, false), Edge(rows, upper, true));
            var (right, bottom) = (Edge(columns, arrow.From.LastColumn + 1, false), Edge(rows, lower + 1, true));
            Path(MarkOutline.Box(left, top, right, bottom), null, Rgb(0x0000FF), Thick);
        }
        var (from, to) = (Knot(arrow.From.First, rows, columns), Knot(arrow.To, rows, columns));
        Path(MarkOutline.Line(from, to), null, color, single ? Thin : Thick);
        Dot(from, color);
        Head(from, to, color);
    }

    /// <summary>The widths of the lines in points: of an arrow from one cell, and of one from a range, its frame and a circle.</summary>
    const double Thin = 0.75, Thick = 1.35;

    /// <summary>How many pixels of the window one of the sheet at 100 % is.</summary>
    double Zoom => device.Percent / 100;

    /// <summary>
    /// An arrow from or to other sheets, black and dashed: its far end lies where the column before the cell begins and the row above it, in the first two columns and the
    /// first three rows where the next ones end (measured).
    /// </summary>
    void Abroad(SheetMarks.Arrow arrow, Track rows, Track columns)
    {
        var cell = arrow.To;
        var knot = Knot(cell, rows, columns);
        var row = PlacesOf(rows, cell.Row, cell.Row).First;
        var far = (X: Edge(columns, cell.Column < 2 ? cell.Column + 2 : cell.Column - 1, false), Y: Edge(rows, row < 3 ? row + 2 : row - 1, true));
        var (from, to) = arrow.Direction == TraceDirection.FromOtherSheets ? (far, knot) : (knot, far);
        var black = Rgb(0x000000);
        if (MarkPath.Distance(from, to) <= 0)
            return;
        Path(MarkOutline.Dashes(from, to, 6 * Zoom, 3 * Zoom), null, black, Thin);
        Dot(from, black);
        Head(from, to, black);
        // The sign: a small sheet with its lines, above the far end and on the side away from the cell (measured by the pictures on paper).
        var size = Math.Round(16 * Zoom);
        var (left, top) = (Math.Round(far.X < knot.X ? far.X - size : far.X), Math.Round(far.Y - size));
        Path(MarkOutline.Box(left, top, left + size, top + size), Rgb(0xFFFFFF), black, Thin);
        Path(MarkOutline.Box(left, top, left + size, top + Math.Round(size / 4)), black, null, 0);
        Path(MarkOutline.Rules(left, top, size, size), null, black, Thin / 2);
    }

    MarkPath MarkOutline => new(At);

    void Path(string data, RgbColor? fill, RgbColor? stroke, double width) => items.Add(new PathsItem([new PathItem(data, fill, stroke, width * Zoom * 96 * pt / 72)]));

    /// <summary>The round point an arrow begins with.</summary>
    void Dot((double X, double Y) place, RgbColor color) => Path(MarkOutline.Dot(place, 2 * Zoom), color, null, 0);

    /// <summary>The tip an arrow ends with, twice as long as it is wide.</summary>
    void Head((double X, double Y) from, (double X, double Y) to, RgbColor color) => Path(MarkOutline.Head(from, to, 8 * Zoom, 2.5 * Zoom), color, null, 0);

    /// <summary>
    /// A red ellipse five pixels wider than the cell on both sides and two higher, cut at the sheet's edges; that of merged cells is as wide as they are and as high as their
    /// first row (all measured).
    /// </summary>
    void Circle(RangeRef cells, Track rows, Track columns)
    {
        var row = PlacesOf(rows, cells.Row, cells.Row).First;
        var (left, top) = (Edge(columns, cells.Column, false), Edge(rows, row, true));
        var (right, bottom) = (Edge(columns, cells.LastColumn + 1, false), Edge(rows, row + 1, true));
        if (right <= left || bottom <= top || right < columns.Start - 8 || left > columns.End + 8 || bottom < rows.Start - 8 || top > rows.End + 8)
            return;
        var (wide, high) = (5 * Zoom, 2 * Zoom);
        Path(MarkOutline.Oval(cells.Column == 0 ? left : left - wide, row == 0 ? top : top - high, right + wide, bottom + high), null, Rgb(0xFF0000), Thick);
    }
}
