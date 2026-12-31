using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Painting;

/// <summary>The boxes of notes over a pane's cells, those the sheet shows, and the one under the pointer (see SheetPainter.Note).</summary>
sealed partial class ScreenPainter
{
    /// <summary>The boxes that show over rows and columns of a pane, where, in the window's pixels, and the corner of its cell each points to.</summary>
    public static IEnumerable<(SheetNotes.Box Box, double Left, double Top, double Right, double Bottom, (double X, double Y) Corner)> NotesPlaced(ScreenDevice device, SheetFlow flow, Track rows, Track columns)
    {
        if (device.Sheet.Workbook.ObjectDisplay == ObjectDisplay.None || device.Boxes is not { } boxes || !boxes.Boxes.Exists(b => b.Shown))
            yield break;
        var (ys, xs) = (Array.ConvertAll(rows.At, y => (double)y), Array.ConvertAll(columns.At, x => (double)x));
        foreach (var box in boxes.Boxes)
        {
            var (lines, at) = box.Shown && rows.Lines.Length > 0 ? RowsFor(device, rows, ys, box.Cell.Row) : ([], []);
            // As the objects, they begin a pixel left of and above what their anchors say, on the lines before their cells; from right to left they stand a pixel right of where a mirror shows them (n-notes).
            if (box.Shown && Place(device, box, lines, at, columns.Lines, xs, 0) is var (left, top, right, bottom, corner))
                yield return (box, flow.X(left, right - left) - flow.Step, top - 1, flow.X(right, left - right) - flow.Step, bottom - 1, (flow.X(corner.X) - flow.Step, corner.Y - 1));
        }
    }

    /// <summary>How large the box of a cell's note is where it fits its text, in points of whole pixels; null for a cell without a note.</summary>
    public static (double Width, double Height)? FittedNote(Worksheet sheet, CellRef cell)
    {
        if (SheetNotes.Read(sheet, cell) is not { Boxes: [var box, ..] } notes)
            return null;
        var device = new ScreenDevice(sheet, 100, 96);
        var painter = new ScreenPainter(device, new SvgPaint(), new SheetWindowColors(), new SheetFlow(false, 0), [], [], 0, 0);
        var laid = painter.LayAll(box.Runs);
        var (wide, high) = painter.NoteSize(box, laid, painter.NotePadding(box, laid), painter.NoteLine(box.Look.Line != null ? box.Look.Weight : null), painter.NoteBlanks(notes), out _, out _);
        return (Math.Round(wide) * 0.75, Math.Round(high) * 0.75);
    }

    /// <summary>The boxes that show over a pane's cells.</summary>
    public static List<SceneItem> Notes(ScreenDevice device, SvgPaint paint, SheetFlow flow, Track rows, Track columns, out object? keeps)
    {
        var drawn = new List<SceneItem>();
        ScreenPainter? painter = null;
        foreach (var (box, left, top, right, bottom, corner) in NotesPlaced(device, flow, rows, columns))
            (painter ??= new ScreenPainter(device, paint, new SheetWindowColors(), flow, [], [], 0, 0)).Note(device.Boxes!, box, left, top, right, bottom, corner, drawn);
        keeps = drawn.Count > 0 ? device.Boxes!.Pictures : null;
        return drawn;
    }

    /// <summary>
    /// Where the box of a note under the pointer lies, over all panes: where its anchor puts it from its cell, or left of the
    /// cell where the window ends before it does (not measured); null where the window does not show the cell.
    /// </summary>
    public static (double Left, double Top, double Right, double Bottom, (double X, double Y) Corner)? PointedPlace(WindowLayout at, SheetNotes.Box box)
    {
        foreach (var rows in at.Rows)
        foreach (var columns in at.Columns)
        {
            var cell = at.Device.Sheet.MergedRange(box.Cell.Row, box.Cell.Column) ?? new RangeRef(box.Cell);
            if (columns.Span(cell.LastColumn, cell.LastColumn) is not var (from, to) || rows.Span(cell.Row, cell.Row) is not var (above, _))
                continue;
            var (lines, ys) = RowsFor(at.Device, rows, Array.ConvertAll(rows.At, y => (double)y), cell.Row);
            if (Place(at.Device, box, lines, ys, columns.Lines, Array.ConvertAll(columns.At, x => (double)x), 0) is not var (left, top, right, bottom, _))
                continue;
            if (right > at.Width && from - (right - left) - (left - to) >= at.CellsLeft)
                (left, right) = (from - (left - to) - (right - left), from - (left - to));
            if (bottom > at.Height)
                (top, bottom) = (Math.Max(at.CellsTop + 1, top - (bottom - at.Height)), at.Height);
            if (top < at.CellsTop + 1)
                (top, bottom) = (at.CellsTop + 1, bottom + at.CellsTop + 1 - top);
            var flow = at.Flow;
            return (flow.X(left, right - left) - flow.Step, top - 1, flow.X(right, left - right) - flow.Step, bottom - 1, (flow.X(to) - flow.Step, above - 1));
        }
        return null;
    }

    /// <summary>The box of the note under the pointer.</summary>
    public static List<SceneItem> Pointed(WindowLayout at, SvgPaint paint, SheetNotes.Box box, out object? keeps)
    {
        var drawn = new List<SceneItem>();
        if (PointedPlace(at, box) is var (left, top, right, bottom, corner))
            new ScreenPainter(at.Device, paint, new SheetWindowColors(), at.Flow, [], [], 0, 0).Note(at.Device.Boxes!, box, left, top, right, bottom, corner, drawn);
        keeps = drawn.Count > 0 ? at.Device.Boxes!.Pictures : null;
        return drawn;
    }

    /// <summary>
    /// A thin line fills the pixels behind the edges (0.75 points at 75, 100 and 130 percent alike); a wider one stands
    /// on both sides of them, as wide as the zoom makes it (4.5 points 4.5 pixels at 75 percent).
    /// </summary>
    protected override NoteFrame NoteLine(double? weight)
    {
        if (weight * device.Percent / 75 is not { } wide || wide < 1.5)
            return new NoteFrame(0, 1, 1, 0);
        return new NoteFrame(wide / 2, wide / 2, (int)Math.Ceiling(wide / 2 - 0.01), (int)Math.Floor(wide / 2 + 0.01));
    }

    /// <summary>A pixel above where a cell's stands, in every font and at every zoom (measured: a cell has the line below it too).</summary>
    protected override int NoteFirst(int inCell, int ascent) => inCell - 1;

    /// <summary>A turned text begins at the line itself (measured).</summary>
    protected override int NoteTurned(int padding) => 0;

    /// <summary>
    /// The blanks at the ends of lines count where a note of the sheet has letters that go from right to left (measured:
    /// those of n-notes' sheet Boxes break before a word that alone would fit, those of its other sheets after it).
    /// </summary>
    protected override bool NoteBlanks(SheetNotes notes) => notes.RightToLeft;

    /// <summary>The arrow points to the middle of the pixels right of its cell's last one, two below the line above the cell (measured at four zooms).</summary>
    protected override (double Across, double Down) NoteTip => (1, 2);

    protected override (double Long, double Wide, double Short) NoteHead => (5.5 * device.Percent / 100, 6.4 * device.Percent / 100, 3.5 * device.Percent / 100);

    protected override double NotePoints(double points) => Math.Round(points * device.Percent / 75);

    protected override double NoteShadow(double edge, double points) => Math.Floor(edge + 0.5 + points * device.Percent / 75);

    /// <summary>The line of an arrow, a pixel wide at every zoom.</summary>
    protected override void NoteArrow(double fromX, double fromY, double toX, double toY, RgbColor color, List<SceneItem> drawn) =>
        drawn.Add(new LineItem((fromX + 0.5) * Pt, (fromY + 0.5) * Pt, (toX + 0.5) * Pt, (toY + 0.5) * Pt, Pt, color));

    /// <summary>Fills the pixels whose middles lie in a triangle, as Windows does without smoothing.</summary>
    protected override void Triangle((double X, double Y) a, (double X, double Y) b, (double X, double Y) c, RgbColor color, List<SceneItem> drawn)
    {
        (double X, double Y)[] corners = [(a.X + 0.5, a.Y + 0.5), (b.X + 0.5, b.Y + 0.5), (c.X + 0.5, c.Y + 0.5)];
        for (var y = Math.Floor(corners.Min(p => p.Y)); y <= Math.Ceiling(corners.Max(p => p.Y)); y++)
        {
            var (from, to) = (double.PositiveInfinity, double.NegativeInfinity);
            for (var k = 0; k < 3; k++)
            {
                var (p, q) = (corners[k], corners[(k + 1) % 3]);
                if (Math.Min(p.Y, q.Y) > y + 0.5 || Math.Max(p.Y, q.Y) < y + 0.5 || p.Y == q.Y)
                    continue;
                var x = p.X + (y + 0.5 - p.Y) * (q.X - p.X) / (q.Y - p.Y);
                (from, to) = (Math.Min(from, x), Math.Max(to, x));
            }
            var (first, last) = (Math.Ceiling(from - 0.5), Math.Floor(to - 0.5));
            if (last >= first)
                drawn.Add(new RectItem(first * Pt, y * Pt, (last - first + 1) * Pt, Pt, color));
        }
    }
}
