using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx;

/// <summary>The boxes of notes in a sheet's window: those the sheet shows (<see cref="Worksheet.ShowNote"/>), and that of the cell under the pointer.</summary>
public sealed partial class SheetWindow
{
    /// <summary>
    /// The cell whose hidden note shows, as that of the cell under the pointer does in Excel: its box lies beside the cell,
    /// over everything else. Null for none; a cell without a note or with one that shows anyway changes nothing.
    /// <code>
    /// var hit = window.HitTest(x, y);
    /// window.PointedNote = hit.Part == WindowPart.Cell ? hit.Cell : null;
    /// </code>
    /// </summary>
    public CellRef? PointedNote { get; set; }

    /// <summary>
    /// Where the box of a cell's note shows in the window, for one that shows: the lines its frame is drawn on. Null for a
    /// cell whose note does not show, or not in this part of the sheet.
    /// </summary>
    public WindowRect? NoteBounds(CellRef cell)
    {
        var at = Current;
        if (Pointed(at) is { } pointed && Same(pointed.Cell, cell))
            return ScreenPainter.PointedPlace(at, pointed) is var (x0, y0, x1, y1, _) ? new WindowRect(x0, y0, x1 - x0 + 1, y1 - y0 + 1) : null;
        WindowRect? found = null;
        foreach (var rows in at.Rows)
        foreach (var columns in at.Columns)
        foreach (var (box, left, top, right, bottom, _) in ScreenPainter.NotesPlaced(at.Device, at.Flow, rows, columns))
        {
            if (Same(box.Cell, cell) && right >= 0 && left < width && bottom >= 0 && top < height)
                found = new WindowRect(left, top, right - left + 1, bottom - top + 1);
        }
        return found;
    }

    bool Same(CellRef one, CellRef other) => one == other || Sheet.MergedRange(one.Row, one.Column) is { } range && range.Contains(other.Row, other.Column);

    /// <summary>The hidden note under the pointer, its box beside its cell; null for none.</summary>
    SheetNotes.Box? Pointed(WindowLayout at) =>
        PointedNote is { } cell && at.Device.Boxes?.Boxes.Find(b => !b.Shown && Same(b.Cell, cell)) is { } box ? SheetNotes.Pointed(Sheet, box) : null;

    /// <summary>The cell whose note's box lies over the others at a place, given as it is drawn; null for none.</summary>
    CellRef? NoteAt(WindowLayout at, double x, double y)
    {
        if (at.Device.Boxes == null)
            return null;
        if (Pointed(at) is { } pointed && ScreenPainter.PointedPlace(at, pointed) is var (x0, y0, x1, y1, _) && x >= x0 && x < x1 + 1 && y >= y0 && y < y1 + 1)
            return pointed.Cell;
        if (Pane(at, x, y) is not var (rows, columns))
            return null;
        CellRef? found = null;
        foreach (var (box, left, top, right, bottom, _) in ScreenPainter.NotesPlaced(at.Device, at.Flow, rows, columns))
        {
            if (x >= left && x < right + 1 && y >= top && y < bottom + 1)
                found = box.Cell;
        }
        return found;
    }
}
