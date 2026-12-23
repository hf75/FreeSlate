using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

// What only dialog sheets have, as Excel 16 shows it at 100 percent, the only zoom it has for them.
sealed partial class ControlPainter
{
    static readonly RgbColor TitleBar = Rgb(0xBFCDDB);

    bool InDialog => !device.Sheet.HasCells;

    /// <summary>
    /// A text on a dialog sheet, whose letters are fitted to pixels as in cells and stand two pixels from the edges; in the
    /// middle of the height, but in a button, whose edges are not as wide below, a pixel higher (measured with thirteen
    /// texts). The title of the dialog itself touches its upper line.
    /// </summary>
    void Typed(IReadOnlyList<Strings.RichTextRun> runs, double from, double shift)
    {
        var laid = runs.Select(r => new Laid(this, r, outlines: false)).ToList();
        var edge = control.Kind == ControlKind.EditBox ? 2 : 0;
        var (begin, end) = (Math.Floor(from) + Scaled(2 + edge), x1 - Scaled(2 + edge));
        var lines = TextLines.Break([.. laid.Select(l => new TextSpan(l.Text, l.Widths, 0))], (int)Math.Max(1, end - begin));
        var pitch = laid.Max(l => l.Ascent + l.Descent) + (edge > 0 ? 1 : 0);
        var high = lines.Count * pitch;
        var first = control.Kind == ControlKind.Dialog ? 0 : Scaled(2);
        var y = control.VerticalTextAlignment switch
        {
            VerticalAlignment.Center or VerticalAlignment.Distributed => top + (control.Kind == ControlKind.Button ? 0 : Scaled(1)) + Math.Floor(Math.Max(0, bottom - top - high) / 2),
            VerticalAlignment.Bottom => bottom - first - high,
            _ => top + Scaled(1) + first,
        } + shift;
        var drawn = new List<SceneItem>();
        foreach (var line in lines)
        {
            if (y >= bottom)
                break;
            var x = control.TextAlignment switch { HorizontalAlignment.Center or HorizontalAlignment.Distributed => Math.Floor((from + x1 - line.Width) / 2), HorizontalAlignment.Right => end - line.Width, _ => begin } + shift;
            foreach (var piece in line.Pieces)
                laid[piece.Run].Draw(piece.Start, piece.Length, x + piece.X, y + laid.Max(l => l.Ascent), drawn);
            y += pitch;
        }
        items.Add(new ClipItem((left + 1) * pt, (top + 1) * pt, (right - left - 1) * pt, (bottom - top - 1) * pt, drawn));
    }

    /// <summary>
    /// The dialog itself: a black line around it, a bar of 15 pixels with its title in it and a line below that, both of
    /// which end a pixel before the right one, and the face with a dot on each crossing of the sheet's grid, where that is shown.
    /// </summary>
    void Dialog()
    {
        var bar = top + 1 + Scaled(15);
        Rect(left, top, right - left + 1, bottom - top + 1, Face);
        Rect(left + 1, top + 1, right - left - 1, bar - top - 1, TitleBar);
        Rect(left + 1, bar, right - left - 1, 1, Black);
        Frame(left, top, right + 1, bottom + 1, Black);
        if (device.Sheet.View.GridLines && control.Kept.Corners() is var (from, _, _))
        {
            var (columns, rows) = (Lines(from.Column, from.ColumnOffset, left, right, device.ColumnWidth), Lines(from.Row, from.RowOffset, top, bottom, device.RowHeight).Where(y => y > bar));
            foreach (var y in rows)
            {
                foreach (var x in columns)
                    Rect(x, y, 1, 1, Black);
            }
        }
        Texts(x0);

        // The lines of the cells within the dialog, which itself begins on the line before its first cell.
        List<int> Lines(int cell, long offset, int first, int last, Func<int, int> size)
        {
            var lines = new List<int>();
            for (var at = first - Scaled(offset / 9525.0); at < last && lines.Count < 2000 && cell < Grid.Columns; at += size(cell++))
            {
                if (at > first)
                    lines.Add(at);
            }
            return lines;
        }
    }

    /// <summary>A field for a text: sunken as a list is, but for its inner line, which is black.</summary>
    void Edit()
    {
        Sunken(left, top, right, bottom, White, Black);
        Texts(x0);
    }
}
