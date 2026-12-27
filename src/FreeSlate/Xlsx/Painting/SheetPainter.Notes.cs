using System.Globalization;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The boxes of notes over the cells: a rectangle or another shape with its shadow, the arrow from it to its cell, and its
/// text. Measured in Excel's PDFs and in pictures of its window (n-notes, k-notes):
/// <list type="bullet">
/// <item>A box lies as the objects of the sheet do; its line stands on its edge, half inside and half outside.</item>
/// <item>The shadow is the box again, 2 points right of it and below, seen only outside of it.</item>
/// <item>The arrow is a hairline from a corner of the box to the corner of the cell its mark is in: from the top left
/// where the cell's corner is left of the box, else from the right, the bottom right where that corner lies below the box.
/// A box over its cell's corner and one without a line have none. The head is filled. From a box that is no text box but
/// another shape it leads from its middle, beneath the shape.</item>
/// <item>The text keeps from the box's edges half the line and, at the sides, what the text of a cell keeps from its own;
/// it is broken into lines as that of a cell, whose lines are as far apart as a cell's, and cut at that room. In a shape it
/// stands in the rectangle the shape has for it; margins of the box's own count from the line.</item>
/// <item>On paper no box is cut where its page's cells end: what reaches over their edge shows on both pages.</item>
/// </list>
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>
    /// How a box's line lies along its edges, in pixels: how far outside of an edge and inside it reaches, and what it takes
    /// of the room for the text at the left and the top, and at the right and the bottom.
    /// </summary>
    protected readonly record struct NoteFrame(double Out, double In, int Near, int Far);

    /// <summary>The line of so many points; null for a box without one, whose text keeps from the edges what NoteFrame says all the same.</summary>
    protected abstract NoteFrame NoteLine(double? weight);

    /// <summary>What a turned text keeps from where it begins and ends, of what one that is not turned keeps from the sides.</summary>
    protected abstract int NoteTurned(int padding);

    /// <summary>How far the first line's baseline stands below the line, of what it would in a cell and of its fonts' ascent.</summary>
    protected abstract int NoteFirst(int inCell, int ascent);

    /// <summary>Whether the blanks the lines of a box break after take room beside them.</summary>
    protected virtual bool NoteBlanks(SheetNotes notes) => false;

    /// <summary>How far right of the edge between its cell and the next, and below the one above it, a note's arrow points.</summary>
    protected abstract (double Across, double Down) NoteTip { get; }

    /// <summary>How long a note's arrow's head is, how wide, and the pixels its line ends before the point.</summary>
    protected abstract (double Long, double Wide, double Short) NoteHead { get; }

    /// <summary>So many points in pixels.</summary>
    protected abstract double NotePoints(double points);

    /// <summary>The edge of a shadow so many points off the edge of its box.</summary>
    protected abstract double NoteShadow(double edge, double points);

    /// <summary>Fills a triangle.</summary>
    protected virtual void Triangle((double X, double Y) a, (double X, double Y) b, (double X, double Y) c, RgbColor color, List<SceneItem> drawn) =>
        drawn.Add(new PathsItem([new PathItem(string.Create(CultureInfo.InvariantCulture, $"M{a.X * Pt:0.###} {a.Y * Pt:0.###}L{b.X * Pt:0.###} {b.Y * Pt:0.###}L{c.X * Pt:0.###} {c.Y * Pt:0.###}Z"), color, null, 0)]));

    /// <summary>
    /// Where the box of a note lies among lines of rows and columns, and the corner of its cell its arrow points to, as from
    /// left to right; null where neither the box nor what lies between it and its cell may show there.
    /// </summary>
    protected static (double Left, double Top, double Right, double Bottom, (double X, double Y) Corner)? Place(SheetDevice device, SheetNotes.Box box, int[] rows, double[] ys, int[] columns, double[] xs, int shift)
    {
        var (anchor, cell) = (box.Anchor, device.Sheet.MergedRange(box.Cell.Row, box.Cell.Column) ?? new RangeRef(box.Cell));
        // A cell far away from its box counts no more than one beside it: no arrow reaches so far on a page or a screen.
        const int Far = 5000;
        var near = Math.Abs((long)anchor.Row - cell.Row) < Far;
        var (first, last) = near ? (Math.Min(anchor.Row, cell.Row), Math.Max(anchor.ToRow, cell.Row)) : (anchor.Row, anchor.ToRow);
        if (rows.Length == 0 || columns.Length == 0 || device.Order == null && (last < rows[0] || first > rows[^1])
            || Math.Max(anchor.ToColumn, cell.LastColumn) < columns[0] || Math.Min(anchor.Column, cell.LastColumn) > columns[^1])
            return null;
        var (left, top, right, bottom) = Place(device, anchor, rows, ys, columns, xs, shift);
        if (double.IsNaN(left + top + right + bottom))
            return null;
        var corner = near ? (LineAt(cell.LastColumn + 1, true, columns, xs, device.ColumnWidth), LineAt(cell.Row, false, rows, ys, device.RowHeight)) : (double.NaN, double.NaN);
        return (left, top, Math.Max(left, right), Math.Max(top, bottom), corner);
    }

    /// <summary>
    /// Draws a note's box at a place, the lines its edges are, with its arrow to the corner of its cell; the place and the
    /// corner are those they are drawn at, turned round already on a sheet from right to left.
    /// </summary>
    protected void Note(SheetNotes notes, SheetNotes.Box box, double left, double top, double right, double bottom, (double X, double Y) corner, List<SceneItem> drawn)
    {
        var look = box.Look;
        var line = NoteLine(look.Line != null ? look.Weight : null);
        var laid = LayAll(box.Runs);
        var padding = NotePadding(box, laid);
        var (insetLeft, insetTop, insetRight, insetBottom) = look.Inset is var (il, it, ir, ib) ? (NotePoints(il), NotePoints(it), NotePoints(ir), NotePoints(ib)) : (0, 0, 0, 0);
        var blanks = NoteBlanks(notes);
        List<TextLine>? lines = null;
        List<(int Height, int Below, int Last)>? heights = null;
        if (box.Fitted && NoteSize(box, laid, padding, line, blanks, out lines, out heights) is var (wider, higher))
            (right, bottom) = (left + wider, top + higher);
        void Rect(double x0, double y0, double x1, double y1, RgbColor color)
        {
            if (x1 > x0 && y1 > y0)
                drawn.Add(new RectItem(x0 * Pt, y0 * Pt, (x1 - x0) * Pt, (y1 - y0) * Pt, color));
        }

        var width = (line.Out + line.In) * Pt;
        if (look.Shadow is { } shadow && !look.Form.IsPlain)
            drawn.AddRange(notes.Shade(box, shadow, paint, NoteShadow(left, look.Across) * Pt, NoteShadow(top, look.Down) * Pt, (right - left) * Pt, (bottom - top) * Pt, width));
        else if (look.Shadow is { } shade)
        {
            // What of the moved box lies above, below, left and right of the box itself.
            var (x0, y0, x1, y1) = (NoteShadow(left, look.Across), NoteShadow(top, look.Down), NoteShadow(right, look.Across), NoteShadow(bottom, look.Down));
            Rect(x0, y0, x1, Math.Min(y1, top), shade);
            Rect(x0, Math.Max(y0, bottom), x1, y1, shade);
            var (from, to) = (Math.Max(y0, top), Math.Min(y1, bottom));
            Rect(x0, from, Math.Min(x1, left), to, shade);
            Rect(Math.Max(x0, right), from, x1, to, shade);
        }
        if (look.Line is { } ink && !double.IsNaN(corner.X + corner.Y))
            Arrow(left, top, right, bottom, corner, !look.Form.IsTextBox, ink, drawn);
        if (SheetNotes.IsDrawn(look))
            drawn.AddRange(notes.Render(box, paint, left * Pt, top * Pt, (right - left) * Pt, (bottom - top) * Pt, width, Pt));
        else
        {
            if (look.Fill is { } fill)
                Rect(left, top, right, bottom, fill.WithAlpha(look.Opacity));
            if (look.Line is { } color)
                NoteBorder(left, top, right, bottom, line, color, drawn);
        }
        if (laid.Count == 0 || !box.Runs.Exists(r => r.Text.Length > 0))
            return;

        var text = new List<SceneItem>();
        if (!look.Form.IsPlain)
        {
            var (wide, high) = (right - left, bottom - top);
            var room = look.Form.Room(wide * Pt, high * Pt);
            (left, top, right, bottom) = (left + room.Left * wide, top + room.Top * high, right - room.Right * wide, bottom - room.Bottom * high);
        }
        (left, top, right, bottom) = (left + line.Near + insetLeft, top + line.Near + insetTop, right - line.Far - insetRight, bottom - line.Far - insetBottom);
        if (lines != null && heights != null && !look.Form.IsPlain)
        {
            // A text that is wider or higher than the room its margins leave in the outline made for it stands beyond that evenly (measured for the most part).
            var (wide, high) = (Math.Max(0, lines.Max(l => l.Width) + 2 * padding - (right - left)) / 2, Math.Max(0, heights.Sum(h => h.Height) - (bottom - top)) / 2);
            (left, top, right, bottom) = (left - wide, top - high, right + wide, bottom + high);
        }
        if (box.Turn is 90 or -90)
        {
            // Turned, the text lies in a box as wide as this is high, whose middle is this one's. What is up, and where a
            // text that rises ends, is its right there; what is left is the first line of one that rises, the last of one that falls.
            var (middleX, middleY) = ((left + right) / 2, (top + bottom) / 2);
            var (wide, high) = (bottom - top, right - left);
            var rises = box.Turn > 0;
            var lying = box with
            {
                Horizontal = box.Vertical switch
                {
                    VerticalAlignment.Center => HorizontalAlignment.Center,
                    VerticalAlignment.Bottom => rises ? HorizontalAlignment.Left : HorizontalAlignment.Right,
                    VerticalAlignment.Justify => HorizontalAlignment.Justify,
                    VerticalAlignment.Distributed => HorizontalAlignment.Distributed,
                    _ => rises ? HorizontalAlignment.Right : HorizontalAlignment.Left,
                },
                Vertical = box.Horizontal switch
                {
                    HorizontalAlignment.Center => VerticalAlignment.Center,
                    HorizontalAlignment.Right => rises ? VerticalAlignment.Bottom : VerticalAlignment.Top,
                    HorizontalAlignment.Justify => VerticalAlignment.Justify,
                    HorizontalAlignment.Distributed => VerticalAlignment.Distributed,
                    _ => rises ? VerticalAlignment.Top : VerticalAlignment.Bottom,
                },
            };
            NoteText(lying, laid, middleX - wide / 2, middleY - high / 2, middleX + wide / 2, middleY + high / 2, NoteTurned(padding), lying.Vertical == VerticalAlignment.Top ? padding : 0, blanks, text);
            drawn.Add(new RotatedItem(-box.Turn, middleX * Pt, middleY * Pt, text));
        }
        else if (box.Turn != 0)
        {
            NoteLetters(laid, left + padding, top, right - padding, bottom, text);
            drawn.AddRange(text);
        }
        else
        {
            NoteText(box, laid, left, top, right, bottom, padding, 0, blanks, text, lines, heights);
            drawn.AddRange(text);
        }
    }

    /// <summary>
    /// How large a box is that fits its text (measured on the screen and on paper): the text with what it keeps from the edges and two and a half pixels of the screen more, in another outline than a
    /// rectangle so much as gives it that room; margins of the box's own take the place of both, around the shape.
    /// </summary>
    /// <param name="lines">The lines of a text that is not turned, and their heights.</param>
    protected (double Wide, double High) NoteSize(SheetNotes.Box box, List<Laid> laid, int padding, NoteFrame line, bool blanks, out List<TextLine>? lines, out List<(int Height, int Below, int Last)>? heights)
    {
        var look = box.Look;
        var more = look.Inset != null ? 0 : Math.Floor(1.875 / Pt * device.Percent / 100);
        (lines, heights) = (null, null);
        double wide, high;
        if (box.Turn == 255)
        {
            // Every paragraph has a column of its own, of which each is as wide as a line is high.
            var letter = laid.Count > 0 ? laid.Max(l => device.LineOf([l.Run.Font]).Height) : device.LineOf([Worksheet.NoteFont]).Height;
            var columns = string.Concat(box.Runs.Select(r => r.Text)).Split('\n');
            (wide, high) = (columns.Length * letter + 2 * padding + more, columns.Max(c => new StringInfo(c).LengthInTextElements) * letter + more);
        }
        else
        {
            (lines, heights) = NoteLines(box, laid, int.MaxValue / 4, blanks);
            (wide, high) = lines.Count > 0 ? (lines.Max(l => l.Width), heights.Sum(h => h.Height)) : (0, device.LineOf([Worksheet.NoteFont]).Height);
            if (box.Turn == 0)
                (wide, high) = (wide + 2 * padding + more, high + more);
            else
            {
                // Across the lines it is four pixels of the screen, whatever the letters.
                (wide, high) = (high + 2 * more, wide + 2 * padding);
                (lines, heights) = (null, null);
            }
        }
        if (!look.Form.IsPlain)
        {
            // What the outline leaves the text depends on the size that is looked for.
            var (across, down) = (wide, high);
            for (var i = 0; i < 4; i++)
            {
                var (l, t, r, b) = look.Form.Room(across * Pt, down * Pt);
                (across, down) = (wide / Math.Max(0.01, 1 - l - r), high / Math.Max(0.01, 1 - t - b));
            }
            (wide, high) = (across, down);
        }
        if (look.Inset is var (il, it, ir, ib))
            (wide, high) = (wide + NotePoints(il) + NotePoints(ir), high + NotePoints(it) + NotePoints(ib));
        return (wide + line.Near + line.Far, high + line.Near + line.Far);
    }

    /// <summary>What a text keeps from the sides, by the font it begins with.</summary>
    protected int NotePadding(SheetNotes.Box box, List<Laid> laid) =>
        box.Look.Inset != null ? 0 : ((laid.Count > 0 ? laid[0] : LayAll([new RichTextRun("0", Worksheet.NoteFont)])[0]).Widths.DigitWidth + 3) / 4;

    /// <summary>The line of a rectangle: four bars, the upper and the lower one with the corners.</summary>
    protected virtual void NoteBorder(double left, double top, double right, double bottom, NoteFrame line, RgbColor color, List<SceneItem> drawn)
    {
        var (o, i) = (line.Out, line.In);
        void Bar(double x0, double y0, double x1, double y1)
        {
            if (x1 > x0 && y1 > y0)
                drawn.Add(new RectItem(x0 * Pt, y0 * Pt, (x1 - x0) * Pt, (y1 - y0) * Pt, color));
        }
        Bar(left - o, top - o, right + i, top + i);
        Bar(left - o, bottom - o, right + i, bottom + i);
        Bar(left - o, top + i, left + i, bottom - o);
        Bar(right - o, top + i, right + i, bottom - o);
    }

    /// <summary>The line and the head of the arrow from a box to its cell, with the head's point at the corner.</summary>
    void Arrow(double left, double top, double right, double bottom, (double X, double Y) corner, bool fromMiddle, RgbColor color, List<SceneItem> drawn)
    {
        var (across, down) = NoteTip;
        var tip = (X: corner.X + flow.Step * across, Y: corner.Y + down);
        if (tip.X >= left && tip.X <= right && tip.Y >= top && tip.Y <= bottom)
            return;
        var beside = flow.FromRight ? tip.X > right : tip.X < left;
        var (near, far) = flow.FromRight ? (right, left) : (left, right);
        var (fromX, fromY) = fromMiddle ? ((left + right) / 2, (top + bottom) / 2) : beside ? (near, top) : (far, tip.Y > bottom ? bottom : top);
        var length = Math.Sqrt((fromX - tip.X) * (fromX - tip.X) + (fromY - tip.Y) * (fromY - tip.Y));
        var head = NoteHead;
        if (length < 1)
            return;
        var (ux, uy) = ((fromX - tip.X) / length, (fromY - tip.Y) / length);
        if (length > head.Short)
            NoteArrow(fromX, fromY, tip.X + ux * head.Short, tip.Y + uy * head.Short, color, drawn);
        var (baseX, baseY) = (tip.X + ux * head.Long, tip.Y + uy * head.Long);
        Triangle(tip, (baseX - uy * head.Wide / 2, baseY + ux * head.Wide / 2), (baseX + uy * head.Wide / 2, baseY - ux * head.Wide / 2), color, drawn);
    }

    /// <summary>Draws the line of an arrow, a hairline of 0.14 points.</summary>
    protected virtual void NoteArrow(double fromX, double fromY, double toX, double toY, RgbColor color, List<SceneItem> drawn) =>
        drawn.Add(new LineItem(fromX * Pt, fromY * Pt, toX * Pt, toY * Pt, 0.14, color));

    (List<TextLine> Lines, List<(int Height, int Below, int Last)> Heights) NoteLines(SheetNotes.Box box, List<Laid> laid, int room, bool blanks)
    {
        var lines = TextLines.Break(laid.ConvertAll(l => new TextSpan(l.Run.Text, l.Widths, l.Lean, l.Advances)), Math.Max(1, room),
            whole: blanks || box.Plain || !Reading.Of(string.Concat(box.Runs.Select(r => r.Text)), new CellAlignment()).Plain);
        return (lines, lines.Select((_, k) => device.LineOf(TextLines.Runs(lines, k).Select(r => laid[r].Run.Font))).ToList());
    }

    /// <summary>Stacked letters: one below the other from the top left, each paragraph and what finds no room in a column of its own, as wide as a line is high.</summary>
    void NoteLetters(List<Laid> laid, double left, double top, double right, double bottom, List<SceneItem> drawn)
    {
        var text = new List<SceneItem>();
        var (column, baseline) = (0, double.NaN);
        var wide = laid.Max(l => device.LineOf([l.Run.Font]).Height);
        foreach (var run in laid)
        {
            var line = device.LineOf([run.Run.Font]);
            var letters = StringInfo.GetTextElementEnumerator(run.Run.Text);
            while (letters.MoveNext() && left + column * wide < right)
            {
                var letter = letters.GetTextElement();
                if (letter is "\n")
                {
                    (column, baseline) = (column + 1, double.NaN);
                    continue;
                }
                if (!double.IsNaN(baseline) && baseline + line.Below > bottom)
                    (column, baseline) = (column + 1, double.NaN);
                if (double.IsNaN(baseline))
                    baseline = top + Vertical(run.Run.Font).Ascent;
                Draw(run, letter, left + column * wide + Math.Floor((wide - run.Widths.Width(letter)) / 2.0), baseline, null, text);
                baseline += line.Height;
            }
        }
        drawn.Add(new ClipItem(left * Pt, top * Pt, (right - left) * Pt, (bottom - top) * Pt, text));
    }

    /// <summary>The text of a note inside of its line, so far from the sides and from above, cut at the room it has.</summary>
    void NoteText(SheetNotes.Box box, List<Laid> laid, double left, double top, double right, double bottom, int padding, int above, bool blanks, List<SceneItem> drawn,
        List<TextLine>? lines = null, List<(int Height, int Below, int Last)>? heights = null)
    {
        var room = right - left - 2 * padding;
        if (room < 1 || bottom - top < 1)
            return;
        if (lines == null || heights == null)
            (lines, heights) = NoteLines(box, laid, (int)Math.Floor(room) + (box.Turn == 0 ? Slack : 0), blanks);
        if (lines.Count == 0)
            return;
        var reading = Reading.Of(string.Concat(box.Runs.Select(r => r.Text)), new CellAlignment());
        // On paper the first line stands under the line by its fonts' own ascent, the others as those of a cell do; on
        // the screen all of them do. Of more lines than the box has room for those count that show, the last of them perhaps
        // in part, and the first is not cut off in the middle; at the bottom it may be.
        var first = NoteFirst(heights[0].Height - heights[0].Below, TextLines.Runs(lines, 0).Max(r => Vertical(laid[r].Run.Font) is var v ? v.Ascent + v.Leading : 0));
        var (total, shown) = (0, 0);
        for (; shown < lines.Count && (shown == 0 || total < bottom - top); shown++)
            total += heights[shown].Height;
        var free = bottom - top - total;
        var baseline = first + box.Vertical switch
        {
            VerticalAlignment.Center => top + Math.Max(0, Math.Floor(free / 2)),
            VerticalAlignment.Distributed when lines.Count == 1 => top + Math.Max(0, Math.Floor(free / 2)),
            VerticalAlignment.Bottom => top + free,
            _ => top + above,
        };
        var spread = lines.Count > 1 && box.Vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed ? Math.Max(0, free) / (lines.Count - 1) : 0;
        var text = new List<SceneItem>();
        for (var k = 0; k < lines.Count; k++)
        {
            var line = lines[k];
            if (k > 0)
                baseline += heights[k - 1].Below + heights[k].Height - heights[k].Below;
            var at = baseline + Math.Floor(k * spread);
            if (at - heights[k].Height > bottom)
                break;
            var width = line.Width + (reading.Plain && !(blanks && k < lines.Count - 1) ? 0 : line.After);
            var (stretch, letters, side) = Along(box.Horizontal, line, k == lines.Count - 1, laid, reading);
            var x = left + padding + side switch
            {
                _ when stretch => 0,
                HorizontalAlignment.Right => room - width,
                HorizontalAlignment.Center or HorizontalAlignment.Distributed => Math.Floor((room - width) / 2),
                _ => 0,
            };
            Draw(line, laid, reading, x, width, room, stretch, letters, at, text);
        }
        drawn.Add(new ClipItem(left * Pt, top * Pt, (right - left) * Pt, (bottom - top) * Pt, text));
    }

    /// <summary>
    /// Writes a line of the workbook's default font that begins at a place, or ends there, as from left to right; on a sheet
    /// from right to left it is turned round, but reads as it is.
    /// </summary>
    protected void Written(string text, double x, double baseline, bool atEnd)
    {
        if (text.Length == 0)
            return;
        var laid = LayAll([new RichTextRun(text, styles.DefaultFont)]);
        var width = laid.Sum(l => l.Advance);
        Draw(laid, Reading.Of(text, new CellAlignment()), flow.X(atEnd ? x - width : x, width), baseline, null, items);
    }
}
