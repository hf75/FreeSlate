using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Texts that do not lie: turned by degrees or stacked, a character below the other, in one line or, where the cell
/// wraps, in several, for which the cell's height is the room (r-turned, r-stacked; measured in Excel's PDFs at eight
/// angles and in pictures of its window).
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>
    /// A text turned by degrees counterclockwise, as Excel places it (measured to the pixel for four fonts at 38 angles):
    /// a box as wide and high as the text's width and its line's height make it, turned and rounded, stands in the cell
    /// with the padding at both sides and, above and below it, as much of the padding as the turn's sine leaves; the
    /// text's lowest corner, the start of its descent where it rises and else the end, touches the bottom of that box.
    /// <para>
    /// A text that wraps is broken into lines whose boxes the cell is high enough for. Those of a quarter turn stand side
    /// by side, a line's height apart, the first at the left of a text that rises and at the right of one that falls; where
    /// they stand between top and bottom the vertical alignment says for each line, justified and distributed ones are
    /// stretched. Slanted ones begin at the same height, so far apart that a line's height lies between them, and it is the
    /// horizontal alignment that says which of their points do: their starts, their middles or their ends. No alignment
    /// stretches them. Slanted texts wider than their cell lie over the cells beside it, whatever those hold, and are cut
    /// at its edges only where they repeat to fill it.
    /// </para>
    /// <para>
    /// On a sheet from right to left a slanted text that rises falls and the other way round, a quarter turn stays as it
    /// is; <see cref="Side"/> tells where they stand. Slanted texts are cut at their cell there and know no indent
    /// (c-rotate and r-turned turned round).
    /// </para>
    /// <para>
    /// In a cell that is a slanted box itself the lines take as much of its width as its edges cut out of them at the height of their lowest corner, and move aside with
    /// the edges the higher they stand (measured at ten angles); only a text that fills its cell stands as it does in others.
    /// </para>
    /// </summary>
    /// <param name="reach">Gives the edges the lines are cut at where slanted ones need the room between two places.</param>
    /// <param name="feeds">What line feeds that do not break the text take more of its width.</param>
    /// <param name="ahead">The characters before the first of them: a quarter turn stands as if it ended there (r-turned).</param>
    void Rotated(List<Laid> laid, Reading reading, bool wraps, bool number, CellAlignment alignment, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding, int feeds, int ahead, bool merged, bool leans, Func<double, double, (double Left, double Right)> reach)
    {
        static int Whole(double value) => (int)Math.Floor(value + 0.5);
        var (degrees, vertical) = (alignment.Degrees, alignment.Vertical);
        // Whether the text rises before the sheet turns it.
        var upward = degrees > 0;
        if (Math.Abs(degrees) != 90)
            degrees *= flow.Step;
        var horizontal = Side(alignment, wraps, number, degrees);
        var indent = alignment.Indent > 0 && (Math.Abs(degrees) == 90 || !flow.FromRight) ? alignment.Indent * device.TurnedIndentStep : 0;
        var ascent = laid.Max(l => Vertical(l.Run.Font).Ascent);
        var height = ascent + laid.Max(l => Vertical(l.Run.Font).Descent);
        var line = laid.Max(l => device.LineHeight(l.Run.Font));
        var (over, under) = TurnedSpare(laid, line);
        var (rises, quarter) = (degrees > 0, Math.Abs(degrees) == 90);
        var (cos, sin) = (quarter ? 0 : Math.Cos(degrees * Math.PI / 180), Math.Abs(Math.Sin(degrees * Math.PI / 180)));
        // What the cell leaves the boxes between top and bottom.
        var (highest, lowest) = TurnedRoom(rowTop, rowBottom + Math.Min(0, Spare(merged)), padding, sin);

        List<TextLine>? lines = null;
        var room = 0;
        var whole = flow.FromRight || !reading.Plain;
        if (wraps)
        {
            room = (int)Math.Floor((lowest - highest - line * cos) / sin + 1e-9);
            lines = TextLines.Break(laid.ConvertAll(l => new TextSpan(l.Run.Text, l.Widths, l.Lean, l.Advances)), room, whole);
            if (lines.Count == 0)
                return;
        }
        // A quarter turn's lines are aligned along by where they stand between top and bottom.
        var along = !quarter ? horizontal : vertical switch
        {
            VerticalAlignment.Top => rises ? HorizontalAlignment.Right : HorizontalAlignment.Left,
            VerticalAlignment.Bottom => rises ? HorizontalAlignment.Left : HorizontalAlignment.Right,
            VerticalAlignment.Justify => HorizontalAlignment.Justify,
            VerticalAlignment.Distributed => HorizontalAlignment.Distributed,
            _ => HorizontalAlignment.Center,
        };
        var shown = lines == null ? [(Width: Alone(), Stretch: false, Letters: false, Side: along)]
            : lines.Select((l, k) =>
            {
                var (stretch, letters, side) = quarter ? Along(along, l, k == lines.Count - 1, laid, reading) : (false, false, along);
                // On paper the last line of a justified text from right to left begins where the others do.
                if (quarter && !stretch && device.OnPaper && reading.Mixed && along is HorizontalAlignment.Justify or HorizontalAlignment.Distributed)
                    side = HorizontalAlignment.Left;
                return (Width: l.Width + (whole ? l.After : 0), Stretch: stretch, Letters: letters, Side: side);
            }).ToList();
        // The margin that is less than the padding is the one behind the cell.
        var (start, end) = flow.FromRight ? (cellLeft + padding - TurnedLess, cellRight - padding) : (cellLeft + padding, cellRight - (padding - TurnedLess));
        var spread = quarter && horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed;
        // An indent moves texts from the side they stand at, spread lines from both; centred ones stay (r-turned).
        start += spread || horizontal == HorizontalAlignment.Left ? indent : 0;
        end -= spread || horizontal == HorizontalAlignment.Right ? indent : 0;
        // Those of a quarter turn that find room beside each other, the last of them perhaps in part, are there alone; the
        // indent of centred ones takes its room at both sides.
        var inner = horizontal is HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous ? 2 * indent : 0;
        var count = !quarter || spread ? shown.Count : Math.Clamp((int)Math.Ceiling((end - start - inner) / line), 1, shown.Count);
        var most = shown.Max(l => l.Width);
        var pitch = line / sin;
        var (wide, middle) = Extent(shown.ConvertAll(l => l.Width), count, line, cos, sin, rises);
        leans &= !quarter && alignment.Horizontal != HorizontalAlignment.Fill;
        if (leans)
            wide = middle = Whole(count * pitch);
        var left = horizontal switch
        {
            HorizontalAlignment.Left => start,
            HorizontalAlignment.Right => end - wide,
            HorizontalAlignment.CenterContinuous => Math.Floor((start + end + AcrossMore - middle) / 2),
            _ when spread && (count > 1 || horizontal == HorizontalAlignment.Justify) => rises ? start : count == 1 ? end - wide : Math.Min(start, end - wide),
            _ => Math.Floor((start + end - middle) / 2),
        };
        // Falling lines stand by the end of the first one, unless their ends stand in a row.
        if (leans)
            left += rises ? Whole(pitch - line * sin) : -Whole((horizontal is HorizontalAlignment.Left or HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous ? shown[0].Width : most) * cos);

        // How far the boxes of the lines of a slanted cell reach.
        var (from, until) = (double.MaxValue, double.MinValue);
        var turned = new List<SceneItem>();
        var seen = laid.ConvertAll(TurnedLetters);
        for (var k = 0; k < count; k++)
        {
            var own = shown[k];
            var width = own.Stretch ? room : quarter ? own.Width : most;
            // Where the top left corner of the text comes to lie in the box: the point it is turned about.
            var (across, down) = WholeTurns(laid) ? (Whole(width * cos), Whole(width * sin)) : (width * cos, width * sin);
            var (x, y) = rises
                ? (Whole(over * sin), Whole(width * sin + line * cos) - Whole(under * cos) - Whole(height * cos))
                : (Whole(width * cos + Math.Abs(under) * sin) - Whole(across - height * sin), Whole(width * sin + (line - under) * cos) - Whole(down + height * cos));
            var (top, bottom) = (highest, lowest - Whole(width * sin + line * cos));
            // The places of the lines from the left; the one after the first is right of it where they rise.
            var place = rises ? k : count - 1 - k;
            var atX = x + left + (spread && count > 1 ? Math.Floor(place * Math.Max(line, (end - line - start) / (count - 1))) : Whole(place * pitch));
            var atY = y + (quarter && own.Stretch ? rises ? bottom : top
                : quarter ? own.Side switch
                {
                    HorizontalAlignment.Center => Math.Floor((top + bottom) / 2),
                    HorizontalAlignment.Distributed => Math.Floor((top + bottom) / 2),
                    HorizontalAlignment.Right => rises ? top : bottom,
                    _ => rises ? bottom : top,
                }
                : vertical switch
                {
                    VerticalAlignment.Top => top,
                    VerticalAlignment.Bottom => bottom,
                    VerticalAlignment.Center => Math.Floor((top + bottom) / 2),
                    _ => upward ? bottom : top,
                });
            if (leans)
            {
                atX += Whole((bottom - (atY - y)) * cos / sin) * (rises ? 1 : -1);
                (from, until) = (Math.Min(from, atX - x), Math.Max(until, atX - x + Whole(most * cos + line * sin)));
            }
            if (!quarter && own.Width < most && horizontal is not HorizontalAlignment.Left)
            {
                var off = horizontal == HorizontalAlignment.Right ? most - own.Width : (most - own.Width + 1) / 2;
                atX += Whole(off * cos);
                atY += rises ? -Whole(off * sin) : Whole(off * sin);
            }
            var (byX, byY) = TurnedBy(degrees);
            (atX, atY) = (atX + byX, atY + byY);
            var drawn = new List<SceneItem>();
            var baseline = atY + seen.Max(l => TurnedAscent(l, degrees));
            turn = degrees;
            if (lines == null)
                Draw(seen, reading, atX, baseline, null, drawn);
            else
                Draw(lines[k], seen, reading, atX, own.Width, room, own.Stretch, own.Letters, baseline, drawn);
            turn = 0;
            turned.Add(TransformItem.Rotation(-degrees, atX * Css, atY * Css, drawn));
        }
        var alone = quarter || flow.FromRight || alignment.Horizontal == HorizontalAlignment.Fill || lines == null && wide <= cellRight - cellLeft;
        // The indent does not count for the cells it reaches at the right.
        var (clipLeft, clipRight) = leans ? reach(from, until) : alone ? reach(cellLeft, cellRight) : reach(left, left + wide - (horizontal == HorizontalAlignment.Left ? indent : 0));
        if (clipRight > clipLeft)
            items.Add(new ClipItem(clipLeft * Pt, rowTop * Pt, (clipRight - clipLeft) * Pt, (rowBottom - rowTop) * Pt, turned));

        // How long a line alone is taken to be. One longer than the cell is high stands as if it ended with the last
        // character that finds room, so that the vertical alignment moves it by less than a character's width; the line's
        // height does not count for it.
        int Alone()
        {
            var width = quarter && ahead > 0 ? Ahead() : laid.Sum(l => l.Width) + feeds;
            var most = Math.Floor((lowest - highest) / sin + 0.5);
            return width <= most ? width : FittingWidth(laid.SelectMany(l => l.WidthsOf(0, l.Run.Text.Length)), most);
        }

        int Ahead()
        {
            var (width, left) = (0, ahead);
            for (var k = 0; k < laid.Count && left > 0; k++)
            {
                var count = Math.Min(left, laid[k].Run.Text.Length);
                width += laid[k].WidthsOf(0, count).Sum() + laid[k].Lean;
                left -= count;
            }
            return width;
        }
    }

    /// <summary>
    /// The box around the lines of a turned text in a file of another program (measured with LibreOffice 26.8), from the upper left corner
    /// of its cell: it stands in the cell's room as the cell is aligned, a slanted one that is not aligned in the middle, one that wraps at
    /// the left, however it is aligned. A slanted text that goes with an edge of its cell moves along its own direction the further it
    /// stands from there.
    /// </summary>
    /// <param name="height">How high a line is.</param>
    /// <param name="points">How many pixels a point has.</param>
    internal static (List<TextLine> Lines, double X, double Y, double Wide, double Longest) TurnedBox(List<TextSpan> text, double height, CellAlignment alignment,
        in Printing.SaidRoom room, double points, bool wraps, bool number, double width, double rowHeight)
    {
        var (left, top, right, bottom) = (room.Left * points, room.Top * points, width - room.Right * points, rowHeight - room.Bottom * points);
        var (quarter, rises) = (Math.Abs(alignment.Degrees) == 90, alignment.Degrees > 0);
        var (sin, cos) = (Math.Abs(Math.Sin(alignment.Degrees * Math.PI / 180)), quarter ? 0 : Math.Cos(alignment.Degrees * Math.PI / 180));

        List<TextLine> Lines(double most) => TextLines.Break(text, Math.Max(1, most), Printing.SaidSizes.Stops * points);
        var lines = Lines(wraps ? (bottom - top) / sin : double.MaxValue);
        // Three tenths of what slanted lines are high together is not there for how long they are.
        for (var again = 0; wraps && !quarter && again < 4; again++)
        {
            var before = lines.Count;
            lines = Lines((bottom - top - 0.3 * before * height * cos) / sin);
            if (lines.Count == before)
                break;
        }
        if (lines.Count == 0)
            return (lines, 0, 0, 0, 0);

        var (longest, high) = (lines.Max(l => l.Width), lines.Count * height);
        var (wide, tall) = (longest * cos + high * sin, longest * sin + high * cos);
        var side = wraps && !quarter ? HorizontalAlignment.Left : alignment.Horizontal switch
        {
            HorizontalAlignment.General => !quarter ? HorizontalAlignment.Center : number ? HorizontalAlignment.Right : HorizontalAlignment.Left,
            HorizontalAlignment.Right => HorizontalAlignment.Right,
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => HorizontalAlignment.Center,
            _ => HorizontalAlignment.Left,
        };
        // Several paragraphs that do not wrap are taken to be wider by the room at both sides.
        var more = quarter && !wraps && lines.Count > 1 ? (room.Left + room.Right) * points : 0;
        var (x, y) = (side switch
        {
            HorizontalAlignment.Right => right - wide - more,
            HorizontalAlignment.Center => (left + right - wide - more) / 2,
            _ => left,
        }, alignment.Vertical switch
        {
            VerticalAlignment.Top => top,
            VerticalAlignment.Center => (top + bottom - tall) / 2,
            _ => bottom - tall,
        });
        if (room.Edge != Printing.SaidEdge.Inside && !quarter)
        {
            // What the lines take of the row, and of the way along, before and behind the one that stands at the edge.
            double With(double away, double margin, bool ahead)
            {
                var (first, last) = (high * (ahead ? cos * cos / sin : sin), high * (ahead ? sin : cos * cos / sin));
                var from = side switch { HorizontalAlignment.Right => right - last, HorizontalAlignment.Center => (left + first + right - last) / 2, _ => left + first };
                return ahead ? from + (away - margin) * cos / sin : from - wide - (away + margin) * cos / sin;
            }
            var (foot, head) = (With(rowHeight - y - tall, room.Bottom * points, rises), With(y, room.Top * points, !rises));
            x = room.Edge switch { Printing.SaidEdge.Bottom => foot, Printing.SaidEdge.Top => head, _ => (foot + head) / 2 };
        }
        return (lines, x, y, wide, longest);
    }

    /// <summary>
    /// A turned text in a file of another program: its lines in their box (<see cref="TurnedBox"/>). Those of a quarter turn are aligned
    /// along each on its own; slanted ones begin where the first does.
    /// </summary>
    void Turned(List<Laid> laid, Reading reading, bool wraps, bool number, CellAlignment alignment, in Printing.SaidRoom room,
        double cellLeft, double cellRight, double rowTop, double rowBottom, Func<double, double, (double Left, double Right)> reach)
    {
        var (quarter, rises) = (Math.Abs(alignment.Degrees) == 90, alignment.Degrees > 0);
        var (sin, cos) = (Math.Abs(Math.Sin(alignment.Degrees * Math.PI / 180)), quarter ? 0 : Math.Cos(alignment.Degrees * Math.PI / 180));
        var ascent = laid.Max(l => Vertical(l.Run.Font).Ascent);
        var height = ascent + laid.Max(l => Vertical(l.Run.Font).Descent);
        var (lines, x, y, wide, longest) = TurnedBox(laid.ConvertAll(l => new TextSpan(l.Run.Text, l.Widths, l.Lean, l.Advances)), height, alignment, room,
            device.FontPixels(720) / 720.0, wraps, number, cellRight - cellLeft, rowBottom - rowTop);
        (x, y) = (cellLeft + x, rowTop + y);
        if (onDark && (!quarter || lines.Count > 1))
            laid = Whitened(laid);
        var high = lines.Count * height;
        var turned = new List<SceneItem>();
        for (var k = 0; k < lines.Count; k++)
        {
            // Where the line begins on its baseline, which it is turned about.
            var down = k * height + ascent;
            var own = longest - lines[k].Width;
            var along = !quarter ? 0 : alignment.Vertical switch { VerticalAlignment.Top => rises ? own : 0, VerticalAlignment.Center => own / 2.0, _ => rises ? 0 : own };
            var (atX, atY) = rises ? (x + down * sin, y + longest * sin + down * cos - along) : (x + (high - down) * sin, y + down * cos + along);
            var drawn = new List<SceneItem>();
            turn = alignment.Degrees;
            Draw(lines[k], laid, reading, atX, lines[k].Width, 0, false, false, atY, drawn);
            turn = 0;
            turned.Add(TransformItem.Rotation(-alignment.Degrees, atX * Css, atY * Css, drawn));
        }
        var (clipLeft, clipRight) = quarter ? reach(cellLeft, cellRight) : reach(x, x + wide);
        if (clipRight > clipLeft)
            items.Add(new ClipItem(clipLeft * Pt, rowTop * Pt, (clipRight - clipLeft) * Pt, (rowBottom - rowTop) * Pt, turned));
    }

    /// <summary>The degrees of the text that is being drawn, 0 for one that lies.</summary>
    int turn;

    /// <summary>
    /// The letters of a turned font stand as far apart as their outlines make them, not as the pixels do those of a lying
    /// text, by which all else is laid out: on the screen those of a quarter turn by whole pixels (rounded from sixteenths: 94
    /// signs of three fonts at 11 sizes), slanted ones by parts of them (r-turned: at 130 percent "Some words that wrap" ends 4
    /// pixels further on than it would).
    /// </summary>
    TextItem Unhinted(TextItem item, int pixels)
    {
        var quarter = Math.Abs(turn) == 90;
        if (turn == 0 || device.OnPaper && (quarter || sheet.Workbook.Said != null))
            return item;
        var (font, text) = (item.Font, item.Text);
        var positions = new double[text.Length + 1];
        var at = 0.0;
        for (var i = 0; i < text.Length; i++)
        {
            positions[i] = at * Pt;
            var pair = char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]);
            var wide = (font.GlyphAdvance(font.GlyphFor(pair ? char.ConvertToUtf32(text[i], text[i + 1]) : text[i])) / (double)font.UnitsPerEm + font.AdvanceExtra) * pixels;
            if (pair)
                positions[++i] = at * Pt;
            at += quarter ? Math.Floor(wide + 0.5 + 1 / 32.0) : wide;
        }
        positions[^1] = at * Pt;
        return item with { Positions = positions, Width = at * Pt };
    }

    /// <summary>How far from the place it is given a text turned by so many degrees is seen.</summary>
    protected virtual (double X, double Y) TurnedBy(int degrees) => (0, 0);

    /// <summary>How wide the first characters of a text are that find room.</summary>
    static int FittingWidth(IEnumerable<int> widths, double room)
    {
        var width = 0;
        foreach (var next in widths)
        {
            if (width + next > room)
                break;
            width += next;
        }
        return width;
    }

    /// <summary>
    /// How wide the first lines of a turned text are together, and how wide where they are centred: as much room is left at
    /// both sides as the lines leave where they all begin at the left; where they fall, as the first does.
    /// </summary>
    static (int Wide, int Middle) Extent(List<int> lines, int count, int line, double cos, double sin, bool rises)
    {
        static int Whole(double value) => (int)Math.Floor(value + 0.5);
        var pitch = line / sin;
        var wide = Whole((count - 1) * pitch) + Whole(lines.Max() * cos + line * sin);
        return (wide, cos == 0 || count == 1 ? wide : Whole((rises ? lines.Select((l, k) => k * pitch + l * cos).Max() : (count - 1) * pitch + lines[0] * cos) + line * sin));
    }

    /// <summary>
    /// Where a slanted text in a cell of a page ends at the right, by the cell's left edge, as <see cref="Rotated"/> draws
    /// it: beyond the cell's right one it lies over the cells beside it.
    /// </summary>
    /// <param name="leans">Whether the cell is a slanted box itself.</param>
    internal static double SlantedEnd(TextSpan text, CellAlignment alignment, bool wraps, bool leans, int line, double width, double height, int padding, int step)
    {
        var (degrees, rises) = (alignment.Degrees, alignment.Degrees > 0);
        var (cos, sin) = (Math.Cos(degrees * Math.PI / 180), Math.Abs(Math.Sin(degrees * Math.PI / 180)));
        var room = height - 3 - 2 * Math.Floor((padding - 5) * sin + 1e-9);
        var most = Math.Floor(room / sin + 0.5);
        List<int> lines = [text.Width + text.Lean <= most ? text.Width + text.Lean : FittingWidth(text.WidthsOf(0, text.Text.Length), most)];
        if (wraps)
            lines = TextLines.Break([text], (int)Math.Floor((room - line * cos) / sin + 1e-9)).ConvertAll(l => l.Width);
        if (lines.Count == 0)
            return 0;
        var (wide, middle) = Extent(lines, lines.Count, line, cos, sin, rises);
        if (!wraps && !leans && wide <= width)
            return width;
        // Only as far as the lines go: a last one that is short does not count for its place (r-turned).
        var end = lines.Select((l, k) => (rises ? k : lines.Count - 1 - k) * line / sin + l * cos).Max() + line * sin;
        if (leans)
        {
            var longest = lines.Max();
            var above = Math.Max(0, room - longest * sin - line * cos) * alignment.Vertical switch
            {
                VerticalAlignment.Top => 1,
                VerticalAlignment.Center => 0.5,
                VerticalAlignment.Bottom => 0,
                _ => rises ? 0 : 1,
            } * cos / sin;
            end += rises ? line / sin - line * sin + above : -longest * cos - above;
            wide = middle = (int)Math.Floor(lines.Count * line / sin + 0.5);
        }
        return end + alignment.Horizontal switch
        {
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => Math.Floor((width + 2 - middle) / 2),
            HorizontalAlignment.Left => padding + step * alignment.Indent,
            HorizontalAlignment.Right => width + 2 - padding - step * alignment.Indent - wide,
            _ => rises ? padding + step * alignment.Indent : width + 2 - padding - step * alignment.Indent - wide,
        };
    }

    /// <summary>
    /// The side a turned text stands at. Aligned generally, and slanted also justified or distributed, it is the left for
    /// a slanted one that rises and a quarter turn that falls, else the right; one that fills its cell is there once, at the
    /// left where it rises. On a sheet from right to left it is the other one for some: for a line alone that is a quarter
    /// turn or slanted and aligned generally; for one that wraps where it is distributed up and down and else aligned
    /// generally, or slanted with an alignment of its own and no number (r-turned).
    /// </summary>
    HorizontalAlignment Side(CellAlignment alignment, bool wraps, bool number, int degrees)
    {
        var (side, quarter) = (alignment.Horizontal, Math.Abs(degrees) == 90);
        if (side == HorizontalAlignment.Fill)
            return degrees > 0 ? HorizontalAlignment.Left : HorizontalAlignment.Right;
        var general = side == HorizontalAlignment.General;
        if (general || !quarter && side is HorizontalAlignment.Justify or HorizontalAlignment.Distributed)
            side = degrees is > 0 and < 90 or -90 ? HorizontalAlignment.Left : HorizontalAlignment.Right;
        var other = !wraps ? quarter || general : general ? alignment.Vertical == VerticalAlignment.Distributed : !quarter && !number;
        return other ? Across(side) : side;
    }

    /// <summary>How much less than the padding the margin at the right of turned texts is.</summary>
    protected virtual int TurnedLess => 2;

    /// <summary>
    /// The top and the bottom the box of a turned text keeps to in a cell, by the turn's sine: 5 pixels less than its
    /// padding for a quarter turn, from 5 pixels below the cell's top to 2 below its bottom.
    /// </summary>
    protected virtual (double Top, double Bottom) TurnedRoom(double rowTop, double rowBottom, int padding, double sin)
    {
        var margin = Math.Floor((padding - 5) * sin + 1e-9);
        return (rowTop + margin + 5, rowBottom + 2 - margin);
    }

    /// <summary>What a line that a zoom makes higher or lower than its font's leaves above the letters of a turned text and below them.</summary>
    protected virtual (int Over, int Under) TurnedSpare(List<Laid> laid, int line) => (0, line - laid.Max(l => device.ZoomedLine(l.Run.Font)));

    /// <summary>Whether what a falling text takes across and down is rounded on its own, as it is for the small letters of the screen.</summary>
    protected virtual bool WholeTurns(List<Laid> laid) => false;

    /// <summary>A run with the font its turned letters are drawn in, which is laid out with its own.</summary>
    protected virtual Laid TurnedLetters(Laid laid) => laid;

    /// <summary>The font whose metrics turned letters stand by.</summary>
    protected virtual FontData TurnedFont(Laid laid) => Resolved(laid.Run.Font).Data;

    /// <summary>How much more room at the right a turned text centred across a selection is taken to have.</summary>
    protected virtual int AcrossMore => 5;

    /// <summary>
    /// How far below its top left corner the baseline of a turned text begins. Windows takes another ascent for turned
    /// fonts, measured at 12 sizes for five fonts: for quarter turns that of their upright letters, a 64th of the size and
    /// a pixel more, for the others the highest glyph's top and a 72nd of the size.
    /// </summary>
    protected virtual int TurnedAscent(Laid laid, int degrees)
    {
        var font = TurnedFont(laid);
        return Math.Abs(degrees) == 90 ? (int)Math.Floor(laid.Pixels * (font.WinAscent + 1 / 64.0)) + 1 : (int)Math.Floor(laid.Pixels * (font.Highest + 1 / 72.0));
    }

    /// <summary>
    /// Draws the characters of a text below one another, each in the middle of a column as wide as a line of its font is
    /// high. A text that wraps is broken as lines are, each character as long as the others: into columns of as many as the
    /// cell is high for, from left to right, justified and distributed ones spread over the cell; justified, they begin at
    /// its top, distributed, each stands in the middle.
    /// </summary>
    /// <param name="ahead">The characters before a line feed that does not break the text: no others are there (r-turned).</param>
    void Stacked(List<Laid> characters, bool wraps, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding, int indent, int ahead, bool merged)
    {
        var (cellTop, cellBottom) = (rowTop, rowBottom);
        rowBottom += Math.Min(0, Spare(merged));
        for (var k = 0; k < characters.Count && ahead > 0; k++)
        {
            ahead -= characters[k].Run.Text.Length;
            if (ahead <= 0)
                characters = characters.GetRange(0, k + 1);
        }
        // An indent moves the characters from the edge they stand at, up or down; in the middle it only leaves the columns
        // of those that wrap less room.
        var inner = vertical == VerticalAlignment.Center ? 2 * indent : 0;
        rowTop += vertical is VerticalAlignment.Top or VerticalAlignment.Justify or VerticalAlignment.Distributed ? indent : 0;
        rowBottom -= vertical is VerticalAlignment.Bottom or VerticalAlignment.Justify or VerticalAlignment.Distributed ? indent : 0;
        var wide = characters.Max(c => device.LineHeight(c.Run.Font));
        var columns = new List<List<Laid>> { characters };
        if (wraps)
        {
            var high = characters.Max(c => device.StackedLine(c.Run.Font).Height);
            var most = Math.Max(1, (int)Math.Floor((rowBottom - rowTop - inner - StackedSpare(vertical)) / high));
            var text = string.Concat(characters.Select(c => c.Run.Text));
            // Where each character's text begins; every one is as long as the others.
            var (at, from) = (new int[text.Length], 0);
            var ones = new int[text.Length];
            for (var k = 0; k < characters.Count; k++)
            {
                (at[from], ones[from]) = (k, 1);
                from += characters[k].Run.Text.Length;
            }
            // From right to left the spaces at the end of a column count: one after a word as long as a column takes one of
            // its own (r-stacked).
            columns = TextLines.Break([new TextSpan(text, characters[0].Widths, 0, ones)], most, flow.FromRight)
                .ConvertAll(l => l.Pieces.Count == 0 ? [] : characters.GetRange(at[l.Pieces[0].Start], l.Width + (flow.FromRight ? l.After : 0)));
        }
        var room = cellRight - cellLeft - 2 * padding + Slack;
        var block = columns.Count * wide;
        if (flow.FromRight)
            (cellLeft, cellRight) = (cellLeft - Slack, cellRight - Slack);
        var left = horizontal switch
        {
            HorizontalAlignment.Distributed when columns.Count == 1 => StackedMiddle(cellLeft, cellRight, block),
            HorizontalAlignment.Left or HorizontalAlignment.Justify or HorizontalAlignment.Distributed or HorizontalAlignment.Fill => cellLeft + padding,
            HorizontalAlignment.Right => cellLeft + padding + room - block,
            _ => StackedMiddle(cellLeft, cellRight, block + (horizontal == HorizontalAlignment.CenterContinuous ? -AcrossMore : 0)),
        };
        var gaps = columns.Count - 1;
        var free = horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed && gaps > 0 ? (int)(room - block) : 0;
        var drawn = new List<SceneItem>();
        for (var k = 0; k < columns.Count; k++)
        {
            if (columns[k].Count == 0)
                continue;
            var stretch = wraps && (vertical == VerticalAlignment.Distributed || vertical == VerticalAlignment.Justify && k < gaps);
            var baselines = StackedBaselines(columns[k], stretch, vertical, rowTop, rowBottom);
            // What is left between spread columns is shared out, the last ones taking a pixel more.
            var x = left + k * wide + (free > 0 ? k * (free / gaps) + Math.Max(0, k - gaps + free % gaps) : 0);
            for (var c = 0; c < baselines.Length; c++)
            {
                var character = columns[k][c];
                Draw(character, character.Run.Text, x + Math.Floor((wide - character.Advance) / 2.0), baselines[c], null, drawn);
            }
        }
        var (clipTop, clipBottom) = device.OnPaper && horizontal != HorizontalAlignment.Fill ? (ys[0], ys[rows.Length]) : (cellTop, cellBottom);
        items.Add(new ClipItem((cellLeft + (flow.FromRight ? Slack : 0)) * Pt, clipTop * Pt, (cellRight - cellLeft) * Pt, (clipBottom - clipTop) * Pt, drawn));
    }

    /// <summary>
    /// Draws the characters of a text below one another in a file of another program, those of all its paragraphs in one column (measured with
    /// LibreOffice 26.8): it is a tenth wider than its widest letter, and what finds no room in the cell is cut. In the middle it stands further
    /// left by the mean of the paddings, at the right by both of them, as if they had been taken twice.
    /// </summary>
    void Column(List<Laid> characters, HorizontalAlignment horizontal, VerticalAlignment vertical, in Printing.SaidRoom room, double cellLeft, double cellRight, double rowTop, double rowBottom)
    {
        var points = device.FontPixels(720) / 720.0;
        var half = characters.Max(c => c.Advance) * 0.55;
        var middle = horizontal switch
        {
            HorizontalAlignment.Right => cellRight - (room.Left + 2 * room.Right) * points - half,
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => (cellLeft + cellRight - (room.Left + room.Right) * points) / 2,
            _ => cellLeft + room.Left * points + half,
        };
        var high = characters.Sum(c => Vertical(c.Run.Font).Ascent + Vertical(c.Run.Font).Descent);
        var y = vertical switch
        {
            VerticalAlignment.Bottom => rowBottom - room.Bottom * points - high,
            VerticalAlignment.Center => (rowTop + room.Top * points + rowBottom - room.Bottom * points - high) / 2,
            _ => rowTop + room.Top * points,
        };
        var drawn = new List<SceneItem>();
        foreach (var character in characters)
        {
            var font = Vertical(character.Run.Font);
            if (y < rowBottom && y + font.Ascent + font.Descent > rowTop)
                Draw(character, character.Run.Text, middle - character.Advance / 2.0, y + font.Ascent, null, drawn);
            y += font.Ascent + font.Descent;
        }
        items.Add(new ClipItem(cellLeft * Pt, rowTop * Pt, (cellRight - cellLeft) * Pt, (rowBottom - rowTop) * Pt, drawn));
    }

    /// <summary>What the columns of stacked characters leave free of a cell's height by their vertical alignment: in the middle and at the bottom a pixel.</summary>
    protected virtual int StackedSpare(VerticalAlignment vertical) => vertical is VerticalAlignment.Center or VerticalAlignment.Bottom ? 1 : 0;

    /// <summary>Where columns of stacked characters begin in the middle of a cell.</summary>
    protected virtual double StackedMiddle(double cellLeft, double cellRight, double block) => cellLeft + Math.Truncate((cellRight - cellLeft + Slack - block) / 2);

    /// <summary>
    /// The baselines of the characters of a column, not cut at the row's edges (c-rotate's F1:F3): from the top those of
    /// lines of one character; in the middle and at the bottom as much lower as the column leaves of the cell. In one that
    /// is stretched the spaces between its words take what it leaves.
    /// </summary>
    protected virtual double[] StackedBaselines(List<Laid> column, bool stretch, VerticalAlignment vertical, double rowTop, double rowBottom)
    {
        var lines = column.ConvertAll(c => device.StackedLine(c.Run.Font));
        var at = Baselines(lines, VerticalAlignment.Top, rowTop, rowBottom, null, false);
        var free = rowBottom - rowTop - lines.Sum(l => l.Height);
        if (stretch && Widened(column, at, (int)free))
            return at;
        var by = vertical switch
        {
            VerticalAlignment.Bottom => rowBottom - lines[^1].Last - 2 - at[^1],
            VerticalAlignment.Center => Math.Truncate((free - 1) / 2),
            VerticalAlignment.Distributed => Math.Truncate((free + 1) / 2),
            _ => 0,
        };
        return Array.ConvertAll(at, y => y + by);
    }

    /// <summary>Moves the characters of a column on by what the spaces before them take of the room left; false for one without a space.</summary>
    protected static bool Widened(List<Laid> column, double[] at, int free)
    {
        var spaces = column.Count(c => c.Run.Text == " ");
        if (spaces == 0)
            return false;
        for (var (k, n) = (0, 0); k < at.Length; k++)
        {
            at[k] += Share(n, spaces, Math.Max(0, free));
            n += column[k].Run.Text == " " ? 1 : 0;
        }
        return true;
    }
}
