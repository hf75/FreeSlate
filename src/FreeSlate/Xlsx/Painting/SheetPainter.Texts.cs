using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The cells' texts as Excel prints them, measured in its PDFs at 600 pixels per inch (tests/corpus/xlsx/print/c-fonts,
/// c-rich, c-halign, c-valign, c-wrap, c-overflow and the print-metrics workbooks of fonts at sizes):
/// <list type="bullet">
/// <item>A text keeps 4 pixels and a quarter of its font's widest digit (rounded up) from the left and right edges of
/// its cell; centred, it stands 4 pixels right of the middle. Its characters are as wide as the printer's font makes
/// them, in whole pixels, and a slanted font's text takes a fifth of the font's ascent more at its end.</item>
/// <item>At the top, a baseline stands 4 pixels, the font's leading and its ascent below the cell's top. At the bottom,
/// the texts of a row share their baseline, as far above the row's bottom as the font of the row that needs it most
/// stands its baseline above its own default row's bottom: that row's height less the font's ascent, its leading and
/// 3 pixels. In the middle, a text stands between the two, by its own font.</item>
/// <item>A text wider than its cell flows over the empty cells beside it, to the right where it is aligned left, to
/// the left where it is aligned right, to both sides where it is centred, over their gridlines and borders, also
/// from cells beside the page; it is cut where a cell holds something.</item>
/// <item>A text that wraps breaks after the spaces where its next word would reach into the padding at the right, inside
/// a word too long for a line; its lines are a default row of its font apart, centred and right-aligned within the
/// padding less 2 pixels at the right. At the bottom its last line stands a pixel higher than a line alone; justified or
/// distributed up and down, the lines spread from the top's baseline to 4 pixels and the font's descent above the bottom.
/// Justified, the spaces of its lines but the last widen to fill the room; distributed, those of all lines.</item>
/// <item>Underlines lie where the font's own metrics put them, a double underline a line's width above and below that;
/// accounting underlines lie at the font's descent, under the whole cell for texts. Superscripts and subscripts print
/// at two thirds of the size, half the size higher or a fifth lower.</item>
/// </list>
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>
    /// A run laid out: its font at the size it prints, and its width with what a slanted font takes more; the widths of its
    /// characters one by one where they join or combine.
    /// </summary>
    protected sealed record Laid(RichTextRun Run, string Family, int Pixels, ResolvedFont Resolved, FontWidths Widths, int Advance, int Lean, int[]? Advances = null)
    {
        public int Width => Advance + Lean;

        /// <summary>How wide each of some of its characters is.</summary>
        public int[] WidthsOf(int start, int length)
        {
            if (Advances is { } own)
                return own[start..(start + length)];
            var (text, widths) = (Run.Text, new int[length]);
            for (var k = 0; k < length; k++)
            {
                if (char.IsHighSurrogate(text[start + k]) && k + 1 < length)
                    widths[k++] = Widths.Width(char.ConvertToUtf32(text[start + k - 1], text[start + k]));
                else
                    widths[k] = Widths.Width(text[start + k]);
            }
            return widths;
        }
    }

    // ---------------------------------------------------------------- how texts stand, on the printer unless a painter says otherwise

    /// <summary>The room for texts between two lines at the left and right of cells: on the printer from line to line.</summary>
    protected virtual (double From, double To) Room(double from, double to) => (from, to);

    /// <summary>Where a line between columns stands: on a sheet from right to left as far from the right as it was laid out from the left.</summary>
    protected virtual double Turned(double line) => flow.X(line);

    /// <summary>The lines left and right of cells, of the one before them and the one behind them.</summary>
    (double Left, double Right) Turned(double before, double behind) => flow.FromRight ? (Turned(behind), Turned(before)) : (before, behind);

    (double Left, double Right) Turned((double Before, double Behind) lines) => Turned(lines.Before, lines.Behind);

    /// <summary>How far the lines around a cell reach into the room of its text.</summary>
    protected virtual int Inset => 4;

    /// <summary>What the line before a cell adds to the room of texts that are fitted into it, on a sheet from right to left.</summary>
    protected virtual int Beside => 0;

    /// <summary>The half of the room beside a centred text that stands at its left.</summary>
    protected virtual double Half(double room) => Math.Floor(room / 2);

    /// <summary>How far the lines of a wrapped text may reach into the padding at the right.</summary>
    protected virtual int Slack => 2;

    /// <summary>
    /// Whether a text shrunk to fit takes ever smaller sizes until it does and keeps its padding; the printer takes the
    /// size its width calls for, and that size's padding.
    /// </summary>
    protected virtual bool ShrinksUntilItFits => false;

    /// <summary>The room a text keeps at the left and right: what the lines take and a quarter of its font's widest digit, rounded up.</summary>
    int Padding(Laid own) => Inset + (own.Widths.DigitWidth + 3) / 4;

    /// <summary>The baselines' distances from the bottoms of the page's rows, as far as they are known.</summary>
    readonly Dictionary<int, int> rowGaps = [];

    /// <summary>The texts of the page's cells, each in its cell or over the empty cells it flows into, and those flowing in from beside the page.</summary>
    protected void Texts()
    {
        for (var i = 0; i < rows.Length; i++)
        {
            var row = rows[i];
            if (device.RowHeight(row) == 0 || sheet.Cells.Row(row) is not { Count: > 0 } line)
                continue;
            for (var j = 0; j < columns.Length; j++)
            {
                var column = columns[j];
                if (device.ColumnWidth(column) == 0)
                    continue;
                var merged = Merge(i, j);
                if (merged is { } m && (m.Row != row || m.Column != column))
                    continue;
                Cell(i, column, j, merged);
            }
            if (Apart)
                continue;
            // The nearest cells left and right of the page that hold something, whose texts may flow into it.
            int left = -1, right = int.MaxValue;
            for (var k = 0; k < line.Count; k++)
            {
                ref readonly var cell = ref line.Cells[k];
                if (cell.Kind == ValueKind.Empty)
                    continue;
                if (cell.Column < columns[0])
                    left = Math.Max(left, cell.Column);
                else if (cell.Column > columns[^1])
                    right = Math.Min(right, cell.Column);
            }
            if (left >= 0)
                Cell(i, left, -1, null);
            if (right < int.MaxValue)
                Cell(i, right, -1, null);
        }
    }

    /// <summary>The page's index of a sheet column, -1 for one not on the page.</summary>
    int PageColumn(int column)
    {
        var j = Array.BinarySearch(columns, column);
        return j >= 0 ? j : -1;
    }

    /// <summary>Where a sheet column begins on the page, also for columns beside it; NaN for one between print titles and the page's columns.</summary>
    double X(int column)
    {
        var j = PageColumn(column);
        if (j >= 0)
            return xs[j];
        if (column < columns[0])
        {
            double x = xs[0];
            for (var c = column; c < columns[0]; c++)
                x -= device.ColumnWidth(c);
            return x;
        }
        if (column > columns[^1])
        {
            double x = xs[columns.Length];
            for (var c = columns[^1] + 1; c < column; c++)
                x += device.ColumnWidth(c);
            return x;
        }
        return double.NaN;
    }

    /// <summary>The lines before and behind a sheet column; NaN for one between print titles and the page's columns.</summary>
    (double Before, double Behind) Lines(int column)
    {
        var j = PageColumn(column);
        return j >= 0 ? (xs[j], xs[j + 1]) : X(column) is var x ? (x, x + device.ColumnWidth(column)) : default;
    }

    /// <summary>
    /// Whether a text that flows on may flow into the next column, a step away: it ends with the part's columns, and where
    /// print titles end and the page's columns begin, as the columns between them do not print.
    /// </summary>
    bool Open(int next, int step) => (step > 0 ? next <= columns[^1] : next >= columns[0])
        && ((step > 0 ? next < columns[0] : next > columns[^1]) || PageColumn(next) >= 0);

    /// <summary>Whether a cell in row i of the page holds nothing a text could not flow over: no value, no part of merged cells.</summary>
    bool EmptyAt(int i, int column)
    {
        var row = rows[i];
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        if (!Unsafe.IsNullRef(in cell) && cell.Kind != ValueKind.Empty)
            return false;
        var j = PageColumn(column);
        if (j >= 0)
            return Merge(i, j) == null;
        foreach (var range in sheet.MergedRanges)
        {
            if (range.Contains(row, column))
                return false;
        }
        return true;
    }

    /// <summary>The text of a cell in row i of the page; j is its column's index on the page, -1 for a cell beside the page.</summary>
    void Cell(int i, int column, int j, RangeRef? merged)
    {
        var row = rows[i];
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || cell.Kind == ValueKind.Empty)
            return;
        var kind = cell.Kind;
        if (j < 0)
        {
            foreach (var spanned in sheet.MergedRanges)
            {
                if (spanned.Contains(row, column))
                    return;
            }
        }
        var text = device.Formulas ? device.Written(row, column) : device.Text(row, column);
        if (text.Length == 0)
            return;
        var format = (j >= 0 ? Format(i, j) : null) ?? Style(row, column);
        // Where a sheet shows its formulas all but entered texts stand in one line at the left of the bottom, whatever their
        // format says, and no text flows out of its cell (measured).
        var alignment = format.Alignment;
        if (device.Formulas && (cell.HasFormula || kind != ValueKind.Text))
            alignment = alignment with { Horizontal = HorizontalAlignment.Left, Vertical = VerticalAlignment.Bottom, WrapText = false, ShrinkToFit = false, TextRotation = 0, Indent = 0 };
        var reading = Reading.Of(text, alignment);
        var font = format.Font;
        var runs = Runs(row, column, text, font, out var rich);
        var wraps = alignment.WrapText || alignment.Horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed
            || alignment.Vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed;
        // A line feed in a text that does not wrap shows nothing and takes no room (r-order).
        if (!wraps && text.AsSpan().ContainsAny('\n', '\r'))
            runs = runs.ConvertAll(r => r with { Text = r.Text.Replace("\n", "", StringComparison.Ordinal).Replace("\r", "", StringComparison.Ordinal) });
        var laid = runs.Count == 1 && MissingGlyphs.None(text) ? [Lay(runs[0])] : LayAll(runs);
        var horizontal = alignment.Horizontal;
        if (horizontal == HorizontalAlignment.General)
            horizontal = kind switch
            {
                ValueKind.Number => HorizontalAlignment.Right,
                ValueKind.Logical or ValueKind.Error => HorizontalAlignment.Center,
                _ => reading.RightLetter ? HorizontalAlignment.Right : HorizontalAlignment.Left,
            };
        // The cell's room: its column, or the columns and rows it is merged across, as far as they are on the page.
        var (before, behind) = Lines(column);
        var (rowTop, rowBottom) = (ys[i], ys[i + 1]);
        if (double.IsNaN(before))
            return;
        if (merged is { } range && j >= 0)
        {
            var (lastColumn, lastRow) = (j, i);
            while (lastColumn + 1 < columns.Length && Merge(i, lastColumn + 1) == range)
                lastColumn++;
            while (lastRow + 1 < rows.Length && Merge(lastRow + 1, j) == range)
                lastRow++;
            (behind, rowBottom) = (xs[lastColumn + 1], ys[lastRow + 1]);
        }
        // A text centred across the selection takes the empty cells behind it that are centred so too.
        if (horizontal == HorizontalAlignment.CenterContinuous && merged == null && j >= 0)
        {
            var k = j;
            while (k + 1 < columns.Length && columns[k + 1] == columns[k] + 1 && EmptyAt(i, columns[k + 1])
                   && Format(i, k + 1)?.Alignment.Horizontal == HorizontalAlignment.CenterContinuous)
            {
                k++;
                Cross(i, k);
            }
            behind = xs[k + 1];
        }
        var (cellLeft, cellRight) = Turned(before, behind);
        (cellLeft, cellRight) = Room(cellLeft, cellRight);
        (rowTop, rowBottom) = Room(rowTop, rowBottom);
        // The padding goes by the cell's own font as it prints (a superscript's smaller one).
        var own = Lay(new RichTextRun("", font));
        var padding = Padding(own);
        var indent = alignment.Indent > 0 ? alignment.Indent * device.IndentStep : 0;
        // A pivot table's label keeps room for the button before it. In merged cells the button stands at the left, and
        // the text in what is left of them; else a text that is centred or at the right stays, and the button beside it.
        var label = device.Labels.Find(row, column);
        var shift = 0;
        if (label != null && horizontal is not (HorizontalAlignment.Right or HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous))
            indent = ButtonBeside(padding).Indent(label.Value, indent);
        else if (label != null && merged != null)
            shift = ButtonBeside(padding).Room;
        var vertical = alignment.Vertical;
        if (alignment.TextRotation == 255)
        {
            // Stacked: a character a line, centred unless aligned otherwise.
            var stacked = new List<Laid>();
            foreach (var piece in laid)
            {
                var chars = piece.Run.Text;
                for (var k = 0; k < chars.Length; k++)
                {
                    var length = char.IsHighSurrogate(chars[k]) && k + 1 < chars.Length ? 2 : 1;
                    stacked.Add(Lay(piece.Run with { Text = chars.Substring(k, length) }, piece.Pixels, piece.Family));
                    k += length - 1;
                }
            }
            if (stacked.Count > 0)
                Stacked(stacked, alignment.Horizontal == HorizontalAlignment.General ? HorizontalAlignment.Center : Across(horizontal), vertical,
                    cellLeft, cellRight, rowTop, rowBottom, padding, indent);
            return;
        }
        if (alignment.TextRotation is > 0 and <= 180)
        {
            var degrees = alignment.TextRotation <= 90 ? alignment.TextRotation : 90 - alignment.TextRotation;
            var side = alignment.Horizontal;
            if (side == HorizontalAlignment.General)
                side = degrees is > 0 and < 90 or -90 ? HorizontalAlignment.Left : HorizontalAlignment.Right;
            // On a sheet from right to left a text that rises falls and the other way round, at the side it has on any other;
            // a quarter turn stays as it is, but at the other side (c-rotate and screen turned round).
            if (Math.Abs(degrees) == 90)
                side = Across(side);
            else
                degrees *= flow.Step;
            Rotated(laid, reading, degrees, side, vertical, cellLeft, cellRight, rowTop, rowBottom, padding);
            return;
        }
        if (alignment.TextRotation == 0 && wraps)
        {
            Wrapped(laid, reading, horizontal, vertical, cellLeft, cellRight, rowTop, rowBottom, padding, indent, label: label, shift: shift, shared: RowGap(i), merged: merged != null);
            return;
        }
        var width = laid.Sum(l => l.Width);
        // On a sheet from right to left a text that fills its cell or is shrunk into it has a pixel more, that of the line
        // before it.
        var free = (int)(cellRight - cellLeft) - 2 * padding + Beside;
        // Filling, the text repeats as often as it fits within the padding (c-halign's fourth row), at the right where it
        // reads from right to left; from right to left one that fits only once stands at the right, whatever it reads.
        if (horizontal == HorizontalAlignment.Fill && width > 0)
        {
            var times = Math.Max(1, free / width);
            // Letters that join do so from one of them to the next.
            if (laid is [{ Advances: not null, Lean: 0 } joined])
                laid = [Lay(joined.Run with { Text = string.Concat(Enumerable.Repeat(joined.Run.Text, times)) }, joined.Pixels, joined.Family)];
            else
                laid = [.. Enumerable.Repeat(laid, times).SelectMany(l => l)];
            width = laid.Sum(l => l.Width);
            if (times == 1 ? flow.FromRight : reading.FromRight)
                horizontal = HorizontalAlignment.Right;
        }
        // Shrunk to fit, the text takes a smaller size that fits within the padding, and the padding of that size
        // (c-wrap's A3 and B3).
        if (alignment.ShrinkToFit && width > free)
        {
            var (room, full) = (free - Slack, width);
            var whole = laid;
            for (var less = 0; ; less++)
            {
                laid = [.. whole.Select(l => Lay(l.Run, Math.Max(1, (int)((long)l.Pixels * room / full) - less), l.Family, l.Lean > 0))];
                width = laid.Sum(l => l.Width);
                if (!ShrinksUntilItFits || width <= room || laid.All(l => l.Pixels == 1))
                    break;
            }
            if (!ShrinksUntilItFits)
                padding = Padding(Lay(own.Run, Math.Max(1, (int)((long)own.Pixels * room / full))));
        }
        var (leaning, off) = Leaning(laid);
        var placed = width - leaning;
        double x = horizontal switch
        {
            HorizontalAlignment.Right => cellRight - padding - placed - indent + (flow.FromRight ? 0 : off),
            // An indent moves a centred text to the left (c-halign); from right to left it is laid out from the other side.
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous when flow.FromRight => cellRight - Half(cellRight - cellLeft - shift - placed) - Inset - placed + indent + off / 2,
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => cellLeft + shift + Half(cellRight - cellLeft - shift - placed) + Inset - indent + off / 2,
            // An icon of an icon set stands before a text at the left (f-icons' I3).
            _ => cellLeft + padding + indent + (j >= 0 && icons[i, j] != null ? IconSize(font) : 0) + (flow.FromRight ? off : 0),
        };
        // A text too wide for its cell flows over the empty cells beside it, over their gridlines and borders too.
        var (clipLeft, clipRight) = (cellLeft, cellRight);
        // Where Excel takes the text for no wider than its cell, it does not cut what reaches out of it.
        if (leaning > 0 && placed <= free)
            (clipLeft, clipRight) = (Math.Min(clipLeft, x), Math.Max(clipRight, x + width));
        else if (kind == ValueKind.Text && merged == null && !device.Formulas && !alignment.ShrinkToFit && alignment.TextRotation == 0 && (device.OnPaper || !format.PivotButton)
            && horizontal is HorizontalAlignment.Left or HorizontalAlignment.Right or HorizontalAlignment.Center)
        {
            if (x + width > cellRight - padding && horizontal != HorizontalAlignment.Right)
            {
                for (var (c, step) = (column, flow.Step); Open(c + step, step) && EmptyAt(i, c + step) && x + width > clipRight - padding; c += step)
                    clipRight = Turned(Entered(c, step)).Right;
            }
            if (x < cellLeft + padding && horizontal != HorizontalAlignment.Left)
            {
                for (var (c, step) = (column, -flow.Step); Open(c + step, step) && EmptyAt(i, c + step) && x < clipLeft + padding; c += step)
                    clipLeft = Turned(Entered(c, step)).Left;
            }
        }
        // The lines of the column a text flows into from another a step away, their edge no longer drawn.
        (double Before, double Behind) Entered(int from, int step)
        {
            if (PageColumn(Math.Max(from, from + step)) is var edge and > 0 && PageColumn(Math.Min(from, from + step)) >= 0)
                Cross(i, edge);
            return Lines(from + step);
        }
        var (partLeft, partRight) = Turned(xs[0], xs[columns.Length]);
        (clipLeft, clipRight) = (Math.Max(clipLeft, partLeft), Math.Min(clipRight, partRight));
        if (clipRight <= clipLeft)
            return;
        // A text in runs stands as a line of one that wraps does. In merged cells the baseline is that of the first row, but
        // no lower than the text's own font has it.
        var baseline = rich ? Baselines([device.LineOf(laid.Select(l => l.Run.Font))], vertical, rowTop, rowBottom, RowGap(i), merged != null)[0]
            : vertical switch
            {
                VerticalAlignment.Top => rowTop + Above(font),
                VerticalAlignment.Center => Middle(font, rowTop, rowBottom, merged != null),
                _ => rowBottom - (merged == null ? RowGap(i) : Math.Max(RowGap(i), Gap(font))),
            };
        var drawn = new List<SceneItem>();
        Button(label, font, padding, shift > 0 ? cellLeft + padding + shift : x, baseline, drawn);
        Draw(laid, reading, x, baseline, kind == ValueKind.Text ? (cellLeft + padding, cellRight - AccountingEnd(padding)) : null, drawn);
        items.Add(new ClipItem(clipLeft * Pt, rowTop * Pt, (clipRight - clipLeft) * Pt, (rowBottom - rowTop) * Pt, drawn));
    }

    /// <summary>Draws the runs of a text in one line from a point on.</summary>
    void Draw(List<Laid> laid, Reading reading, double x, double baseline, (double From, double To)? across, List<SceneItem> drawn)
    {
        if (!reading.Plain)
        {
            Draw(Parts(laid.ConvertAll(l => (l, 0, l.Run.Text.Length)), reading.FromRight), x, baseline, across, drawn);
            return;
        }
        foreach (var piece in laid)
        {
            Draw(piece, piece.Run.Text, x, baseline, across, drawn);
            x += piece.Width;
        }
    }

    /// <summary>
    /// What the slanted runs before others make a text in several runs wider than Excel takes it for, and how far that
    /// moves it (rich): Excel measures such a text without their leans, looks how many of its characters fit into so much
    /// and puts the text as far on as the others and those leans leave: at the right the whole of it, "Slanted" and
    /// " plain" the width of the last n less the lean, so that the text reaches out of its cell; in the middle half of it,
    /// rounded down. On a sheet from right to left the same comes to a text at the left. Excel begins with it when the
    /// first such sheet is shown and then does it to every sheet until it is closed; here only those sheets have it.
    /// </summary>
    (int Leaning, int Off) Leaning(List<Laid> laid)
    {
        if (laid.Count == 1 || !flow.FromRight)
            return default;
        var last = laid.FindLastIndex(l => l.Run.Text.Length > 0);
        var leaning = 0;
        for (var k = 0; k < last; k++)
            leaning += laid[k].Run.Text.Length > 0 ? laid[k].Lean : 0;
        var lost = 0;
        for (var k = last; k >= 0 && lost < leaning; k--)
        {
            var (text, widths) = (laid[k].Run.Text, laid[k].Widths);
            for (var end = text.Length; end > 0 && lost < leaning;)
            {
                var length = char.IsLowSurrogate(text[end - 1]) && end > 1 ? 2 : 1;
                lost += widths.Width(text.AsSpan(end - length, length));
                end -= length;
            }
        }
        return (leaning, Math.Max(0, lost - leaning));
    }

    /// <summary>The side an upright text aligned to one stands at: on a sheet from right to left, unlike a text lying as usual, at the other.</summary>
    HorizontalAlignment Across(HorizontalAlignment side) => !flow.FromRight ? side
        : side switch { HorizontalAlignment.Left => HorizontalAlignment.Right, HorizontalAlignment.Right => HorizontalAlignment.Left, _ => side };

    /// <summary>The button of a pivot table's label before its text, in the middle of a line of the text's font.</summary>
    void Button(PivotLabel? label, CellFont font, int padding, double x, double baseline, List<SceneItem> drawn)
    {
        if (label is not { Button: true } shown || device.OnPaper && !shown.Printed)
            return;
        var button = ButtonBeside(padding);
        PivotButton(x - button.After - button.Size, ButtonTop(font, baseline, button.Size), button.Size, shown.Closed, drawn);
    }

    PivotButton ButtonBeside(int padding) => device.OnPaper ? device.PivotButton : device.PivotButton.Beside(padding);

    /// <summary>Where a button begins that stands in the middle of a line of a font.</summary>
    double ButtonTop(CellFont font, double baseline, int size)
    {
        // The half pixel left goes below the button where the sheet is drawn at most at its own size, else above it.
        var room = LineHeight(font) - size;
        return baseline + Gap(font) - LineHeight(font) + (device.OnPaper ? Math.Floor(room / 2.0) : device.Percent <= 100 ? 1 + Math.Floor(room / 2.0) : 1 + Math.Ceiling(room / 2.0));
    }

    /// <summary>Draws the button that opens or closes an item of a pivot table: on paper a gray square in a frame of a pixel with a black sign.</summary>
    protected virtual void PivotButton(double x, double y, int size, bool closed, List<SceneItem> drawn)
    {
        Framed(x, y, size, closed, Ink, Ink, Ink, new(0.89, 0.89, 0.89), new(0.89, 0.89, 0.89), drawn);
    }

    /// <summary>
    /// A square with a minus or a plus in it, its frame a pixel wide without corners, darker at the right and bottom; the
    /// sign keeps an eighth of the room inside from the frame.
    /// </summary>
    protected void Framed(double x, double y, int size, bool plus, RgbColor light, RgbColor dark, RgbColor sign, RgbColor from, RgbColor to, List<SceneItem> drawn)
    {
        void Put(double left, double top, double width, double height, RgbColor color) =>
            drawn.Add(new RectItem(left * Pt, top * Pt, width * Pt, height * Pt, color));
        var inner = size - 2;
        if (from == to)
            Put(x + 1, y + 1, inner, inner, from);
        else
        {
            for (var i = 0; i < inner; i++)
            {
                var share = inner > 1 ? i / (inner - 1.0) : 0;
                Put(x + 1, y + 1 + i, inner, 1, new(from.R + (to.R - from.R) * share, from.G + (to.G - from.G) * share, from.B + (to.B - from.B) * share));
            }
        }
        Put(x + 1, y, inner, 1, light);
        Put(x, y + 1, 1, inner, light);
        Put(x + size - 1, y + 1, 1, inner, dark);
        Put(x + 1, y + size - 1, inner, 1, dark);
        var room = Math.Max(1, (int)Math.Round(inner / 8.0));
        Put(x + 1 + room, y + size / 2, inner - 2 * room, 1, sign);
        if (plus)
            Put(x + size / 2, y + 1 + room, 1, inner - 2 * room, sign);
    }

    /// <summary>A text that wraps in its cell (c-wrap, c-valign): broken into lines and placed line by line.</summary>
    void Wrapped(List<Laid> laid, Reading reading, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding, int indent, bool stackedLines = false, PivotLabel? label = null, int shift = 0, int? shared = null, bool merged = false)
    {
        var room = (int)(cellRight - cellLeft) - 2 * padding - indent - shift;
        // On a sheet from right to left the spaces a line breaks after take their room at its end (c-wrap and c-valign turned
        // round), and so they do on any where a text does not simply go from left to right (orderwrap).
        var whole = flow.FromRight || !reading.Plain;
        var lines = TextLines.Break(laid.ConvertAll(l => new TextSpan(l.Run.Text, l.Widths, l.Lean, l.Advances)), room, whole);
        if (lines.Count == 0)
            return;
        // Each line is as high as its own runs make it, those of a text in one font a default row of it.
        var font = laid[0].Run.Font;
        var one = laid.Count == 1 ? device.LineOf([font]) : default;
        var heights = lines.Select((_, k) => laid.Count == 1 ? one : device.LineOf(TextLines.Runs(lines, k).Select(r => laid[r].Run.Font))).ToList();
        var baselines = Baselines(heights, vertical, rowTop, rowBottom, shared, merged, stackedLines);
        // Within the padding at the left and what is left of it at the right.
        var inner = (int)(cellRight - cellLeft) - 2 * padding + Slack;
        var drawn = new List<SceneItem>();
        for (var k = 0; k < lines.Count; k++)
        {
            var line = lines[k];
            var width = line.Width + (whole ? line.After : 0);
            var baseline = baselines[k];
            // A distributed text with letters from right to left leaves its last line as it is, as a justified one does; both
            // stretch the lines that end with a line feed (r-order).
            var final = k == lines.Count - 1;
            var letters = horizontal == HorizontalAlignment.Distributed && reading.Mixed && !final
                && (reading.RightLetter || ReadingOrder.First(string.Concat(line.Pieces.Select(p => laid[p.Run].Run.Text.Substring(p.Start, p.Length))), true));
            var stretch = horizontal switch
            {
                HorizontalAlignment.Distributed or HorizontalAlignment.Justify when reading.Mixed => !final && (letters || line.Spaces > 0),
                HorizontalAlignment.Distributed => line.Spaces > 0,
                HorizontalAlignment.Justify => !line.Last && line.Spaces > 0,
                _ => false,
            };
            var side = horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed && reading.Mixed
                ? final && reading.RightFirst ? HorizontalAlignment.Right : HorizontalAlignment.Left : horizontal;
            double x = side switch
            {
                _ when stretch => cellLeft + padding + indent,
                HorizontalAlignment.Right => cellRight - padding + Slack - width - indent,
                HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous or HorizontalAlignment.Distributed
                    => cellLeft + shift + padding + Half(inner - shift - width),
                _ => cellLeft + padding + indent,
            };
            if (k == 0)
                Button(label, font, padding, shift > 0 ? cellLeft + padding + shift : x, baseline, drawn);
            if (!reading.Plain && (reading.Mixed || !stretch))
            {
                Ordered(line, laid, reading, x, inner - indent, stretch, letters, baseline, drawn);
                continue;
            }
            // Stretched, the room left is shared by the spaces between words, the first ones taking a pixel more; the space
            // that takes room at a line's end has its share too.
            var extra = stretch ? Math.Max(0, inner - indent - width) : 0;
            var shares = line.Spaces + (width > line.Width ? 1 : 0);
            var spaces = 0;
            foreach (var piece in line.Pieces)
            {
                var run = laid[piece.Run];
                var text = run.Run.Text.Substring(piece.Start, piece.Length);
                if (!stretch)
                {
                    Draw(run, text, x + piece.X, baseline, null, drawn);
                    continue;
                }
                // Word by word, each space moving what follows on by its share.
                var start = 0;
                var offset = piece.X;
                for (var c = 0; c <= text.Length; c++)
                {
                    if (c < text.Length && text[c] != ' ')
                        continue;
                    if (c > start)
                        Draw(run, text[start..c], x + offset + Share(spaces, shares, extra), baseline, null, drawn);
                    if (c < text.Length)
                    {
                        offset += run.Widths.Width(text.AsSpan(start, c - start + 1));
                        spaces++;
                    }
                    start = c + 1;
                }
            }
        }
        var (clipTop, clipBottom) = stackedLines ? (ys[0], ys[rows.Length]) : (rowTop, rowBottom);
        items.Add(new ClipItem(cellLeft * Pt, clipTop * Pt, (cellRight - cellLeft) * Pt, (clipBottom - clipTop) * Pt, drawn));
    }

    /// <summary>
    /// The baselines of the lines of a text that wraps, of how high each is and how much of it lies below its baseline
    /// (lines, gaps, over): from the top one below the other; in the middle the lines that find room in the cell, the last
    /// of them perhaps in part, half of what is left above them; at the bottom those with the last as much above the
    /// baseline of the row as that stands above the line's own font's; spread over the cell, what is left shared out
    /// between them, or where nothing is left as from the top, distributed ones in a cell lower than a line as in the
    /// middle. In merged cells the last line reaches no less below its baseline than one of the default font does, and the
    /// row's baseline lies no lower than the line's own (lean, merged).
    /// </summary>
    double[] Baselines(List<(int Height, int Below, int Last)> lines, VerticalAlignment vertical, double rowTop, double rowBottom, int? shared, bool merged, bool all = false)
    {
        var at = new double[lines.Count];
        at[0] = rowTop + lines[0].Height - lines[0].Below + TopRise;
        for (var k = 1; k < at.Length; k++)
            at[k] = at[k - 1] + lines[k - 1].Below + lines[k].Height - lines[k].Below;
        var room = rowBottom - rowTop + Spare(merged);
        var total = lines.Sum(l => l.Height);
        double Move(double by)
        {
            for (var k = 0; k < at.Length; k++)
                at[k] += by;
            return by;
        }
        var spread = vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed && lines.Count > 1;
        if (spread)
        {
            for (var k = 1; k < at.Length && room > total; k++)
                at[k] += Math.Floor(k * (room - total) / (at.Length - 1));
            if (vertical == VerticalAlignment.Distributed && room < lines[0].Height)
                Move(Math.Truncate((room - lines[0].Height) / 2));
        }
        else if (vertical is not (VerticalAlignment.Top or VerticalAlignment.Justify))
        {
            // The lines the cell has room for, one of them perhaps in part (c-wrap's A1, whose last word is cut off).
            var shown = 0;
            for (total = 0; shown < lines.Count && (shown == 0 || all || total < room); shown++)
                total += lines[shown].Height;
            if (vertical is VerticalAlignment.Center or VerticalAlignment.Distributed)
                Move(Math.Truncate((room - total) / 2));
            else
            {
                var own = lines[shown - 1].Last;
                var row = merged ? Math.Max(shared ?? own, own) : shared ?? own;
                Move(rowBottom - LastLine(merged ? Math.Max(own, MergedGap) : own, row) - at[shown - 1]);
            }
        }
        return at;
    }

    /// <summary>Draws the characters of a text below one another: as lines of a wrapped text, not cut at the row's edges (c-rotate's F1:F3).</summary>
    protected virtual void Stacked(List<Laid> characters, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding, int indent) =>
        Wrapped([.. characters.Select((c, k) => k == characters.Count - 1 ? c : Lay(c.Run with { Text = c.Run.Text + "\n" }, c.Pixels, c.Family))],
            Reading.Simple, horizontal, vertical, cellLeft, cellRight, rowTop, rowBottom, padding, indent, stackedLines: true);

    /// <summary>
    /// A text turned by degrees counterclockwise, as Excel places it (measured to the pixel for four fonts at 38 angles):
    /// a box as wide and high as the text's width and its line's height make it, turned and rounded, stands in the cell
    /// with the padding at both sides and, above and below it, as much of the padding as the turn's sine leaves; the
    /// text's lowest corner, the start of its descent where it rises and else the end, touches the bottom of that box.
    /// </summary>
    void Rotated(List<Laid> laid, Reading reading, int degrees, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding)
    {
        static int Whole(double value) => (int)Math.Floor(value + 0.5);
        var width = laid.Sum(l => l.Width);
        var ascent = laid.Max(l => Vertical(l.Run.Font).Ascent);
        var height = ascent + laid.Max(l => Vertical(l.Run.Font).Descent);
        var line = laid.Max(l => device.LineHeight(l.Run.Font));
        // Where a zoom makes the line higher than its font's, the font's stands in the middle of it.
        var more = line - laid.Max(l => device.ZoomedLine(l.Run.Font));
        var (over, under) = (more / 2, more - more / 2);
        var (cos, sin) = (Math.Cos(degrees * Math.PI / 180), Math.Abs(Math.Sin(degrees * Math.PI / 180)));
        var (wide, high) = (Whole(width * cos + line * sin), Whole(width * sin + line * cos));
        var less = TurnedLess;
        var margin = Whole((padding - less.Level) * sin);
        // Where the top left corner of the text comes to lie in the box: the point it is turned about.
        var lowest = Whole(width * sin + (line - under) * cos);
        var (x, y) = degrees > 0
            ? (Whole(over * sin), lowest - Whole(height * cos))
            : (Whole(width * cos + under * sin) - Whole(width * cos - height * sin), lowest - Whole(width * sin + height * cos));
        var left = horizontal switch
        {
            HorizontalAlignment.Left => true,
            HorizontalAlignment.Right => false,
            _ => (bool?)null,
        };
        var (from, to) = (cellLeft + padding, cellRight - (padding - less.Right) - wide);
        var (top, bottom) = (rowTop + margin + Inset, rowBottom + less.Below - margin - high);
        var atX = x + left switch { true => from, false => to, null => Math.Floor((from + to) / 2) };
        var atY = y + vertical switch { VerticalAlignment.Top => top, VerticalAlignment.Bottom => bottom, _ => Math.Floor((top + bottom) / 2) };
        var drawn = new List<SceneItem>();
        Draw(laid, reading, atX, atY + laid.Max(l => TurnedAscent(l, degrees)), null, drawn);
        items.Add(new ClipItem(cellLeft * Pt, rowTop * Pt, (cellRight - cellLeft) * Pt, (rowBottom - rowTop) * Pt,
            [TransformItem.Rotation(-degrees, atX * Css, atY * Css, drawn)]));
    }

    /// <summary>
    /// How much less than the padding the margins of turned texts are: at the right, above and below (of a quarter turn),
    /// and how far below its row the bottom is that they are measured from.
    /// </summary>
    protected virtual (int Right, int Level, int Below) TurnedLess => (3, 5, 2);

    /// <summary>
    /// How far below its top left corner the baseline of a turned text begins. Windows takes another ascent for turned
    /// fonts, measured at 12 sizes for five fonts: for quarter turns that of their upright letters, for the others the
    /// highest glyph's top, a 72nd of the size more and the next whole pixel.
    /// </summary>
    protected virtual int TurnedAscent(Laid laid, int degrees)
    {
        var font = Resolved(laid.Run.Font).Data;
        return (int)Math.Floor(laid.Pixels * ((Math.Abs(degrees) == 90 ? font.WinAscent : font.Highest) + 1 / 72.0)) + 1;
    }

    /// <summary>What the first n of a line's spaces widen it by, the room shared out with the first ones taking a pixel more.</summary>
    static int Share(int n, int spaces, int extra) => spaces == 0 ? 0 : n * (extra / spaces) + Math.Min(n, extra % spaces);

    /// <summary>
    /// A run of text from a point on the main baseline, with its underlines and strike line; accounting underlines of
    /// texts reach across the cell (<paramref name="across"/>). Of a line that does not simply go from left to right it is
    /// a part.
    /// </summary>
    protected void Draw(Laid piece, string text, double x, double baseline, (double From, double To)? across, List<SceneItem> drawn, Part? part = null)
    {
        var font = piece.Run.Font;
        var data = piece.Resolved.Data;
        var pixels = piece.Pixels;
        var color = Color(font.Color, Ink);
        // Superscripts stand half the (full) size higher, subscripts a fifth lower (c-rich's A2).
        var full = font.VerticalAlign == FontVerticalAlign.Baseline ? pixels : device.FontPixels(font.Size);
        var y = font.VerticalAlign switch
        {
            FontVerticalAlign.Superscript => baseline - Raised(full),
            FontVerticalAlign.Subscript => baseline + Lowered(full),
            _ => baseline,
        };
        var advance = part?.Width ?? (text == piece.Run.Text ? piece.Advance : piece.Widths.Width(text));
        if (text.Length > 0)
            drawn.Add(part != null ? Item(part, x, y, pixels, color, font.Bold, font.Italic) : Text(text, x, y, piece.Widths, piece.Resolved, pixels, color, font.Bold, font.Italic));
        var thickness = Math.Max(1, Math.Round(data.UnderlineThickness * pixels, MidpointRounding.AwayFromZero));
        void Under(double from, double to, double top, double? thick = null)
        {
            if (to > from)
                drawn.Add(new RectItem(from * Pt, top * Pt, (to - from) * Pt, (thick ?? thickness) * Pt, color));
        }
        var under = Math.Round(data.UnderlinePosition * pixels, MidpointRounding.AwayFromZero);
        var descent = device.Vertical(data, pixels).Descent;
        var (start, end) = font.Underline is UnderlineStyle.SingleAccounting or UnderlineStyle.DoubleAccounting && across is { } cell
            ? cell : (x, x + advance);
        switch (font.Underline)
        {
            case UnderlineStyle.Single:
                Under(start, end, y + under);
                break;
            case UnderlineStyle.Double:
            {
                var (first, thick) = Doubled(under, thickness, descent, false);
                Under(start, end, y + first, thick);
                Under(start, end, y + first + 2 * thick, thick);
                break;
            }
            case UnderlineStyle.SingleAccounting:
                Under(start, end, y + descent);
                break;
            case UnderlineStyle.DoubleAccounting:
            {
                var (first, thick) = Doubled(under, thickness, descent, true);
                Under(start, end, y + first, thick);
                Under(start, end, y + first + 2 * thick, thick);
                break;
            }
        }
        if (font.Strike)
        {
            var strike = Math.Max(1, Math.Round(data.StrikeoutThickness * pixels, MidpointRounding.AwayFromZero));
            var middle = y - Math.Round(data.StrikeoutPosition * pixels, MidpointRounding.AwayFromZero);
            drawn.Add(new RectItem(x * Pt, (middle - Strike(strike)) * Pt, advance * Pt, strike * Pt, color));
        }
    }

    /// <summary>
    /// Where the upper line of a double underline lies below the baseline, and how thick both are, of where a single one
    /// lies, its thickness and the font's descent; an accounting underline lies at the descent.
    /// </summary>
    protected virtual (double First, double Thickness) Doubled(double under, double thickness, int descent, bool accounting) =>
        (accounting ? descent : under - thickness, thickness);

    /// <summary>How far a strike line begins above the place its font says.</summary>
    protected virtual double Strike(double thickness) => thickness / 2;

    /// <summary>How much higher superscripts stand than the text beside them, and how much lower subscripts, of a font's full size.</summary>
    protected virtual int Raised(int pixels) => (int)Math.Round(pixels / 2.0, MidpointRounding.AwayFromZero);

    protected virtual int Lowered(int pixels) => (int)Math.Round(pixels / 5.0, MidpointRounding.AwayFromZero);

    /// <summary>
    /// A run in its font at the size it prints: two thirds of its size for superscripts and subscripts, or as shrunk to fit;
    /// or in another family's (<paramref name="other"/>), as a piece of a run that ends elsewhere without the font's lean.
    /// </summary>
    Laid Lay(RichTextRun run, int? shrunk = null, string? other = null, bool leans = true)
    {
        var font = run.Font;
        var family = other ?? PrintMetrics.FamilyOf(font, styles);
        var pixels = shrunk ?? device.FontPixels(font.VerticalAlign == FontVerticalAlign.Baseline ? font.Size : font.Size * 2 / 3);
        var resolved = PrintMetrics.Font(family, font.Family, font.Bold, font.Italic);
        var widths = device.Widths(family, font.Family, pixels, font.Bold, font.Italic, shrunk ?? device.FontPixels(font.Size));
        var advances = ShapedWidths.Of(run.Text, resolved.Data, widths, pixels);
        return new Laid(run, family, pixels, resolved, widths, advances?.Sum() ?? widths.Width(run.Text), leans ? widths.Lean : 0, advances);
    }

    /// <summary>The runs of a text laid out, one whose font lacks some of its characters in pieces of one font each.</summary>
    List<Laid> LayAll(List<RichTextRun> runs)
    {
        var laid = new List<Laid>();
        foreach (var run in runs)
        {
            if (MissingGlyphs.Pieces(run.Text, Resolved(run.Font).Data, run.Font.Bold, run.Font.Italic) is not { } pieces)
                laid.Add(Lay(run));
            else
                laid.AddRange(pieces.Select((p, k) => Lay(run with { Text = run.Text.Substring(p.Start, p.Length) }, null, p.Family, k == pieces.Count - 1)));
        }
        return laid;
    }

    ResolvedFont Resolved(CellFont font) => PrintMetrics.Font(PrintMetrics.FamilyOf(font, styles), font.Family, font.Bold, font.Italic);

    /// <summary>
    /// How far a font's baseline stands below the top of its cell at the least: what the line above takes, the font's
    /// leading and its ascent, at its full size.
    /// </summary>
    protected virtual int Above(CellFont font)
    {
        var (ascent, _, leading) = Vertical(font);
        return Inset + ascent + leading;
    }

    /// <summary>
    /// Where the baseline of a text in one font in the middle of its cell stands: as far below where it stands at the top
    /// as half of what a line of it leaves of the cell, a cell too low for the line so much higher.
    /// </summary>
    protected virtual double Middle(CellFont font, double rowTop, double rowBottom, bool merged) =>
        rowTop + Above(font) + Scaled(Inset) - Inset + Math.Truncate((rowBottom - rowTop - device.LineOf([font]).Height) / 2);

    /// <summary>What the room for lines in a cell has beside what lies between its lines.</summary>
    protected virtual int Spare(bool merged) => 0;

    /// <summary>What a line in merged cells takes below its baseline at the least.</summary>
    protected virtual int MergedGap => device.LineOf([styles.DefaultFont]).Last;

    /// <summary>How much lower than its height says the first line of a text that wraps stands at the top of its cell.</summary>
    protected virtual int TopRise => 1;

    /// <summary>
    /// How far above the bottom of its cell the last line of a text that wraps, or that has runs, has its baseline, of how
    /// much of the line lies below it there and where the row has the baseline its texts share: as much above that as that
    /// lies above the line's own, on the printer not below it (gaps).
    /// </summary>
    protected virtual int LastLine(int own, int shared) => Math.Max(shared, 2 * shared - own);

    /// <summary>How far from the right end of a cell an accounting underline ends.</summary>
    protected virtual int AccountingEnd(int padding) => 9;

    /// <summary>A cell font's ascent, descent and leading in pixels, at its full size.</summary>
    protected (int Ascent, int Descent, int Leading) Vertical(CellFont font) => device.Vertical(Resolved(font).Data, device.FontPixels(font.Size));

    /// <summary>The height of a default row of a font as it is drawn: the lines of wrapped text are so far apart.</summary>
    int LineHeight(CellFont font) => device.LineHeight(font);

    /// <summary>
    /// How far above the bottom of a row of its own default height a font's baseline stands: the row's height less the
    /// font's ascent, its leading and 3 pixels; more for accounting underlines (c-fonts).
    /// </summary>
    int Gap(CellFont font) => device.LineOf([font]).Below;

    /// <summary>How far above the bottom of a row its texts aligned to the bottom have the baseline they share.</summary>
    int RowGap(int i)
    {
        if (!rowGaps.TryGetValue(rows[i], out var gap))
            rowGaps[rows[i]] = gap = device.RowGap(rows[i]);
        return gap;
    }

    /// <summary>The runs a cell's text prints in: those of its rich text where it shows that text, else the text in the cell's font.</summary>
    List<RichTextRun> Runs(int row, int column, string text, CellFont font, out bool rich)
    {
        if (sheet.RichText(row, column) is { } own && own.Text == text)
        {
            var runs = own.Runs(font);
            if (runs.Count > 0)
            {
                rich = true;
                return runs;
            }
        }
        rich = false;
        return [new RichTextRun(text, font)];
    }
}
