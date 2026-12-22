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
    /// <summary>A piece of a cell's text in one font: the whole text, or a run of rich text.</summary>
    internal sealed record Run(string Text, CellFont Font);

    /// <summary>A run laid out: its font at the size it prints, and its width with what a slanted font takes more.</summary>
    protected sealed record Laid(Run Run, string Family, int Pixels, ResolvedFont Resolved, FontWidths Widths, int Advance, int Lean)
    {
        public int Width => Advance + Lean;
    }

    // ---------------------------------------------------------------- how texts stand, on the printer unless a painter says otherwise

    /// <summary>The room for texts between two lines at the left and right of cells: on the printer from line to line.</summary>
    protected virtual (double From, double To) Room(double from, double to) => (from, to);

    /// <summary>How far the lines around a cell reach into the room of its text.</summary>
    protected virtual int Inset => 4;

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
        var font = format.Font;
        var runs = Runs(row, column, text, font);
        var laid = runs.Select(r => Lay(r)).ToList();
        // Where a sheet shows its formulas all but entered texts stand in one line at the left of the bottom, whatever their
        // format says, and no text flows out of its cell (measured).
        var alignment = format.Alignment;
        if (device.Formulas && (cell.HasFormula || kind != ValueKind.Text))
            alignment = alignment with { Horizontal = HorizontalAlignment.Left, Vertical = VerticalAlignment.Bottom, WrapText = false, ShrinkToFit = false, TextRotation = 0, Indent = 0 };
        var horizontal = alignment.Horizontal;
        if (horizontal == HorizontalAlignment.General)
            horizontal = kind switch
            {
                ValueKind.Number => HorizontalAlignment.Right,
                ValueKind.Logical or ValueKind.Error => HorizontalAlignment.Center,
                _ => HorizontalAlignment.Left,
            };
        // The cell's room: its column, or the columns and rows it is merged across, as far as they are on the page.
        var (cellLeft, cellRight) = j >= 0 ? (xs[j], xs[j + 1]) : (X(column), X(column + 1));
        var (rowTop, rowBottom) = (ys[i], ys[i + 1]);
        if (double.IsNaN(cellLeft) || double.IsNaN(cellRight))
            return;
        (cellLeft, cellRight) = Room(cellLeft, cellRight);
        (rowTop, rowBottom) = Room(rowTop, rowBottom);
        if (merged is { } range && j >= 0)
        {
            var (lastColumn, lastRow) = (j, i);
            while (lastColumn + 1 < columns.Length && Merge(i, lastColumn + 1) == range)
                lastColumn++;
            while (lastRow + 1 < rows.Length && Merge(lastRow + 1, j) == range)
                lastRow++;
            (cellRight, rowBottom) = (Room(0, xs[lastColumn + 1]).To, Room(0, ys[lastRow + 1]).To);
        }
        // A text centred across the selection takes the empty cells right of it that are centred so too.
        if (horizontal == HorizontalAlignment.CenterContinuous && merged == null && j >= 0)
        {
            var k = j;
            while (k + 1 < columns.Length && columns[k + 1] == columns[k] + 1 && EmptyAt(i, columns[k + 1])
                   && Format(i, k + 1)?.Alignment.Horizontal == HorizontalAlignment.CenterContinuous)
            {
                k++;
                Cross(i, k);
            }
            cellRight = Room(0, xs[k + 1]).To;
        }
        // The padding goes by the cell's own font as it prints (a superscript's smaller one).
        var own = Lay(new Run("", font));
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
                    stacked.Add(Lay(piece.Run with { Text = chars.Substring(k, length) }, piece.Pixels));
                    k += length - 1;
                }
            }
            if (stacked.Count > 0)
                Stacked(stacked, alignment.Horizontal == HorizontalAlignment.General ? HorizontalAlignment.Center : horizontal, vertical,
                    cellLeft, cellRight, rowTop, rowBottom, padding, indent);
            return;
        }
        if (alignment.TextRotation is > 0 and <= 180)
        {
            Rotated(laid, alignment.TextRotation <= 90 ? alignment.TextRotation : 90 - alignment.TextRotation, alignment.Horizontal, vertical,
                cellLeft, cellRight, rowTop, rowBottom, padding);
            return;
        }
        if (alignment.TextRotation == 0 && (alignment.WrapText
            || horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed || vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed))
        {
            Wrapped(laid, horizontal, vertical, cellLeft, cellRight, rowTop, rowBottom, padding, indent, label: label, shift: shift);
            return;
        }
        var width = laid.Sum(l => l.Width);
        // Filling, the text repeats as often as it fits within the padding (c-halign's fourth row).
        if (horizontal == HorizontalAlignment.Fill && width > 0)
        {
            var times = Math.Max(1, ((int)(cellRight - cellLeft) - 2 * padding) / width);
            laid = [.. Enumerable.Repeat(laid, times).SelectMany(l => l)];
            width *= times;
        }
        // Shrunk to fit, the text takes a smaller size that fits within the padding, and the padding of that size
        // (c-wrap's A3 and B3).
        if (alignment.ShrinkToFit && width > cellRight - cellLeft - 2 * padding)
        {
            var (room, full) = ((int)(cellRight - cellLeft) - 2 * padding - Slack, width);
            var whole = laid;
            for (var less = 0; ; less++)
            {
                laid = [.. whole.Select(l => Lay(l.Run, Math.Max(1, (int)((long)l.Pixels * room / full) - less)))];
                width = laid.Sum(l => l.Width);
                if (!ShrinksUntilItFits || width <= room || laid.All(l => l.Pixels == 1))
                    break;
            }
            if (!ShrinksUntilItFits)
                padding = Padding(Lay(own.Run, Math.Max(1, (int)((long)own.Pixels * room / full))));
        }
        double x = horizontal switch
        {
            HorizontalAlignment.Right => cellRight - padding - width - indent,
            // An indent moves a centred text to the left (c-halign).
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => cellLeft + shift + Half(cellRight - cellLeft - shift - width) + Inset - indent,
            // An icon of an icon set stands before a text at the left (f-icons' I3).
            _ => cellLeft + padding + indent + (j >= 0 && icons[i, j] != null ? IconSize(font) : 0),
        };
        // A text too wide for its cell flows over the empty cells beside it, over their gridlines and borders too.
        var (clipLeft, clipRight) = (cellLeft, cellRight);
        if (kind == ValueKind.Text && merged == null && !device.Formulas && !alignment.ShrinkToFit && alignment.TextRotation == 0 && (device.OnPaper || !format.PivotButton)
            && horizontal is HorizontalAlignment.Left or HorizontalAlignment.Right or HorizontalAlignment.Center)
        {
            if (x + width > cellRight - padding && horizontal != HorizontalAlignment.Right)
            {
                // It stops where print titles end and the page's columns begin: the columns between them do not print.
                var (c, edge) = (column, cellRight);
                while (c + 1 <= columns[^1] && (c + 1 < columns[0] || PageColumn(c + 1) >= 0) && EmptyAt(i, c + 1) && x + width > edge - padding)
                {
                    c++;
                    if (PageColumn(c) is var edgeAt and > 0 && PageColumn(c - 1) >= 0)
                        Cross(i, edgeAt);
                    edge = X(c + 1);
                }
                clipRight = edge;
            }
            if (x < cellLeft + padding && horizontal != HorizontalAlignment.Left)
            {
                var (c, edge) = (column, cellLeft);
                while (c - 1 >= columns[0] && (c - 1 > columns[^1] || PageColumn(c - 1) >= 0) && EmptyAt(i, c - 1) && x < edge + padding)
                {
                    if (PageColumn(c) is var edgeAt and > 0 && PageColumn(c - 1) >= 0)
                        Cross(i, edgeAt);
                    c--;
                    edge = X(c);
                }
                clipLeft = edge;
            }
        }
        (clipLeft, clipRight) = (Math.Max(clipLeft, xs[0]), Math.Min(clipRight, xs[columns.Length]));
        if (clipRight <= clipLeft)
            return;
        var topBaseline = rowTop + laid.Max(l => Above(l.Run.Font));
        var ownGap = RunsGap(runs);
        var baseline = vertical switch
        {
            VerticalAlignment.Top => topBaseline,
            VerticalAlignment.Center => Middle(laid, rowTop, rowBottom, topBaseline, ownGap, 0),
            _ => rowBottom - (merged == null ? RowGap(i) : ownGap),
        };
        var drawn = new List<SceneItem>();
        Button(label, font, padding, shift > 0 ? cellLeft + padding + shift : x, baseline, drawn);
        var at = x;
        foreach (var piece in laid)
        {
            Draw(piece, piece.Run.Text, at, baseline, kind == ValueKind.Text ? ((double, double)?)(cellLeft + padding, cellRight - AccountingEnd) : null, drawn);
            at += piece.Width;
        }
        items.Add(new ClipItem(clipLeft * Pt, rowTop * Pt, (clipRight - clipLeft) * Pt, (rowBottom - rowTop) * Pt, drawn));
    }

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
    void Wrapped(List<Laid> laid, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding, int indent, bool stackedLines = false, PivotLabel? label = null, int shift = 0)
    {
        var room = (int)(cellRight - cellLeft) - 2 * padding - indent - shift;
        var lines = TextLines.Break(laid.ConvertAll(l => new TextSpan(l.Run.Text, l.Widths, l.Lean)), room);
        if (lines.Count == 0)
            return;
        // The lines are a default row of the font apart; at the bottom the last stands a pixel above a line alone.
        var font = laid[0].Run.Font;
        var pitch = laid.Max(l => LineHeight(l.Run.Font));
        var gap = laid.Max(l => Gap(l.Run.Font));
        var topBaseline = rowTop + laid.Max(l => Above(l.Run.Font));
        var spread = vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed && lines.Count > 1;
        var lowest = rowBottom - Lowest(laid[0], gap);
        var first = vertical switch
        {
            VerticalAlignment.Top or VerticalAlignment.Justify => topBaseline,
            _ when spread => topBaseline,
            VerticalAlignment.Center or VerticalAlignment.Distributed => Middle(laid, rowTop, rowBottom, topBaseline, gap, (lines.Count - 1) * pitch),
            _ => rowBottom - gap - LastRise - (lines.Count - 1) * pitch,
        };
        // Lines more than the cell holds begin at its top, each a default row high with the baseline where a row's
        // last line has it (c-wrap's A1, whose last word is cut off).
        if (!spread && !stackedLines && vertical is not (VerticalAlignment.Top or VerticalAlignment.Justify) && lines.Count * pitch > rowBottom - rowTop)
            first = Overfull(topBaseline, rowTop + pitch - gap - LastRise);
        // Within the padding at the left and what is left of it at the right.
        var inner = (int)(cellRight - cellLeft) - 2 * padding + Slack;
        var drawn = new List<SceneItem>();
        for (var k = 0; k < lines.Count; k++)
        {
            var line = lines[k];
            var baseline = spread ? first + Math.Floor(k * (lowest - first) / (lines.Count - 1)) : first + k * pitch;
            var stretch = line.Spaces > 0 && (horizontal == HorizontalAlignment.Distributed || horizontal == HorizontalAlignment.Justify && !line.Last);
            double x = horizontal switch
            {
                _ when stretch => cellLeft + padding + indent,
                HorizontalAlignment.Right => cellRight - padding + Slack - line.Width - indent,
                HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous or HorizontalAlignment.Distributed
                    => cellLeft + shift + padding + Half(inner - shift - line.Width),
                _ => cellLeft + padding + indent,
            };
            if (k == 0)
                Button(label, font, padding, shift > 0 ? cellLeft + padding + shift : x, baseline, drawn);
            // Stretched, the room left is shared by the spaces between words, the first ones taking a pixel more.
            var extra = stretch ? Math.Max(0, inner - indent - line.Width) : 0;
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
                        Draw(run, text[start..c], x + offset + Share(spaces, line.Spaces, extra), baseline, null, drawn);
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

    /// <summary>Draws the characters of a text below one another: as lines of a wrapped text, not cut at the row's edges (c-rotate's F1:F3).</summary>
    protected virtual void Stacked(List<Laid> characters, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding, int indent) =>
        Wrapped([.. characters.Select((c, k) => k == characters.Count - 1 ? c : Lay(c.Run with { Text = c.Run.Text + "\n" }, c.Pixels))],
            horizontal, vertical, cellLeft, cellRight, rowTop, rowBottom, padding, indent, stackedLines: true);

    /// <summary>
    /// A text turned by degrees counterclockwise, as Excel places it (measured to the pixel for four fonts at 38 angles):
    /// a box as wide and high as the text's width and its line's height make it, turned and rounded, stands in the cell
    /// with the padding at both sides and, above and below it, as much of the padding as the turn's sine leaves; the
    /// text's lowest corner, the start of its descent where it rises and else the end, touches the bottom of that box.
    /// </summary>
    void Rotated(List<Laid> laid, int degrees, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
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
            HorizontalAlignment.General => degrees is > 0 and < 90 || degrees == -90,
            _ => (bool?)null,
        };
        var (from, to) = (cellLeft + padding, cellRight - (padding - less.Right) - wide);
        var (top, bottom) = (rowTop + margin + Inset, rowBottom + less.Below - margin - high);
        var atX = x + left switch { true => from, false => to, null => Math.Floor((from + to) / 2) };
        var atY = y + vertical switch { VerticalAlignment.Top => top, VerticalAlignment.Bottom => bottom, _ => Math.Floor((top + bottom) / 2) };
        var drawn = new List<SceneItem>();
        var at = atX;
        foreach (var piece in laid)
        {
            Draw(piece, piece.Run.Text, at, atY + laid.Max(l => TurnedAscent(l, degrees)), null, drawn);
            at += piece.Width;
        }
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
        var font = laid.Resolved.Data;
        return (int)Math.Floor(laid.Pixels * ((Math.Abs(degrees) == 90 ? font.WinAscent : font.Highest) + 1 / 72.0)) + 1;
    }

    /// <summary>What the first n of a line's spaces widen it by, the room shared out with the first ones taking a pixel more.</summary>
    static int Share(int n, int spaces, int extra) => spaces == 0 ? 0 : n * (extra / spaces) + Math.Min(n, extra % spaces);

    /// <summary>
    /// A run of text from a point on the main baseline, with its underlines and strike line; accounting underlines of
    /// texts reach across the cell (<paramref name="across"/>).
    /// </summary>
    protected void Draw(Laid piece, string text, double x, double baseline, (double From, double To)? across, List<SceneItem> drawn)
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
        var advance = text == piece.Run.Text ? piece.Advance : piece.Widths.Width(text);
        if (text.Length > 0)
            drawn.Add(Text(text, x, y, piece.Widths, piece.Resolved, pixels, color, font.Bold, font.Italic));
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

    /// <summary>A run in its font at the size it prints: two thirds of its size for superscripts and subscripts, or as shrunk to fit.</summary>
    Laid Lay(Run run, int? shrunk = null)
    {
        var font = run.Font;
        var family = PrintMetrics.FamilyOf(font, styles);
        var pixels = shrunk ?? device.FontPixels(font.VerticalAlign == FontVerticalAlign.Baseline ? font.Size : font.Size * 2 / 3);
        var resolved = PrintMetrics.Font(family, font.Family, font.Bold, font.Italic);
        var widths = device.Widths(family, font.Family, pixels, font.Bold, font.Italic, shrunk ?? device.FontPixels(font.Size));
        return new Laid(run, family, pixels, resolved, widths, widths.Width(run.Text), widths.Lean);
    }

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
    /// Where the baseline of a text in the middle of its cell stands, or of the first of its lines (<paramref name="more"/>
    /// is what the lines after it take): half way between where it stands at the top and where at the bottom.
    /// </summary>
    protected virtual double Middle(List<Laid> laid, double rowTop, double rowBottom, double topBaseline, int gap, int more) =>
        Math.Ceiling((topBaseline + rowBottom - gap - more) / 2);

    /// <summary>How far above the bottom of its cell the last of the lines spread over it stands.</summary>
    protected virtual int Lowest(Laid first, int gap) => Inset + Vertical(first.Run.Font).Descent;

    /// <summary>How much higher than a line alone the last of a text's lines stands at the bottom.</summary>
    protected virtual int LastRise => 1;

    /// <summary>Where the first baseline of more lines than the cell holds stands: of where it stands at the top, and in a row of one line at the bottom.</summary>
    protected virtual double Overfull(double top, double alone) => alone;

    /// <summary>How far from the right end of a cell an accounting underline ends.</summary>
    protected virtual int AccountingEnd => 9;

    /// <summary>A cell font's ascent, descent and leading in pixels, at its full size.</summary>
    protected (int Ascent, int Descent, int Leading) Vertical(CellFont font) => device.Vertical(
        PrintMetrics.Font(PrintMetrics.FamilyOf(font, styles), font.Family, font.Bold, font.Italic).Data, device.FontPixels(font.Size));

    /// <summary>The height of a default row of a font as it is drawn: the lines of wrapped text are so far apart.</summary>
    int LineHeight(CellFont font) => device.LineHeight(font);

    /// <summary>
    /// How far above the bottom of a row of its own default height a font's baseline stands: the row's height less the
    /// font's ascent, its leading and 3 pixels; 20 pixels more (at 11 points) for accounting underlines (c-fonts).
    /// </summary>
    protected virtual int Gap(CellFont font)
    {
        var (ascent, _, leading) = Vertical(font);
        var gap = LineHeight(font) - ascent - leading - 3;
        if (font.Underline is UnderlineStyle.SingleAccounting or UnderlineStyle.DoubleAccounting)
            gap += (int)Math.Round(device.FontPixels(font.Size) * 20 / 92.0, MidpointRounding.AwayFromZero);
        return gap;
    }

    /// <summary>
    /// How far above a row's bottom the baseline of a text in runs stands: as its fonts need it, for rich text a pixel
    /// more, and a subscript's drop and a pixel more again where a run is subscript (c-rich).
    /// </summary>
    protected virtual int RunsGap(List<Run> runs)
    {
        if (runs.Count == 1)
            return Gap(runs[0].Font);
        var gap = 0;
        foreach (var run in runs)
        {
            var font = run.Font;
            var own = Gap(font) + 1;
            if (font.VerticalAlign == FontVerticalAlign.Subscript)
                own += (int)Math.Round(device.FontPixels(font.Size) / 5.0, MidpointRounding.AwayFromZero) + 1;
            gap = Math.Max(gap, own);
        }
        return gap;
    }

    /// <summary>What every row's baseline leaves below it at the least.</summary>
    protected virtual int LeastGap => 0;

    /// <summary>The distance of the shared baseline of a row's texts aligned to the bottom from its bottom: the largest of its texts' fonts.</summary>
    int RowGap(int i)
    {
        var row = rows[i];
        if (rowGaps.TryGetValue(row, out var known))
            return known;
        var gap = LeastGap;
        if (sheet.Cells.Row(row) is { Count: > 0 } line)
        {
            for (var k = 0; k < line.Count; k++)
            {
                ref readonly var cell = ref line.Cells[k];
                if (cell.Kind == ValueKind.Empty)
                    continue;
                var font = styles.CellFormat(cell.Style).Font;
                if (cell.Kind == ValueKind.Text && sheet.RichText(row, cell.Column) is { } rich)
                {
                    gap = Math.Max(gap, RunsGap(Runs(rich, font)));
                }
                else
                    gap = Math.Max(gap, Gap(font));
            }
        }
        rowGaps[row] = gap;
        return gap;
    }

    /// <summary>The runs a cell's text prints in: those of its rich text where it shows that text, else the text in the cell's font.</summary>
    List<Run> Runs(int row, int column, string text, CellFont font)
    {
        if (sheet.RichText(row, column) is { } rich && rich.Text == text)
        {
            var runs = Runs(rich, font);
            if (runs.Count > 0)
                return runs;
        }
        return [new Run(text, font)];
    }

    /// <summary>The runs of a rich text, each in the font its properties give, the cell's font where they give none.</summary>
    internal static List<Run> Runs(RichText rich, CellFont font)
    {
        var runs = new List<Run>();
        XElement root;
        try
        {
            root = XElement.Parse("<root>" + rich.Markup + "</root>", LoadOptions.PreserveWhitespace);
        }
        catch (System.Xml.XmlException)
        {
            return runs;
        }
        foreach (var element in root.Elements())
        {
            if (element.Name.LocalName == "t")
                runs.Add(new Run(XString.Decode(element.Value), font));
            else if (element.Name.LocalName == "r" && Child(element, "t") is { } t)
                runs.Add(new Run(XString.Decode(t.Value), Child(element, "rPr") is { } properties ? RunFont(properties, font) : font));
        }
        return runs;
    }

    static XElement? Child(XElement element, string name) => element.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>A run's font from its properties (rPr): what they leave out of name, size, family and color is the cell's.</summary>
    static CellFont RunFont(XElement properties, CellFont font)
    {
        string? Value(string name) => Child(properties, name)?.Attribute("val")?.Value;
        bool Flag(string name) => Child(properties, name) is { } flag && (string?)flag.Attribute("val") is null or "1" or "true";
        var underline = Child(properties, "u") is { } u
            ? (string?)u.Attribute("val") switch
            {
                null or "single" => UnderlineStyle.Single,
                "double" => UnderlineStyle.Double,
                "singleAccounting" => UnderlineStyle.SingleAccounting,
                "doubleAccounting" => UnderlineStyle.DoubleAccounting,
                _ => UnderlineStyle.None,
            }
            : UnderlineStyle.None;
        return new CellFont
        {
            Name = Value("rFont") ?? font.Name,
            Size = double.TryParse(Value("sz"), NumberStyles.Float, CultureInfo.InvariantCulture, out var size) && size > 0 ? size : font.Size,
            Bold = Flag("b"),
            Italic = Flag("i"),
            Strike = Flag("strike"),
            Underline = underline,
            VerticalAlign = Value("vertAlign") switch
            {
                "superscript" => FontVerticalAlign.Superscript,
                "subscript" => FontVerticalAlign.Subscript,
                _ => FontVerticalAlign.Baseline,
            },
            Scheme = Value("scheme") switch
            {
                "major" => FontScheme.Major,
                "minor" => FontScheme.Minor,
                _ => FontScheme.None,
            },
            Color = Child(properties, "color") is { } color ? RunColor(color) : font.Color,
            Family = int.TryParse(Value("family"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var family) ? family : font.Family,
        };
    }

    /// <summary>A run's color: by red, green and blue, a theme's color with its tint, a palette's, or none for automatic.</summary>
    static StyleColor? RunColor(XElement color)
    {
        var tint = double.TryParse((string?)color.Attribute("tint"), NumberStyles.Float, CultureInfo.InvariantCulture, out var t) ? t : 0;
        if ((string?)color.Attribute("rgb") is { } rgb && uint.TryParse(rgb, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var value))
            return new StyleColor(ColorKind.Rgb, value, tint);
        if ((string?)color.Attribute("theme") is { } theme && uint.TryParse(theme, NumberStyles.Integer, CultureInfo.InvariantCulture, out var index))
            return new StyleColor(ColorKind.Theme, index, tint);
        if ((string?)color.Attribute("indexed") is { } indexed && uint.TryParse(indexed, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number))
            return new StyleColor(ColorKind.Indexed, number, tint);
        return null;
    }
}
