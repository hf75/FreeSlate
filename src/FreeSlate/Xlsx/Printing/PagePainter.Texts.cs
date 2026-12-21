using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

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
sealed partial class PagePainter
{
    /// <summary>A piece of a cell's text in one font: the whole text, or a run of rich text.</summary>
    sealed record Run(string Text, CellFont Font);

    /// <summary>A run laid out: its font at the size it prints, and its width with what a slanted font takes more.</summary>
    sealed record Laid(Run Run, string Family, int Pixels, ResolvedFont Resolved, FontWidths Widths, int Advance, int Lean)
    {
        public int Width => Advance + Lean;
    }

    /// <summary>The baselines' distances from the bottoms of the page's rows, as far as they are known.</summary>
    readonly Dictionary<int, int> rowGaps = [];

    /// <summary>The texts of the page's cells, each in its cell or over the empty cells it flows into, and those flowing in from beside the page.</summary>
    void Texts()
    {
        for (var i = 0; i < rows.Length; i++)
        {
            var row = rows[i];
            if (print.RowHeight(row) == 0 || sheet.Cells.Row(row) is not { Count: > 0 } line)
                continue;
            for (var j = 0; j < columns.Length; j++)
            {
                var column = columns[j];
                if (print.ColumnWidth(column) == 0)
                    continue;
                var merged = Merge(i, j);
                if (merged is { } m && (m.Row != row || m.Column != column))
                    continue;
                Cell(i, column, j, merged);
            }
            if (page.Columns.Titles)
                continue;
            // The nearest cells left and right of the page that hold something, whose texts may flow into it.
            int left = -1, right = int.MaxValue;
            for (var k = 0; k < line.Count; k++)
            {
                ref var cell = ref line.Cells[k];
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
                x -= print.ColumnWidth(c);
            return x;
        }
        if (column > columns[^1])
        {
            double x = xs[columns.Length];
            for (var c = columns[^1] + 1; c < column; c++)
                x += print.ColumnWidth(c);
            return x;
        }
        return double.NaN;
    }

    /// <summary>Whether a cell in row i of the page holds nothing a text could not flow over: no value, no part of merged cells.</summary>
    bool EmptyAt(int i, int column)
    {
        var row = rows[i];
        ref var cell = ref sheet.Cells.Find(row, column);
        if (!Unsafe.IsNullRef(ref cell) && cell.Kind != ValueKind.Empty)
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
        ref var cell = ref sheet.Cells.Find(row, column);
        if (Unsafe.IsNullRef(ref cell) || cell.Kind == ValueKind.Empty)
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
        var text = sheet.Text(row, column, 100);
        if (text.Length == 0)
            return;
        var format = (j >= 0 ? Format(i, j) : null) ?? Style(row, column);
        var font = format.Font;
        var runs = Runs(row, column, text, font);
        var laid = runs.Select(r => Lay(r)).ToList();
        var alignment = format.Alignment;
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
        if (merged is { } range && j >= 0)
        {
            var (lastColumn, lastRow) = (j, i);
            while (lastColumn + 1 < columns.Length && Merge(i, lastColumn + 1) == range)
                lastColumn++;
            while (lastRow + 1 < rows.Length && Merge(lastRow + 1, j) == range)
                lastRow++;
            (cellRight, rowBottom) = (xs[lastColumn + 1], ys[lastRow + 1]);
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
            cellRight = xs[k + 1];
        }
        // The padding goes by the cell's own font as it prints (a superscript's smaller one).
        var own = Lay(new Run("", font));
        var padding = 4 + (own.Widths.DigitWidth + 3) / 4;
        var indent = alignment.Indent > 0 ? alignment.Indent * 3 * print.Metrics.Widths(print.Metrics.FontName, styles.DefaultFont.Family,
            print.FontPixels(styles.DefaultFont.Size), false, false).Width(' ') : 0;
        var vertical = alignment.Vertical;
        if (alignment.TextRotation == 255)
        {
            // Stacked: a character a line, centred unless aligned otherwise, not cut at the row's edges (c-rotate's F1:F3).
            var stacked = new List<Laid>();
            foreach (var piece in laid)
            {
                var chars = piece.Run.Text;
                for (var k = 0; k < chars.Length; k++)
                {
                    var length = char.IsHighSurrogate(chars[k]) && k + 1 < chars.Length ? 2 : 1;
                    stacked.Add(Lay(piece.Run with { Text = chars.Substring(k, length) + "\n" }, piece.Pixels));
                    k += length - 1;
                }
            }
            if (stacked.Count == 0)
                return;
            stacked[^1] = Lay(stacked[^1].Run with { Text = stacked[^1].Run.Text.TrimEnd('\n') }, stacked[^1].Pixels);
            Wrapped(stacked, alignment.Horizontal == HorizontalAlignment.General ? HorizontalAlignment.Center : horizontal, vertical,
                cellLeft, cellRight, rowTop, rowBottom, padding, indent, stackedLines: true);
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
            Wrapped(laid, horizontal, vertical, cellLeft, cellRight, rowTop, rowBottom, padding, indent);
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
            var (room, full) = ((int)(cellRight - cellLeft) - 2 * padding - 2, width);
            int Shrunk(int pixels) => Math.Max(1, (int)((long)pixels * room / full));
            laid = [.. laid.Select(l => Lay(l.Run, Shrunk(l.Pixels)))];
            width = laid.Sum(l => l.Width);
            own = Lay(new Run("", font), Shrunk(own.Pixels));
            padding = 4 + (own.Widths.DigitWidth + 3) / 4;
        }
        double x = horizontal switch
        {
            HorizontalAlignment.Right => cellRight - padding - width - indent,
            // An indent moves a centred text to the left (c-halign).
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => cellLeft + Math.Floor((cellRight - cellLeft - width) / 2) + 4 - indent,
            // An icon of an icon set stands before a text at the left (f-icons' I3).
            _ => cellLeft + padding + indent + (j >= 0 && icons[i, j] != null ? IconSize(font) : 0),
        };
        // A text too wide for its cell flows over the empty cells beside it, over their gridlines and borders too.
        var (clipLeft, clipRight) = (cellLeft, cellRight);
        if (kind == ValueKind.Text && merged == null && !alignment.ShrinkToFit && alignment.TextRotation == 0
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
        var topBaseline = rowTop + 4 + laid.Max(l => Above(l.Run.Font));
        var ownGap = RunsGap(runs);
        var baseline = vertical switch
        {
            VerticalAlignment.Top => topBaseline,
            VerticalAlignment.Center => Math.Ceiling((topBaseline + rowBottom - ownGap) / 2),
            _ => rowBottom - (merged == null ? RowGap(i) : ownGap),
        };
        var drawn = new List<SceneItem>();
        var at = x;
        foreach (var piece in laid)
        {
            Draw(piece, piece.Run.Text, at, baseline, kind == ValueKind.Text ? ((double, double)?)(cellLeft + padding, cellRight - 9) : null, drawn);
            at += piece.Width;
        }
        items.Add(new ClipItem(clipLeft * Pt, rowTop * Pt, (clipRight - clipLeft) * Pt, (rowBottom - rowTop) * Pt, drawn));
    }

    /// <summary>A piece of a line of wrapped text: a part of one run's text and where it stands from the line's start.</summary>
    readonly record struct Piece(int Run, int Start, int Length, int X);

    /// <summary>A line of wrapped text: its pieces, its width without the spaces at its end, its spaces between words, and whether a paragraph ends with it.</summary>
    sealed record TextLine(List<Piece> Pieces, int Width, int Spaces, bool Last);

    /// <summary>A text that wraps in its cell (c-wrap, c-valign): broken into lines and placed line by line.</summary>
    void Wrapped(List<Laid> laid, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding, int indent, bool stackedLines = false)
    {
        var room = (int)(cellRight - cellLeft) - 2 * padding - indent;
        var lines = Break(laid, room);
        if (lines.Count == 0)
            return;
        // The lines are a default row of the font apart; at the bottom the last stands a pixel above a line alone.
        var font = laid[0].Run.Font;
        var pitch = laid.Max(l => LineHeight(l.Run.Font));
        var gap = laid.Max(l => Gap(l.Run.Font));
        var topBaseline = rowTop + 4 + laid.Max(l => Above(l.Run.Font));
        var spread = vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed && lines.Count > 1;
        var lowest = rowBottom - 4 - PrintMetrics.Vertical(laid[0].Resolved.Data, print.FontPixels(font.Size)).Descent;
        var first = vertical switch
        {
            VerticalAlignment.Top or VerticalAlignment.Justify => topBaseline,
            _ when spread => topBaseline,
            VerticalAlignment.Center or VerticalAlignment.Distributed => Math.Ceiling((topBaseline + rowBottom - gap - (lines.Count - 1) * pitch) / 2),
            _ => rowBottom - gap - 1 - (lines.Count - 1) * pitch,
        };
        // Lines more than the cell holds begin at its top, each a default row high with the baseline where a row's
        // last line has it (c-wrap's A1, whose last word is cut off).
        if (!spread && !stackedLines && vertical is not (VerticalAlignment.Top or VerticalAlignment.Justify) && lines.Count * pitch > rowBottom - rowTop)
            first = rowTop + pitch - gap - 1;
        // Within the padding at the left and the padding less 2 pixels at the right.
        var inner = (int)(cellRight - cellLeft) - 2 * padding + 2;
        var drawn = new List<SceneItem>();
        for (var k = 0; k < lines.Count; k++)
        {
            var line = lines[k];
            var baseline = spread ? first + Math.Floor(k * (lowest - first) / (lines.Count - 1)) : first + k * pitch;
            var stretch = line.Spaces > 0 && (horizontal == HorizontalAlignment.Distributed || horizontal == HorizontalAlignment.Justify && !line.Last);
            double x = horizontal switch
            {
                _ when stretch => cellLeft + padding + indent,
                HorizontalAlignment.Right => cellRight - padding + 2 - line.Width - indent,
                HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous or HorizontalAlignment.Distributed
                    => cellLeft + padding + Math.Floor((inner - line.Width) / 2.0),
                _ => cellLeft + padding + indent,
            };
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

    /// <summary>
    /// A text turned by degrees counterclockwise (c-rotate), approximated: the box of its line, from its font's descent
    /// below the baseline to 4 pixels and the ascent above, turned, stands at the padding on the left where it rises to the
    /// right (and turned a quarter to the right) and 4 pixels further in on the right otherwise (and turned a quarter to the
    /// left); at the bottom it touches the cell's bottom, 9 pixels above it turned a quarter.
    /// </summary>
    void Rotated(List<Laid> laid, int degrees, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding)
    {
        var width = laid.Sum(l => l.Width);
        var above = 4 + laid.Max(l => Above(l.Run.Font));
        var below = laid.Max(l => PrintMetrics.Vertical(l.Resolved.Data, print.FontPixels(l.Run.Font.Size)).Descent);
        var (cos, sin) = (Math.Cos(degrees * Math.PI / 180), Math.Sin(degrees * Math.PI / 180));
        // The corners of the line's box about its baseline's start, turned.
        var corners = new List<(double X, double Y)>();
        foreach (var along in new double[] { 0, width })
        foreach (var across in new double[] { -below, above })
            corners.Add((along * cos - across * sin, -along * sin - across * cos));
        var (minX, maxX) = (corners.Min(c => c.X), corners.Max(c => c.X));
        var (minY, maxY) = (corners.Min(c => c.Y), corners.Max(c => c.Y));
        var quarter = Math.Abs(degrees) == 90;
        var left = horizontal switch
        {
            HorizontalAlignment.Left => true,
            HorizontalAlignment.Right => false,
            HorizontalAlignment.General => degrees is > 0 and < 90 || degrees == -90,
            _ => (bool?)null,
        };
        var x = left switch
        {
            true => cellLeft + padding - (degrees == -90 ? 2 : 0) - minX,
            false => cellRight - padding - 4 - maxX,
            null => Math.Floor((cellLeft + cellRight - minX - maxX) / 2),
        };
        var y = vertical switch
        {
            VerticalAlignment.Top => rowTop + 4 - minY,
            VerticalAlignment.Bottom => rowBottom - (quarter ? 9 : 0) - maxY,
            _ => Math.Floor((rowTop + rowBottom - minY - maxY) / 2) + 4,
        };
        var drawn = new List<SceneItem>();
        var at = x;
        foreach (var piece in laid)
        {
            Draw(piece, piece.Run.Text, at, y, null, drawn);
            at += piece.Width;
        }
        items.Add(new ClipItem(cellLeft * Pt, rowTop * Pt, (cellRight - cellLeft) * Pt, (rowBottom - rowTop) * Pt,
            [TransformItem.Rotation(-degrees, x * Css, y * Css, drawn)]));
    }

    /// <summary>What the first n of a line's spaces widen it by, the room shared out with the first ones taking a pixel more.</summary>
    static int Share(int n, int spaces, int extra) => spaces == 0 ? 0 : n * (extra / spaces) + Math.Min(n, extra % spaces);

    /// <summary>
    /// A text broken into lines no wider than the room: at its line feeds, after the spaces before a word that would not fit
    /// (the spaces staying at the line's end), inside a word that does not fit on a line of its own.
    /// </summary>
    static List<TextLine> Break(List<Laid> laid, int room)
    {
        // The characters with their runs and widths, a surrogate pair's width on its first half.
        var chars = new List<(char C, int Run, int Index, int Width)>();
        for (var r = 0; r < laid.Count; r++)
        {
            var text = laid[r].Run.Text;
            for (var k = 0; k < text.Length; k++)
            {
                var c = text[k];
                if (c == '\r')
                    continue;
                var width = char.IsHighSurrogate(c) && k + 1 < text.Length ? laid[r].Widths.Width(char.ConvertToUtf32(c, text[k + 1]))
                    : char.IsLowSurrogate(c) || c == '\n' ? 0 : laid[r].Widths.Width(c);
                chars.Add((c, r, k, width));
            }
        }
        var lines = new List<(int From, int To, bool Last)>();
        var start = 0;
        while (start < chars.Count)
        {
            var (used, end, breakAt) = (0, start, -1);
            var last = true;
            while (end < chars.Count)
            {
                var c = chars[end];
                if (c.C == '\n')
                    break;
                if (c.C != ' ')
                {
                    if (end > start && chars[end - 1].C == ' ')
                        breakAt = end;
                    if (used + c.Width > room && end > start && !char.IsLowSurrogate(c.C))
                    {
                        // Back to the last space, else within the word; the spaces after a line stay on it.
                        if (breakAt > start)
                            end = breakAt;
                        last = false;
                        break;
                    }
                }
                used += c.Width;
                end++;
            }
            lines.Add((start, end, last));
            if (end < chars.Count && chars[end].C == '\n')
            {
                end++;
                // A line feed at the very end leaves an empty last line.
                if (end == chars.Count)
                    lines.Add((end, end, true));
            }
            start = end;
        }
        var result = new List<TextLine>();
        foreach (var (from, to, last) in lines)
        {
            var pieces = new List<Piece>();
            var (x, width, spaces) = (0, 0, 0);
            var body = to;
            while (body > from && chars[body - 1].C == ' ')
                body--;
            for (var k = from; k < to; k++)
            {
                var c = chars[k];
                if (c.C == '\n')
                    continue;
                if (pieces.Count == 0 || pieces[^1].Run != c.Run || pieces[^1].Start + pieces[^1].Length != c.Index)
                    pieces.Add(new Piece(c.Run, c.Index, 0, x));
                pieces[^1] = pieces[^1] with { Length = pieces[^1].Length + 1 };
                x += c.Width;
                if (k < body)
                {
                    width = x;
                    if (c.C == ' ')
                        spaces++;
                }
            }
            // A slanted font's lean after the line's last character.
            if (body > from)
                width += laid[chars[body - 1].Run].Lean;
            result.Add(new TextLine(pieces, width, spaces, last));
        }
        return result;
    }

    /// <summary>
    /// A run of text from a point on the main baseline, with its underlines and strike line; accounting underlines of
    /// texts reach across the cell (<paramref name="across"/>).
    /// </summary>
    void Draw(Laid piece, string text, double x, double baseline, (double From, double To)? across, List<SceneItem> drawn)
    {
        var font = piece.Run.Font;
        var data = piece.Resolved.Data;
        var pixels = piece.Pixels;
        var color = Color(font.Color, RgbColor.Black);
        // Superscripts stand half the (full) size higher, subscripts a fifth lower (c-rich's A2).
        var full = font.VerticalAlign == FontVerticalAlign.Baseline ? pixels : print.FontPixels(font.Size);
        var y = font.VerticalAlign switch
        {
            FontVerticalAlign.Superscript => baseline - Math.Round(full / 2.0, MidpointRounding.AwayFromZero),
            FontVerticalAlign.Subscript => baseline + Math.Round(full / 5.0, MidpointRounding.AwayFromZero),
            _ => baseline,
        };
        var advance = text == piece.Run.Text ? piece.Advance : piece.Widths.Width(text);
        if (text.Length > 0)
            drawn.Add(Text(text, x, y, piece.Widths, piece.Resolved, pixels, color, font.Bold, font.Italic));
        var thickness = Math.Max(1, Math.Round(data.UnderlineThickness * pixels, MidpointRounding.AwayFromZero));
        void Under(double from, double to, double top)
        {
            if (to > from)
                drawn.Add(new RectItem(from * Pt, top * Pt, (to - from) * Pt, thickness * Pt, color));
        }
        var under = Math.Round(data.UnderlinePosition * pixels, MidpointRounding.AwayFromZero);
        var descent = PrintMetrics.Vertical(data, pixels).Descent;
        var (start, end) = font.Underline is UnderlineStyle.SingleAccounting or UnderlineStyle.DoubleAccounting && across is { } cell
            ? cell : (x, x + advance);
        switch (font.Underline)
        {
            case UnderlineStyle.Single:
                Under(start, end, y + under);
                break;
            case UnderlineStyle.Double:
                Under(start, end, y + under - thickness);
                Under(start, end, y + under + thickness);
                break;
            case UnderlineStyle.SingleAccounting:
                Under(start, end, y + descent);
                break;
            case UnderlineStyle.DoubleAccounting:
                Under(start, end, y + descent);
                Under(start, end, y + descent + 2 * thickness);
                break;
        }
        if (font.Strike)
        {
            var strike = Math.Max(1, Math.Round(data.StrikeoutThickness * pixels, MidpointRounding.AwayFromZero));
            var middle = y - Math.Round(data.StrikeoutPosition * pixels, MidpointRounding.AwayFromZero);
            drawn.Add(new RectItem(x * Pt, (middle - strike / 2) * Pt, advance * Pt, strike * Pt, color));
        }
    }

    /// <summary>A run in its font at the size it prints: two thirds of its size for superscripts and subscripts, or as shrunk to fit.</summary>
    Laid Lay(Run run, int? shrunk = null)
    {
        var font = run.Font;
        var family = PrintMetrics.FamilyOf(font, styles);
        var pixels = shrunk ?? print.FontPixels(font.VerticalAlign == FontVerticalAlign.Baseline ? font.Size : font.Size * 2 / 3);
        var resolved = PrintMetrics.Font(family, font.Family, font.Bold, font.Italic);
        var widths = print.Metrics.Widths(family, font.Family, pixels, font.Bold, font.Italic);
        return new Laid(run, family, pixels, resolved, widths, widths.Width(run.Text), widths.Lean);
    }

    /// <summary>How far a font's baseline stands below the top of its line: its leading and ascent, at its full size.</summary>
    int Above(CellFont font)
    {
        var family = PrintMetrics.FamilyOf(font, styles);
        var pixels = print.FontPixels(font.Size);
        var (ascent, _, leading) = PrintMetrics.Vertical(PrintMetrics.Font(family, font.Family, font.Bold, font.Italic).Data, pixels);
        return ascent + leading;
    }

    /// <summary>The height of a default row of a font as it prints: the lines of wrapped text are so far apart.</summary>
    int LineHeight(CellFont font) => PrintMetrics.Scaled(font.Name == styles.DefaultFont.Name && font.Size == styles.DefaultFont.Size
        ? print.Metrics.PrinterRow : print.Metrics.RowOf(PrintMetrics.FamilyOf(font, styles), font.Size, font.Bold, font.Italic), print.Scale);

    /// <summary>
    /// How far above the bottom of a row of its own default height a font's baseline stands: the row's height less the
    /// font's ascent, its leading and 3 pixels; 20 pixels more (at 11 points) for accounting underlines (c-fonts).
    /// </summary>
    int Gap(CellFont font)
    {
        var family = PrintMetrics.FamilyOf(font, styles);
        var pixels = print.FontPixels(font.Size);
        var (ascent, _, leading) = PrintMetrics.Vertical(PrintMetrics.Font(family, font.Family, font.Bold, font.Italic).Data, pixels);
        var gap = LineHeight(font) - ascent - leading - 3;
        if (font.Underline is UnderlineStyle.SingleAccounting or UnderlineStyle.DoubleAccounting)
            gap += (int)Math.Round(pixels * 20 / 92.0, MidpointRounding.AwayFromZero);
        return gap;
    }

    /// <summary>
    /// How far above a row's bottom the baseline of a text in runs stands: as its fonts need it, for rich text a pixel
    /// more, and a subscript's drop and a pixel more again where a run is subscript (c-rich).
    /// </summary>
    int RunsGap(List<Run> runs)
    {
        if (runs.Count == 1)
            return Gap(runs[0].Font);
        var gap = 0;
        foreach (var run in runs)
        {
            var font = run.Font;
            var own = Gap(font) + 1;
            if (font.VerticalAlign == FontVerticalAlign.Subscript)
                own += (int)Math.Round(print.FontPixels(font.Size) / 5.0, MidpointRounding.AwayFromZero) + 1;
            gap = Math.Max(gap, own);
        }
        return gap;
    }

    /// <summary>The distance of the shared baseline of a row's texts aligned to the bottom from its bottom: the largest of its texts' fonts.</summary>
    int RowGap(int i)
    {
        var row = rows[i];
        if (rowGaps.TryGetValue(row, out var known))
            return known;
        var gap = 0;
        if (sheet.Cells.Row(row) is { Count: > 0 } line)
        {
            for (var k = 0; k < line.Count; k++)
            {
                ref var cell = ref line.Cells[k];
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
    static List<Run> Runs(RichText rich, CellFont font)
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
