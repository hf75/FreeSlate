using System.Runtime.CompilerServices;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// Draws a page of a sheet as Excel prints it (catalog: engine.output), measured against Excel 16's PDF at 600 pixels per
/// inch (tests/corpus/xlsx/print):
/// <list type="bullet">
/// <item>Gridlines are a pixel wide at the left and top edges of the cells, with one more at the right and bottom end;
/// they leave out the insides of merged cells and the edges a text flows over. Headings are framed by lines of 8
/// pixels on the edges between their labels, and a frame of 8 pixels stands on the outer edges of what prints.</item>
/// <item>A text keeps 4 pixels and a quarter of the default font's widest digit (rounded up) from the left and right
/// edges of its cell; centred, it stands 4 pixels right of the middle. At the bottom, its baseline stands as high above
/// the cell's bottom as the default row of its font is higher than its ascent, its leading and 3 pixels; at the top,
/// 4 pixels, its leading and its ascent below the cell's top; in the middle, between the two. Its characters are as
/// wide as the printer's font makes them, in whole pixels.</item>
/// <item>A text wider than its cell flows over the empty cells beside it, to the right where it is aligned left, to
/// the left where it is aligned right, to both sides where it is centred, and is cut where a cell holds something.</item>
/// </list>
/// </summary>
sealed class PagePainter
{
    const double Pt = Paper.Point;

    readonly SheetPrint print;
    readonly PrintPage page;
    readonly Worksheet sheet;
    readonly Stylesheet styles;
    readonly PrintJob job;
    readonly List<SceneItem> items = [];

    /// <summary>The rows and columns on the page, in order, and the edges before each and after the last, in printer pixels.</summary>
    readonly int[] rows, columns;
    readonly double[] ys, xs;
    readonly Dictionary<int, int> rowAt = [], columnAt = [];

    /// <summary>The top left of what the page prints (with the headings) and of its cells.</summary>
    readonly double left, top, cellsLeft, cellsTop;

    /// <summary>The vertical gridlines left out in each row (the edge before the column at the index), and the horizontal ones in each column.</summary>
    readonly HashSet<(int Row, int Edge)> openVertical = [];
    readonly HashSet<(int Column, int Edge)> openHorizontal = [];

    PagePainter(PrintPage page, PrintJob job)
    {
        this.page = page;
        this.job = job;
        print = page.Sheet;
        sheet = print.Sheet;
        styles = sheet.Workbook.Styles;
        rows = [.. page.RowList()];
        columns = [.. page.ColumnList()];
        for (var i = 0; i < rows.Length; i++)
            rowAt.TryAdd(rows[i], i);
        for (var i = 0; i < columns.Length; i++)
            columnAt.TryAdd(columns[i], i);
        var width = print.HeadingWidth + columns.Sum(print.ColumnWidth);
        var height = print.HeadingHeight + rows.Sum(print.RowHeight);
        var settings = print.Settings;
        // Centred, the cells move by half the room left, in whole pixels (tests/corpus/xlsx/print/p-center).
        left = settings.CenterHorizontally ? print.Left + Math.Floor((print.PageWidth - print.Left - print.Right - width) / 2.0) - 4 : print.Left + 4;
        top = settings.CenterVertically ? print.Top + Math.Floor((print.PageHeight - print.Top - print.Bottom - height) / 2.0) - 4 : print.Top + 4;
        cellsLeft = left + print.HeadingWidth;
        cellsTop = top + print.HeadingHeight;
        xs = new double[columns.Length + 1];
        xs[0] = cellsLeft;
        for (var i = 0; i < columns.Length; i++)
            xs[i + 1] = xs[i] + print.ColumnWidth(columns[i]);
        ys = new double[rows.Length + 1];
        ys[0] = cellsTop;
        for (var i = 0; i < rows.Length; i++)
            ys[i + 1] = ys[i] + print.RowHeight(rows[i]);
    }

    /// <summary>A page's scene: its cells, gridlines, headings, frame, header and footer.</summary>
    public static PageScene Paint(PrintPage page, PrintJob job, int number, string paper)
    {
        var painter = new PagePainter(page, job);
        var scene = new PageScene { Number = number, Paper = paper, Width = page.Sheet.PageWidth * Pt, Height = page.Sheet.PageHeight * Pt };
        painter.Draw();
        scene.Items.AddRange(painter.items);
        return scene;
    }

    void Draw()
    {
        var texts = new List<SceneItem>();
        Merges();
        Texts(texts);
        if (print.Settings.Gridlines)
            Gridlines();
        if (print.Settings.Headings)
            Headings();
        items.AddRange(texts);
        if (print.Framed)
            Frame();
        HeaderFooter.Draw(page, job, items);
    }

    /// <summary>Merged cells: the gridlines inside them are left out.</summary>
    void Merges()
    {
        foreach (var range in sheet.MergedRanges)
        {
            for (var r = range.Row; r <= range.LastRow; r++)
            {
                if (!rowAt.ContainsKey(r))
                    continue;
                for (var c = range.Column + 1; c <= range.LastColumn; c++)
                    openVertical.Add((r, c));
            }
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                if (!columnAt.ContainsKey(c))
                    continue;
                for (var r = range.Row + 1; r <= range.LastRow; r++)
                    openHorizontal.Add((c, r));
            }
        }
    }

    /// <summary>The merged cells a cell belongs to, null where it belongs to none.</summary>
    RangeRef? MergedAt(int row, int column)
    {
        foreach (var range in sheet.MergedRanges)
        {
            if (range.Contains(row, column))
                return range;
        }
        return null;
    }

    void Gridlines()
    {
        var right = xs[^1];
        var bottom = ys[^1];
        // Horizontal lines at the top of every row and at the bottom of the last, broken where merged cells leave them out.
        for (var i = 0; i <= rows.Length; i++)
        {
            if (i < rows.Length && print.RowHeight(rows[i]) == 0)
                continue;
            var y = ys[i];
            var edgeRow = i < rows.Length ? rows[i] : -1;
            double? start = null;
            for (var j = 0; j <= columns.Length; j++)
            {
                var open = j < columns.Length && edgeRow >= 0 && openHorizontal.Contains((columns[j], edgeRow));
                if (j < columns.Length && !open)
                {
                    start ??= xs[j];
                    continue;
                }
                if (start is { } from)
                    Bar(from, y, (j < columns.Length ? xs[j] : right) - from, 1);
                start = null;
            }
        }
        for (var j = 0; j <= columns.Length; j++)
        {
            if (j < columns.Length && print.ColumnWidth(columns[j]) == 0)
                continue;
            var x = xs[j];
            var edgeColumn = j < columns.Length ? columns[j] : -1;
            double? start = null;
            for (var i = 0; i <= rows.Length; i++)
            {
                var open = i < rows.Length && edgeColumn >= 0 && openVertical.Contains((rows[i], edgeColumn));
                if (i < rows.Length && !open)
                {
                    start ??= ys[i];
                    continue;
                }
                if (start is { } from)
                    Bar(x, from, 1, (i < rows.Length ? ys[i] : bottom) - from);
                start = null;
            }
        }
    }

    /// <summary>The row numbers and column letters, framed by lines of 8 pixels on the edges between them.</summary>
    void Headings()
    {
        var font = styles.DefaultFont;
        var family = PrintMetrics.FamilyOf(font, styles);
        var pixels = print.FontPixels(font.Size);
        var resolved = FontResolver.Default.Resolve(family, font.Bold, font.Italic);
        var widths = print.Metrics.Widths(family, font.Family, pixels, font.Bold, font.Italic);
        var vertical = PrintMetrics.Vertical(resolved.Data, pixels);
        var line = print.HeadingHeight;
        var (headingRight, headingBottom) = (cellsLeft, cellsTop);
        // The edges between the row numbers and between the column letters, and the two that part them from the cells.
        Bar(cellsLeft - 4, cellsTop - 4, 8, ys[^1] - cellsTop + 4);
        Bar(cellsLeft - 4, cellsTop - 4, xs[^1] - cellsLeft + 8, 8);
        for (var i = 0; i < rows.Length; i++)
        {
            if (print.RowHeight(rows[i]) == 0)
                continue;
            if (i > 0)
                Bar(left, ys[i] - 4, headingRight - left, 8);
            var label = (rows[i] + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
            Label(label, left, headingRight, ys[i], ys[i + 1], widths, resolved, pixels, vertical, line);
        }
        for (var j = 0; j < columns.Length; j++)
        {
            if (print.ColumnWidth(columns[j]) == 0)
                continue;
            if (j > 0)
                Bar(xs[j] - 4, top, 8, headingBottom - top);
            Label(CellRef.ColumnName(columns[j]), xs[j], xs[j + 1], top, headingBottom, widths, resolved, pixels, vertical, line);
        }
    }

    void Label(string text, double from, double to, double rowTop, double rowBottom, FontWidths widths, ResolvedFont font, int pixels,
        (int Ascent, int Descent, int Leading) vertical, int line)
    {
        var width = widths.Width(text);
        var x = from + Math.Floor((to - from - width) / 2) + 4;
        var baseline = rowBottom - (line - vertical.Ascent - vertical.Leading - 3);
        var text1 = Text(text, x, baseline, widths, font, pixels, RgbColor.Black, bold: false, italic: false);
        items.Add(new ClipItem(from * Pt, rowTop * Pt, (to - from) * Pt, (rowBottom - rowTop) * Pt, [text1]));
    }

    /// <summary>The frame of 8 pixels on the outer edges of what the page prints.</summary>
    void Frame()
    {
        var (right, bottom) = (xs[^1], ys[^1]);
        Bar(left - 4, top - 4, right - left + 8, 8);
        Bar(left - 4, top - 4, 8, bottom - top + 8);
        Bar(left - 4, bottom - 4, right - left + 8, 8);
        Bar(right - 4, top - 4, 8, bottom - top + 8);
    }

    /// <summary>The texts of the cells on the page, each in its cell or over the empty cells it flows into.</summary>
    void Texts(List<SceneItem> texts)
    {
        var padding = print.Padding;
        for (var i = 0; i < rows.Length; i++)
        {
            var row = rows[i];
            if (print.RowHeight(row) == 0 || sheet.Cells.Row(row) is not { Count: > 0 } line)
                continue;
            for (var j = 0; j < columns.Length; j++)
            {
                var column = columns[j];
                ref var cell = ref sheet.Cells.Find(row, column);
                if (Unsafe.IsNullRef(ref cell) || cell.Kind == ValueKind.Empty || print.ColumnWidth(column) == 0)
                    continue;
                var merged = MergedAt(row, column);
                if (merged is { } m && (m.Row != row || m.Column != column))
                    continue;
                var text = sheet.Text(row, column, 100);
                if (text.Length == 0)
                    continue;
                Cell(texts, row, i, j, cell.Kind, text, merged, padding);
            }
        }
    }

    void Cell(List<SceneItem> texts, int row, int i, int j, ValueKind kind, string text, RangeRef? merged, int padding)
    {
        var format = sheet.Style(row, columns[j]);
        var font = format.Font;
        var family = PrintMetrics.FamilyOf(font, styles);
        var pixels = print.FontPixels(font.Size);
        var resolved = FontResolver.Default.Resolve(family, font.Bold, font.Italic);
        var widths = print.Metrics.Widths(family, font.Family, pixels, font.Bold, font.Italic);
        var width = widths.Width(text);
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
        var (first, last, firstRow, lastRow) = (j, j, i, i);
        if (merged is { } m)
        {
            last = LastOnPage(columnAt, columns, m.LastColumn, j);
            lastRow = LastOnPage(rowAt, rows, m.LastRow, i);
        }
        double cellLeft = xs[first], cellRight = xs[last + 1];
        double rowTop = ys[firstRow], rowBottom = ys[lastRow + 1];
        var indent = alignment.Indent > 0 ? alignment.Indent * 3 * print.Metrics.Widths(print.Metrics.FontName, styles.DefaultFont.Family,
            print.FontPixels(styles.DefaultFont.Size), false, false).Width(' ') : 0;
        double x = horizontal switch
        {
            HorizontalAlignment.Right => cellRight - padding - width - indent,
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => cellLeft + Math.Floor((cellRight - cellLeft - width) / 2) + 4,
            _ => cellLeft + padding + indent,
        };
        // A text too wide for its cell flows over the empty cells beside it.
        var (clipLeft, clipRight) = (cellLeft, cellRight);
        if (kind == ValueKind.Text && merged == null && !alignment.WrapText && !alignment.ShrinkToFit && alignment.TextRotation == 0
            && horizontal is HorizontalAlignment.Left or HorizontalAlignment.Right or HorizontalAlignment.Center or HorizontalAlignment.General)
        {
            if (x + width > cellRight - padding && horizontal != HorizontalAlignment.Right)
            {
                var k = j;
                while (k + 1 < columns.Length && columns[k + 1] == columns[k] + 1 && Empty(row, columns[k + 1]) && x + width > xs[k + 1] - padding)
                {
                    k++;
                    openVertical.Add((row, columns[k]));
                }
                clipRight = xs[k + 1];
            }
            if (x < cellLeft + padding && horizontal != HorizontalAlignment.Left)
            {
                var k = j;
                while (k - 1 >= 0 && columns[k - 1] == columns[k] - 1 && Empty(row, columns[k - 1]) && x < xs[k] + padding)
                {
                    openVertical.Add((row, columns[k]));
                    k--;
                }
                clipLeft = xs[k];
            }
        }
        var data = resolved.Data;
        var (ascent, descent, leading) = PrintMetrics.Vertical(data, pixels);
        var lineHeight = PrintMetrics.Scaled(font.Name == styles.DefaultFont.Name && font.Size == styles.DefaultFont.Size
            ? print.Metrics.PrinterRow : print.Metrics.RowOf(family, font.Size, font.Bold, font.Italic), print.Scale);
        var bottomBaseline = rowBottom - (lineHeight - ascent - leading - 3);
        var topBaseline = rowTop + 4 + leading + ascent;
        var baseline = alignment.Vertical switch
        {
            VerticalAlignment.Top => topBaseline,
            VerticalAlignment.Center or VerticalAlignment.Justify or VerticalAlignment.Distributed => Math.Ceiling((topBaseline + bottomBaseline) / 2),
            _ => bottomBaseline,
        };
        _ = descent;
        var color = font.Color is { } c && styles.Resolve(c) is { } rgb ? Rgb(rgb) : RgbColor.Black;
        var item = Text(text, x, baseline, widths, resolved, pixels, color, font.Bold, font.Italic);
        texts.Add(new ClipItem(clipLeft * Pt, rowTop * Pt, (clipRight - clipLeft) * Pt, (rowBottom - rowTop) * Pt, [item]));
    }

    /// <summary>The index on the page of the last row or column up to one of the sheet's, from an index on the page.</summary>
    static int LastOnPage(Dictionary<int, int> at, int[] list, int last, int from)
    {
        var index = from;
        while (index + 1 < list.Length && list[index + 1] <= last)
            index++;
        return index;
    }

    /// <summary>Whether a cell holds nothing a text could not flow over.</summary>
    bool Empty(int row, int column)
    {
        ref var cell = ref sheet.Cells.Find(row, column);
        return (Unsafe.IsNullRef(ref cell) || cell.Kind == ValueKind.Empty) && MergedAt(row, column) == null;
    }

    static TextItem Text(string text, double x, double baseline, FontWidths widths, ResolvedFont font, int pixels, RgbColor color, bool bold, bool italic)
    {
        var positions = new double[text.Length + 1];
        var advance = 0;
        for (var i = 0; i < text.Length; i++)
        {
            positions[i] = advance * Pt;
            if (char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
            {
                positions[i + 1] = advance * Pt;
                advance += widths.Width(char.ConvertToUtf32(text[i], text[i + 1]));
                i++;
                continue;
            }
            advance += widths.Width(text[i]);
        }
        positions[text.Length] = advance * Pt;
        return new TextItem(text, x * Pt, positions, baseline * Pt, font.Data, pixels * Pt, color)
        {
            Bold = bold,
            Italic = italic,
            Width = advance * Pt,
        };
    }

    static RgbColor Rgb(uint rgb) => new((rgb >> 16 & 0xFF) / 255.0, (rgb >> 8 & 0xFF) / 255.0, (rgb & 0xFF) / 255.0);

    void Rect(double x, double y, double width, double height) => items.Add(new RectItem(x * Pt, y * Pt, width * Pt, height * Pt, RgbColor.Black));

    /// <summary>
    /// A line as Excel prints gridlines, headings' edges and frames: its pixels filled, and a stroke 0.14 points wide
    /// through the middle of its first row (or column) of pixels, from the middle of its first pixel to the middle of its
    /// last, with square ends; viewers draw that stroke at least a pixel wide at any zoom.
    /// </summary>
    void Bar(double x, double y, double width, double height)
    {
        if (width <= 0 || height <= 0)
            return;
        Rect(x, y, width, height);
        const double cap = Hairline / 2;
        if (width >= height)
            items.Add(new LineItem((x + 0.5) * Pt - cap, (y + 0.5) * Pt, (x + width - 0.5) * Pt + cap, (y + 0.5) * Pt, Hairline, RgbColor.Black));
        else
            items.Add(new LineItem((x + 0.5) * Pt, (y + 0.5) * Pt - cap, (x + 0.5) * Pt, (y + height - 0.5) * Pt + cap, Hairline, RgbColor.Black));
    }

    /// <summary>The width in points of the strokes Excel draws along its lines.</summary>
    const double Hairline = 0.14;
}
