using System.Globalization;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// Draws a page of a sheet as Excel prints it (catalog: engine.output), measured against Excel 16's PDF at 600 pixels per
/// inch (tests/corpus/xlsx/print). Excel draws the cells' fills first, then their texts, the gridlines and the borders,
/// then the headings and the frame; the header and footer come last (the cells' parts are in PagePainter.Cells and
/// PagePainter.Texts).
/// <list type="bullet">
/// <item>Gridlines are a pixel wide at the left and top edges of the cells, with one more at the right and bottom end;
/// they leave out the insides of merged cells, the edges of filled cells, the edges a text flows over and wherever a
/// border lies.</item>
/// <item>Headings are framed by lines of 8 pixels on the edges between their labels, and a frame of 8 pixels stands on
/// the outer edges of what prints.</item>
/// </list>
/// </summary>
sealed partial class PagePainter
{
    const double Pt = Paper.Point;

    /// <summary>CSS pixels of a printer pixel: the unit of the rectangles of shapes in a scene.</summary>
    const double Css = Pt * 96 / 72;

    readonly SheetPrint print;
    readonly PrintPage page;
    readonly Worksheet sheet;
    readonly Stylesheet styles;
    readonly PrintJob job;
    readonly List<SceneItem> items = [];

    /// <summary>The rows and columns on the page, in order, and the edges before each and after the last, in printer pixels.</summary>
    readonly int[] rows, columns;
    readonly double[] ys, xs;

    /// <summary>The top left of what the page prints (with the headings) and of its cells.</summary>
    readonly double left, top, cellsLeft, cellsTop;

    /// <summary>
    /// The formats and merged ranges of the page's cells and of the cells around them, at [i + 1, j + 1] for the page's
    /// row i and column j (-1 and the count stand for the sheet's rows and columns beside the page); null outside the
    /// sheet and for cells that are not merged.
    /// </summary>
    readonly CellFormat?[,] formats;
    readonly RangeRef?[,] merges;

    /// <summary>The data bars and icons of the page's cells, by their indexes on the page.</summary>
    readonly DataBar?[,] bars;
    readonly CellIcon?[,] icons;

    /// <summary>The edges of the cells on the page and beside it whose borders a conditional format gives.</summary>
    readonly byte[,] conditional;

    const byte LeftEdge = 1, RightEdge = 2, TopEdge = 4, BottomEdge = 8;

    bool Conditional(int i, int j, byte edge) => (conditional[i + 1, j + 1] & edge) != 0;

    /// <summary>
    /// The gridlines left out, by indexes on the page: the vertical one on the edge before column Edge (the count for
    /// the last edge) in row Row, the horizontal one on the edge above row Edge in column Column.
    /// </summary>
    readonly HashSet<(int Row, int Edge)> openVertical = [];
    readonly HashSet<(int Column, int Edge)> openHorizontal = [];

    /// <summary>The vertical edges texts flow over: neither their gridlines nor their borders print (c-overflow).</summary>
    readonly HashSet<(int Row, int Edge)> crossed = [];

    void Cross(int i, int edge)
    {
        openVertical.Add((i, edge));
        crossed.Add((i, edge));
    }

    /// <summary>The rectangles the borders cover, in printer pixels: gridlines leave them out.</summary>
    readonly List<(double X, double Y, double Width, double Height)> covered = [];

    PagePainter(PrintPage page, PrintJob job)
    {
        this.page = page;
        this.job = job;
        print = page.Sheet;
        sheet = print.Sheet;
        styles = sheet.Workbook.Styles;
        rows = [.. page.RowList()];
        columns = [.. page.ColumnList()];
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

        formats = new CellFormat?[rows.Length + 2, columns.Length + 2];
        merges = new RangeRef?[rows.Length + 2, columns.Length + 2];
        bars = new DataBar?[rows.Length, columns.Length];
        conditional = new byte[rows.Length + 2, columns.Length + 2];
        icons = new CellIcon?[rows.Length, columns.Length];
        for (var i = -1; i <= rows.Length; i++)
        {
            var row = SheetRow(i);
            if ((uint)row >= Grid.Rows)
                continue;
            for (var j = -1; j <= columns.Length; j++)
            {
                var column = SheetColumn(j);
                if ((uint)column >= Grid.Columns)
                    continue;
                if (print.Conditions.IsEmpty)
                    formats[i + 1, j + 1] = sheet.Style(row, column);
                else
                {
                    var style = sheet.Style(row, column);
                    var format = print.Conditions.Apply(row, column, style, out var bar, out var icon);
                    formats[i + 1, j + 1] = format;
                    if (i >= 0 && i < rows.Length && j >= 0 && j < columns.Length)
                        (bars[i, j], icons[i, j]) = (bar, icon);
                    if (!ReferenceEquals(format, style))
                    {
                        var (was, now) = (style.Border, format.Border);
                        conditional[i + 1, j + 1] = (byte)((was.Left != now.Left ? LeftEdge : 0) | (was.Right != now.Right ? RightEdge : 0)
                                                           | (was.Top != now.Top ? TopEdge : 0) | (was.Bottom != now.Bottom ? BottomEdge : 0));
                    }
                }
            }
        }
        foreach (var range in sheet.MergedRanges)
        {
            for (var i = -1; i <= rows.Length; i++)
            {
                var row = SheetRow(i);
                if (row < range.Row || row > range.LastRow)
                    continue;
                for (var j = -1; j <= columns.Length; j++)
                {
                    var column = SheetColumn(j);
                    if (column >= range.Column && column <= range.LastColumn)
                        merges[i + 1, j + 1] = range;
                }
            }
        }
    }

    /// <summary>A cell's format as it prints, with what its conditional formats make of it.</summary>
    CellFormat Style(int row, int column) =>
        print.Conditions.IsEmpty ? sheet.Style(row, column) : print.Conditions.Apply(row, column, sheet.Style(row, column), out _, out _);

    /// <summary>The sheet's row at an index on the page, the rows beside the page at -1 and at the count.</summary>
    int SheetRow(int i) => rows.Length == 0 ? -1 : i < 0 ? rows[0] - 1 : i >= rows.Length ? rows[^1] + 1 : rows[i];

    int SheetColumn(int j) => columns.Length == 0 ? -1 : j < 0 ? columns[0] - 1 : j >= columns.Length ? columns[^1] + 1 : columns[j];

    /// <summary>The format of a cell on the page or beside it, by its indexes on the page.</summary>
    CellFormat? Format(int i, int j) => formats[i + 1, j + 1];

    /// <summary>The merged range a cell on the page or beside it belongs to, by its indexes on the page.</summary>
    RangeRef? Merge(int i, int j) => merges[i + 1, j + 1];

    /// <summary>A page's scene: its cells, gridlines, headings, frame, header and footer.</summary>
    public static PageScene Paint(PrintPage page, PrintJob job, int number, string paper)
    {
        var painter = new PagePainter(page, job);
        var scene = new PageScene { Number = number, Paper = paper, Width = page.Sheet.PageWidth * Pt, Height = page.Sheet.PageHeight * Pt };
        painter.Draw();
        scene.Items.AddRange(painter.items);
        scene.Keeps = painter.keeps;
        return scene;
    }

    void Draw()
    {
        if (sheet.Kind == SheetKind.Chart)
        {
            ChartSheet();
            HeaderFooter.Draw(page, job, items);
            return;
        }
        Merges();
        Fills();
        Marks();
        Sparklines();
        Texts();
        var borders = Borders();
        if (print.Settings.Gridlines)
            Gridlines();
        items.AddRange(borders);
        Drawings();
        if (print.Settings.Headings)
            Headings();
        if (print.Framed)
            Frame();
        HeaderFooter.Draw(page, job, items);
    }

    /// <summary>Merged cells: the gridlines inside them are left out.</summary>
    void Merges()
    {
        for (var i = 0; i < rows.Length; i++)
        {
            for (var j = 0; j < columns.Length; j++)
            {
                if (Merge(i, j) is not { } range)
                    continue;
                if (j > 0 && Merge(i, j - 1) == range)
                    openVertical.Add((i, j));
                if (i > 0 && Merge(i - 1, j) == range)
                    openHorizontal.Add((j, i));
            }
        }
    }

    void Gridlines()
    {
        var right = xs[^1];
        var bottom = ys[^1];
        // Horizontal lines at the top of every row and at the bottom of the last, broken where they are left out.
        for (var i = 0; i <= rows.Length; i++)
        {
            if (i < rows.Length && print.RowHeight(rows[i]) == 0)
                continue;
            var y = ys[i];
            double? start = null;
            for (var j = 0; j <= columns.Length; j++)
            {
                var open = j < columns.Length && openHorizontal.Contains((j, i));
                if (j < columns.Length && !open)
                {
                    start ??= xs[j];
                    continue;
                }
                if (start is { } from)
                    Gridline(from, y, (j < columns.Length ? xs[j] : right) - from, horizontal: true);
                start = null;
            }
        }
        for (var j = 0; j <= columns.Length; j++)
        {
            if (j < columns.Length && print.ColumnWidth(columns[j]) == 0)
                continue;
            var x = xs[j];
            double? start = null;
            for (var i = 0; i <= rows.Length; i++)
            {
                var open = i < rows.Length && openVertical.Contains((i, j));
                if (i < rows.Length && !open)
                {
                    start ??= ys[i];
                    continue;
                }
                if (start is { } from)
                    Gridline(x, from, (i < rows.Length ? ys[i] : bottom) - from, horizontal: false);
                start = null;
            }
        }
    }

    /// <summary>A piece of a gridline, without the parts borders cover (tests/corpus/xlsx/print/c-borders-grid).</summary>
    void Gridline(double x, double y, double length, bool horizontal)
    {
        var pieces = new List<(double From, double To)> { horizontal ? (x, x + length) : (y, y + length) };
        foreach (var (cx, cy, cw, ch) in covered)
        {
            // The rectangle crosses the line's one row (or column) of pixels: what it covers of the line goes.
            var crosses = horizontal ? cy <= y && y < cy + ch : cx <= x && x < cx + cw;
            if (!crosses)
                continue;
            var (from, to) = horizontal ? (cx, cx + cw) : (cy, cy + ch);
            for (var k = pieces.Count - 1; k >= 0; k--)
            {
                var (a, b) = pieces[k];
                if (to <= a || from >= b)
                    continue;
                pieces.RemoveAt(k);
                if (from > a)
                    pieces.Add((a, from));
                if (to < b)
                    pieces.Add((to, b));
            }
        }
        foreach (var (a, b) in pieces.OrderBy(p => p.From))
        {
            if (horizontal)
                Bar(a, y, b - a, 1);
            else
                Bar(x, a, 1, b - a);
        }
    }

    /// <summary>The row numbers and column letters, framed by lines of 8 pixels on the edges between them.</summary>
    void Headings()
    {
        var font = styles.DefaultFont;
        var family = PrintMetrics.FamilyOf(font, styles);
        var pixels = print.FontPixels(font.Size);
        var resolved = PrintMetrics.Font(family, font.Family, font.Bold, font.Italic);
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
            var label = (rows[i] + 1).ToString(CultureInfo.InvariantCulture);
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
        var label = Text(text, x, baseline, widths, font, pixels, RgbColor.Black, bold: false, italic: false);
        items.Add(new ClipItem(from * Pt, rowTop * Pt, (to - from) * Pt, (rowBottom - rowTop) * Pt, [label]));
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

    /// <summary>A text from a point on its baseline, its characters as wide as the printer's font makes them, in whole pixels.</summary>
    internal static readonly string[] Plain = ["-kern", "-liga", "-clig", "-calt", "-dlig", "-hlig"];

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
            // The printer's fonts set characters one by one: no ligatures, no kerning.
            Features = Plain,
        };
    }

    static RgbColor Rgb(uint rgb) => new((rgb >> 16 & 0xFF) / 255.0, (rgb >> 8 & 0xFF) / 255.0, (rgb & 0xFF) / 255.0);

    /// <summary>A color of the workbook, or the one given where it names none (automatic) or one not known.</summary>
    RgbColor Color(StyleColor? color, RgbColor otherwise) => color is { } c && styles.Resolve(c) is { } rgb ? Rgb(rgb) : otherwise;

    void Rect(double x, double y, double width, double height) => Rect(x, y, width, height, RgbColor.Black);

    void Rect(double x, double y, double width, double height, RgbColor color) =>
        items.Add(new RectItem(x * Pt, y * Pt, width * Pt, height * Pt, color));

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
