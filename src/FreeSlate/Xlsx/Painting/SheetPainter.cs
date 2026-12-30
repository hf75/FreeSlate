using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Draws a part of a sheet, some of its rows and columns, as Excel draws it: on a page of the printer
/// (Printing.PagePainter) or on the screen (ScreenPainter). Both draw the same cells by the same rules in pixels of
/// their own; where Excel draws them otherwise on the one than on the other, the painters say how. All places are those
/// of the lines between the cells: on the printer a cell begins with its line, on the screen after it. The places of a
/// sheet from right to left are those it would have from left to right, turned round where something is drawn (see
/// <see cref="SheetFlow"/>); only the texts are laid out in the turned cells.
/// </summary>
abstract partial class SheetPainter
{
    protected readonly SheetDevice device;
    protected readonly Worksheet sheet;
    protected readonly Stylesheet styles;
    protected readonly SvgPaint paint;
    protected List<SceneItem> items = [];

    /// <summary>The points of one of the device's pixels, and its CSS pixels: the unit of the rectangles of shapes in a scene.</summary>
    protected readonly double Pt, Css;

    /// <summary>The way the columns run.</summary>
    protected SheetFlow flow;

    /// <summary>The rows and columns of the part, in order, and the lines before each and after the last, in pixels.</summary>
    protected readonly int[] rows, columns;
    protected readonly double[] ys, xs;

    /// <summary>
    /// The formats and merged ranges of the part's cells and of the cells around them, at [i + 1, j + 1] for the part's
    /// row i and column j (-1 and the count stand for the sheet's rows and columns beside the part); null outside the
    /// sheet and for cells that are not merged.
    /// </summary>
    protected readonly CellFormat?[,] formats;
    readonly RangeRef?[,] merges;

    /// <summary>The labels of pivot tables a page repeats in empty cells, by the cells' places in the sheet; null for none.</summary>
    protected Dictionary<(int Row, int Column), RepeatedLabel>? repeated;

    /// <summary>The data bars and icons of the part's cells, by their indexes in the part.</summary>
    readonly DataBar?[,] bars;
    readonly CellIcon?[,] icons;

    /// <summary>The edges of the cells in the part and beside it whose borders a conditional format gives, and those the style of a table does.</summary>
    readonly byte[,] conditional, styled;

    const byte LeftEdge = 1, RightEdge = 2, TopEdge = 4, BottomEdge = 8;

    /// <summary>
    /// How strong what gives a cell its line at an edge is beside what gives a neighbour its one there: a conditional
    /// format, the cell's own format, or a part of a table's style, those by their strength among the style's.
    /// </summary>
    byte Rank(int i, int j, byte edge) => (conditional[i + 1, j + 1] & edge) != 0 ? ByCondition
        : (styled[i + 1, j + 1] & edge) != 0 ? device.Tables.Strength(SheetRow(i), SheetColumn(j), (Sides)edge) : ByCell;

    protected const byte ByCondition = 255, ByCell = 254;

    /// <summary>
    /// The gridlines left out, by indexes in the part: the vertical one on the edge before column Edge (the count for
    /// the last edge) in row Row, the horizontal one on the edge above row Edge in column Column.
    /// </summary>
    protected readonly HashSet<(int Row, int Edge)> openVertical = [];
    protected readonly HashSet<(int Column, int Edge)> openHorizontal = [];

    /// <summary>The vertical edges texts flow over: neither their gridlines nor their borders print (c-overflow).</summary>
    protected readonly HashSet<(int Row, int Edge)> crossed = [];

    void Cross(int i, int edge)
    {
        openVertical.Add((i, edge));
        crossed.Add((i, edge));
    }

    /// <summary>The rectangles the borders cover, in printer pixels: gridlines leave them out.</summary>
    readonly List<(double X, double Y, double Width, double Height)> covered = [];

    /// <summary>Whether the first of the part's columns are no neighbours of the others (print titles beside a page's own).</summary>
    protected virtual bool Apart => false;

    /// <summary>How many pixels wide a line is that is so many times as wide as a thin one: medium ones are twice, thick and double ones three times.</summary>
    protected abstract int LineWidth(int thins);

    /// <summary>How many pixels wide a thin line is.</summary>
    protected int Thin => LineWidth(1);

    /// <summary>The colors of what has none of its own: texts and lines, and the ground they stand on.</summary>
    protected virtual RgbColor Ink => RgbColor.Black;

    protected virtual RgbColor Ground => RgbColor.White;

    protected SheetPainter(SheetDevice device, SvgPaint paint, SheetFlow flow, int[] rows, int[] columns, double left, double top)
    {
        this.device = device;
        this.paint = paint;
        this.flow = flow;
        this.rows = rows;
        this.columns = columns;
        sheet = device.Sheet;
        styles = sheet.Workbook.Styles;
        (Pt, Css) = (device.Point, device.Point * 96 / 72);
        xs = new double[columns.Length + 1];
        xs[0] = left;
        for (var i = 0; i < columns.Length; i++)
            xs[i + 1] = xs[i] + device.ColumnWidth(columns[i]);
        ys = new double[rows.Length + 1];
        ys[0] = top;
        for (var i = 0; i < rows.Length; i++)
            ys[i + 1] = ys[i] + device.RowHeight(rows[i]);

        formats = new CellFormat?[rows.Length + 2, columns.Length + 2];
        merges = new RangeRef?[rows.Length + 2, columns.Length + 2];
        bars = new DataBar?[rows.Length, columns.Length];
        conditional = new byte[rows.Length + 2, columns.Length + 2];
        styled = new byte[rows.Length + 2, columns.Length + 2];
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
                var style = sheet.Style(row, column);
                if (!device.Tables.IsEmpty && device.Tables.Apply(row, column, style) is var given && !ReferenceEquals(given, style))
                {
                    styled[i + 1, j + 1] = Changed(style.Border, given.Border);
                    style = given;
                }
                if (device.Conditions.IsEmpty)
                    formats[i + 1, j + 1] = style;
                else
                {
                    var format = device.Conditions.Apply(row, column, style, out var bar, out var icon);
                    formats[i + 1, j + 1] = format;
                    if (i >= 0 && i < rows.Length && j >= 0 && j < columns.Length)
                        (bars[i, j], icons[i, j]) = (bar, icon);
                    if (!ReferenceEquals(format, style) && !Exact(device))
                        conditional[i + 1, j + 1] = Changed(style.Border, format.Border);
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

    static byte Changed(Styles.CellBorder was, Styles.CellBorder now) =>
        (byte)((was.Left != now.Left ? LeftEdge : 0) | (was.Right != now.Right ? RightEdge : 0) | (was.Top != now.Top ? TopEdge : 0) | (was.Bottom != now.Bottom ? BottomEdge : 0));

    /// <summary>A cell's format as it prints, with what its table's style and its conditional formats make of it.</summary>
    protected CellFormat Style(int row, int column) => device.Style(row, column);

    /// <summary>The sheet's row at an index on the page, the rows beside the page at -1 and at the count.</summary>
    int SheetRow(int i) => rows.Length == 0 ? -1 : i < 0 ? NextTo(rows[0], -1) : i >= rows.Length ? NextTo(rows[^1], 1) : rows[i];

    /// <summary>The row above or below another where the device shows them.</summary>
    int NextTo(int row, int step) => device.Order is { } order ? order.Row(order.Place(row) + step) : row + step;

    int SheetColumn(int j) => columns.Length == 0 ? -1 : j < 0 ? columns[0] - 1 : j >= columns.Length ? columns[^1] + 1 : columns[j];

    /// <summary>The format of a cell on the page or beside it, by its indexes on the page.</summary>
    protected CellFormat? Format(int i, int j) => formats[i + 1, j + 1];

    /// <summary>The merged range a cell on the page or beside it belongs to, by its indexes on the page.</summary>
    protected RangeRef? Merge(int i, int j) => merges[i + 1, j + 1];

    /// <summary>Merged cells and pivot tables like outlines: the gridlines inside them are left out.</summary>
    protected void Merges()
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
        foreach (var range in device.Labels.Plain)
        {
            for (var i = 0; i < rows.Length; i++)
            {
                for (var j = 0; j < columns.Length && rows[i] >= range.Row && rows[i] <= range.LastRow; j++)
                {
                    if (columns[j] < range.Column || columns[j] > range.LastColumn)
                        continue;
                    if (j > 0 && columns[j - 1] >= range.Column)
                        openVertical.Add((i, j));
                    if (i > 0 && rows[i - 1] >= range.Row)
                        openHorizontal.Add((j, i));
                }
            }
        }
    }

    protected void Gridlines()
    {
        var right = xs[^1];
        var bottom = ys[^1];
        // Horizontal lines at the top of every row and at the bottom of the last, broken where they are left out.
        for (var i = 0; i <= rows.Length; i++)
        {
            if (i < rows.Length && device.RowHeight(rows[i]) == 0)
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
            if (j < columns.Length && device.ColumnWidth(columns[j]) == 0)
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

    /// <summary>The pixels of a gridline.</summary>
    protected abstract void Gridline(double x, double y, double width, double height);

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
                Gridline(a, y, b - a, 1);
            else
                Gridline(x, a, 1, b - a);
        }
    }

    /// <summary>Windows sets the characters of a text one by one: no ligatures, no kerning.</summary>
    internal static readonly string[] Plain = ["-kern", "-liga", "-clig", "-calt", "-dlig", "-hlig"];

    /// <summary>A text from a point on its baseline, its characters as wide as the device's font makes them, in whole pixels.</summary>
    protected TextItem Text(string text, double x, double baseline, FontWidths widths, ResolvedFont font, int pixels, RgbColor color, bool bold, bool italic) =>
        Text(text, x, baseline, widths, font, pixels, Pt, color, bold, italic);

    /// <summary>A text whose place and size are in pixels of so many points.</summary>
    internal static TextItem Text(string text, double x, double baseline, FontWidths widths, ResolvedFont font, int pixels, double point, RgbColor color, bool bold, bool italic)
    {
        var positions = new double[text.Length + 1];
        var advance = 0.0;
        for (var i = 0; i < text.Length; i++)
        {
            positions[i] = advance * point;
            if (char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
            {
                positions[i + 1] = advance * point;
                advance += widths.Exact(char.ConvertToUtf32(text[i], text[i + 1]));
                i++;
                continue;
            }
            advance += widths.Exact(text[i]);
        }
        positions[text.Length] = advance * point;
        return new TextItem(text, x * point, positions, baseline * point, font.Data, (widths as Printing.SaidWidths)?.Size * point ?? pixels * point, color)
        {
            Bold = bold,
            Italic = italic,
            Width = advance * point,
            Features = Plain,
        };
    }

    protected static RgbColor Rgb(uint rgb) => new((rgb >> 16 & 0xFF) / 255.0, (rgb >> 8 & 0xFF) / 255.0, (rgb & 0xFF) / 255.0);

    /// <summary>A color of the workbook, or the one given where it names none (automatic) or one not known.</summary>
    protected RgbColor Color(StyleColor? color, RgbColor otherwise) => blackened ? Ink : color is { } c && styles.Resolve(c) is { } rgb ? Rgb(rgb) : otherwise;

    /// <summary>
    /// Whether the texts and the lines of cells are black whatever their formats say: on a page that prints in black and white. The
    /// fills, data bars, icons, sparklines, pictures and check boxes of cells are not there then, nor in a draft (<see cref="bare"/>).
    /// </summary>
    protected bool blackened;

    /// <summary>Whether cells show their texts alone, without any of that.</summary>
    protected bool bare;

    protected void Rect(double x, double y, double width, double height) => Rect(x, y, width, height, RgbColor.Black);

    protected void Rect(double x, double y, double width, double height, RgbColor color) =>
        items.Add(new RectItem(flow.X(x, width) * Pt, y * Pt, width * Pt, height * Pt, color));
}
