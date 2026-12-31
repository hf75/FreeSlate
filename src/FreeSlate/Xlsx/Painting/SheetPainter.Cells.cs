using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;
using DrawingGradient = FreeSlate.Drawing.GradientFill;
using DrawingStop = FreeSlate.Drawing.GradientStop;
using DrawingPattern = FreeSlate.Drawing.PatternFill;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The cells' fills and borders as Excel prints them, measured in its PDFs at 600 pixels per inch
/// (tests/corpus/xlsx/print/c-fills, c-patterns, c-borders, c-borders-meet, c-borders-grid):
/// <list type="bullet">
/// <item>A fill covers its cell and the pixels of the gridlines right of it and below it, which are left out around
/// it; a gradient lies a pixel higher. Patterns are tiles of 8 by 8 pixels laid from the page's corner.</item>
/// <item>A border stands on its edge: thin lines, dashes and dots are 8 pixels wide, medium ones 16, thick ones 24,
/// a hair a pixel; double lines are two of 8 pixels with 8 between them. Dashes and dots repeat from the page's corner.
/// Where two cells give the edge a line, the heavier one prints, the one of the cell right of or below the edge where
/// they weigh the same.</item>
/// <item>A line along an edge reaches a pixel beyond the cell where no other line meets its end, else into the line it
/// meets by half that line's width; the two lines of double borders meet the double lines across them at their
/// corners.</item>
/// </list>
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>One ground of cells side by side: the rows and columns it covers, and its color where cells beside and below it could share it.</summary>
    sealed class CellGround(CellFill fill, RgbColor? color, int row, int column, int lastRow, int lastColumn)
    {
        public CellFill Fill => fill;
        public RgbColor? Color => color;
        public int Row => row;
        public int Column => column;
        public int LastRow { get; set; } = lastRow;
        public int LastColumn { get; set; } = lastColumn;
    }

    /// <summary>
    /// The fills of the page's cells; those of merged cells are their first cell's, over the whole range. Cells of one color side by side and one below the other are filled at once, so that no seam
    /// shows between them where a page is drawn in few dots, as Excel does in its PDF files too. Each ground covers the lines at its right and bottom end, which the next ones cover again: so one goes
    /// on below only while the one at its left begins no later.
    /// </summary>
    protected void Fills()
    {
        // In a picture of cells the lines before the first ones are not covered (measured).
        var line = device.Nesting != null && !device.OnPaper ? 1 : 0;
        var grounds = new List<CellGround>();
        var (above, before) = (new CellGround?[columns.Length], -1);
        for (var i = 0; i < rows.Length; i++)
        {
            if (ys[i + 1] <= ys[i])
            {
                // Merged cells may still begin here.
                Row(i, above);
                continue;
            }
            var now = new CellGround?[columns.Length];
            Row(i, now);
            above = now;
            before = i;
        }
        foreach (var ground in grounds)
        {
            var (i, j) = (ground.Row, ground.Column);
            Fill(ground.Fill, j > 0 ? xs[j] : xs[0] + line, i > 0 ? ys[i] : ys[0] + line, xs[ground.LastColumn + 1], ys[ground.LastRow + 1]);
        }
        SlantedFills();

        void Row(int i, CellGround?[] now)
        {
            CellGround? last = null, open = null;
            // A run of cells of one color goes on with the ground above where that is as wide.
            void Close()
            {
                if (open is not { } run)
                    return;
                if (before >= 0 && above[run.Column] is { } over && over.Color == run.Color && over.Column == run.Column && over.LastColumn == run.LastColumn && over.LastRow == before && (last == null || last.Row <= over.Row))
                {
                    over.LastRow = i;
                    run = over;
                }
                else
                    grounds.Add(run);
                for (var c = run.Column; c <= run.LastColumn; c++)
                    now[c] = run;
                (open, last) = (null, run);
            }
            for (var j = 0; j < columns.Length; j++)
            {
                var (lastRow, lastColumn) = (i, j);
                CellFormat? format;
                var merged = false;
                if (Merge(i, j) is { } range)
                {
                    merged = true;
                    // Filled once, from the range's first cell on the page.
                    if (i > 0 && Merge(i - 1, j) == range || j > 0 && Merge(i, j - 1) == range)
                    {
                        Close();
                        last = above[j] is { } reaching && reaching.LastRow >= i ? now[j] = reaching : now[j];
                        continue;
                    }
                    while (lastRow + 1 < rows.Length && Merge(lastRow + 1, j) == range)
                        lastRow++;
                    while (lastColumn + 1 < columns.Length && Merge(i, lastColumn + 1) == range)
                        lastColumn++;
                    format = Style(range.Row, range.Column);
                }
                else
                    format = Format(i, j);
                if (xs[lastColumn + 1] <= xs[j] || ys[lastRow + 1] <= ys[i])
                    continue;
                if (!Filled(format, out var fill) || SlantOf(i, j) != null)
                {
                    Close();
                    last = null;
                    continue;
                }
                for (var r = i; r <= lastRow; r++)
                {
                    openVertical.Add((r, j));
                    openVertical.Add((r, lastColumn + 1));
                }
                for (var c = j; c <= lastColumn; c++)
                {
                    openHorizontal.Add((c, i));
                    openHorizontal.Add((c, lastRow + 1));
                }
                if (!merged && fill.Gradient == null && fill.Pattern == FillPattern.Solid)
                {
                    var color = Color(fill.Foreground, Ink);
                    if (open != null && open.Color == color)
                    {
                        open.LastColumn = j;
                        continue;
                    }
                    Close();
                    open = new CellGround(fill, color, i, j, i, j);
                    continue;
                }
                Close();
                grounds.Add(last = new CellGround(fill, null, i, j, lastRow, lastColumn));
                for (var c = j; c <= lastColumn; c++)
                    now[c] = last;
            }
            Close();
        }
    }

    static bool Filled(CellFormat? format, [NotNullWhen(true)] out CellFill? fill) => (fill = format?.Fill) != null && (fill.Pattern != FillPattern.None || fill.Gradient != null);

    /// <summary>A fill over the cells from (x0, y0) to (x1, y1), with the pixels of the gridlines at its right and bottom end.</summary>
    void Fill(CellFill fill, double x0, double y0, double x1, double y1)
    {
        var (width, height) = (x1 + 1 - x0, y1 + 1 - y0);
        if (fill.Gradient is { } gradient)
        {
            var stops = gradient.Stops.Select(s => new DrawingStop(s.Position, Color(s.Color, RgbColor.Black))).OrderBy(s => s.Position).ToList();
            if (stops.Count == 0)
                return;
            // Excel's angle runs from corner to corner of the cell (45 degrees from its top left to its bottom right),
            // its path gradients from an inner rectangle out to the edges, which DrawingML gives as insets.
            var drawn = gradient.Path
                ? new DrawingGradient(stops, null, false, "rect", (gradient.Left, gradient.Top, 1 - gradient.Right, 1 - gradient.Bottom), (0, 0, 0, 0), true)
                : new DrawingGradient(stops, gradient.Degree, true, null, (0, 0, 0, 0), (0, 0, 0, 0), true);
            Shape(drawn, x0, y0 - GradientRise, width, height);
            return;
        }
        var foreground = Color(fill.Foreground, Ink);
        if (fill.Pattern == FillPattern.Solid)
        {
            Rect(x0, y0, width, height, foreground);
            return;
        }
        var background = Color(fill.Background, Ground);
        Shape(new DrawingPattern("excel", foreground, background) { Bits = Tile(fill.Pattern), Cell = Css }, x0, y0, width, height);
    }

    /// <summary>How many pixels higher than its cell a gradient lies.</summary>
    protected virtual int GradientRise => 1;

    /// <summary>
    /// A rectangle in pixels filled with a gradient or a pattern, its paint defined for HTML beside it. Both run on a sheet
    /// from right to left as they do on others (c-fills and c-patterns turned round).
    /// </summary>
    protected void Shape(Fill fill, double x, double y, double width, double height)
    {
        x = flow.X(x, width);
        var defs = new StringBuilder();
        var attributes = paint.Fill(fill, width * Css, height * Css, defs, offset: (x * Css, y * Css));
        if (defs.Length > 0)
            items.Add(new DefsItem(defs.ToString()));
        items.Add(new ShapeRectItem(x * Css, y * Css, width * Css, height * Css, fill, null, attributes));
    }

    /// <summary>The tile of a pattern as Excel prints it: 8 rows of 8 pixels, the leftmost the highest bit, set in the foreground.</summary>
    protected virtual byte[] Tile(FillPattern pattern) => Printed(pattern);

    internal static byte[] Printed(FillPattern pattern) => pattern switch
    {
        FillPattern.MediumGray => [0x88, 0x22, 0x88, 0x22, 0x88, 0x22, 0x88, 0x22],
        FillPattern.DarkGray => [0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55],
        FillPattern.LightGray => [0x88, 0x00, 0x22, 0x00, 0x88, 0x00, 0x22, 0x00],
        FillPattern.DarkHorizontal => [0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0x00, 0x00, 0x00],
        FillPattern.DarkVertical => [0xF0, 0xF0, 0xF0, 0xF0, 0xF0, 0xF0, 0xF0, 0xF0],
        FillPattern.DarkDown => [0xF0, 0x78, 0x3C, 0x1E, 0x0F, 0x87, 0xC3, 0xE1],
        FillPattern.DarkUp => [0x3C, 0x78, 0xF0, 0xE1, 0xC3, 0x87, 0x0F, 0x1E],
        FillPattern.DarkGrid => [0xF0, 0xF0, 0xF0, 0xF0, 0x0F, 0x0F, 0x0F, 0x0F],
        FillPattern.DarkTrellis => [0xFF, 0x7E, 0x3C, 0x7E, 0xFF, 0xE7, 0xC3, 0xE7],
        FillPattern.LightHorizontal => [0xFF, 0xFF, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00],
        FillPattern.LightVertical => [0xC0, 0xC0, 0xC0, 0xC0, 0xC0, 0xC0, 0xC0, 0xC0],
        FillPattern.LightDown => [0xC0, 0x60, 0x30, 0x18, 0x0C, 0x06, 0x03, 0x81],
        FillPattern.LightUp => [0x18, 0x30, 0x60, 0xC0, 0x81, 0x03, 0x06, 0x0C],
        FillPattern.LightGrid => [0xFF, 0xFF, 0xC0, 0xC0, 0xC0, 0xC0, 0xC0, 0xC0],
        FillPattern.LightTrellis => [0xD8, 0x70, 0x70, 0xD8, 0x8D, 0x07, 0x07, 0x8D],
        FillPattern.Gray125 => [0x80, 0x00, 0x08, 0x00, 0x80, 0x00, 0x08, 0x00],
        FillPattern.Gray0625 => [0x80, 0x00, 0x00, 0x00, 0x08, 0x00, 0x00, 0x00],
        _ => [0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF],
    };

    /// <summary>The line an edge prints: its style and color, and how many pixels wide it is (both lines of a double one and the room between).</summary>
    protected readonly record struct Edge(BorderStyle Style, RgbColor Color, int Width)
    {
        public bool IsNone => Style == BorderStyle.None;

        public bool IsDouble => Style == BorderStyle.Double;

        /// <summary>The line as a file of another program says it, a double one from the left or the top on; nothing for one of a workbook's own width.</summary>
        public SaidLine Said { get; init; }

        /// <summary>Of a double line the pixels its first line begins at from the edge, those the second begins at, and those that ends at; and how wide the first is.</summary>
        public (int Start, int Inner, int Outer, int First) Lines { get; init; }

        /// <summary>The strokes and rooms of a line a file says, in pixels, and where the first begins.</summary>
        public (double[] Strokes, double From)? Broken { get; init; }

        /// <summary>How heavy the line is where two cells give an edge one (c-borders-meet: thick over thin, double over thin, medium over dashed, dotted over hair).</summary>
        public int Weight => Style switch
        {
            BorderStyle.None => 0,
            BorderStyle.Hair => 1,
            BorderStyle.Dotted => 2,
            BorderStyle.DashDotDot => 3,
            BorderStyle.DashDot => 4,
            BorderStyle.Dashed => 5,
            BorderStyle.Thin => 6,
            BorderStyle.MediumDashDotDot => 7,
            BorderStyle.SlantDashDot => 8,
            BorderStyle.MediumDashDot => 9,
            BorderStyle.MediumDashed => 10,
            BorderStyle.Medium => 11,
            BorderStyle.Thick => 12,
            _ => 13,
        };
    }

    Edge EdgeOf(BorderEdge line)
    {
        var width = line.Style switch
        {
            BorderStyle.None => 0,
            BorderStyle.Hair => 1,
            BorderStyle.Thin or BorderStyle.Dashed or BorderStyle.Dotted or BorderStyle.DashDot or BorderStyle.DashDotDot => Thin,
            BorderStyle.Thick or BorderStyle.Double => LineWidth(3),
            _ => LineWidth(2),
        };
        return new(line.Style, Color(line.Color, Ink), width) { Lines = line.Style == BorderStyle.Double ? (-(width / 2), width - Thin - width / 2, width - width / 2, Thin) : default };
    }

    /// <summary>A line as wide as a file of another program says it.</summary>
    Edge EdgeOf(BorderEdge line, SaidLine said)
    {
        var edge = EdgeOf(line);
        if (said.Pen == SaidPen.None || edge.IsNone)
            return edge;
        int Pixels(double points) => Math.Max(1, (int)Math.Round(points / Pt * device.Percent / 100));
        if (!edge.IsDouble)
            return edge with { Said = said, Width = Pixels(said.Width) };
        var (first, gap, second) = (Pixels(said.Outer), Pixels(said.Gap), Pixels(said.Inner));
        var whole = first + gap + second;
        return edge with { Said = said, Width = whole, Lines = (-(whole / 2), first + gap - whole / 2, whole - whole / 2, first) };
    }

    /// <summary>The line a cell of the page or beside it has at one of its edges.</summary>
    Edge EdgeAt(int i, int j, byte side)
    {
        if (Look(i, j)?.Border is not { } border)
            return default;
        var line = side switch { LeftEdge => border.Left, RightEdge => border.Right, TopEdge => border.Top, _ => border.Bottom };
        if (line.Style == BorderStyle.None)
            return default;
        if (!device.OnPaper || device.Sheet.Workbook.Said is not { } file || (j >= -1 && j <= columns.Length && Rank(i, j, side) != ByCell) || file.BorderAt(device.Sheet, SheetRow(i), ColumnAt(j)) is var said && said == default)
            return EdgeOf(line);
        // The outer line of a double one is the first on the left and above, the second on the right and below.
        static SaidLine Reversed(SaidLine line) => line with { Outer = line.Inner, Inner = line.Outer };
        return EdgeOf(line, side switch
        {
            LeftEdge => said.Left,
            TopEdge => said.Top,
            RightEdge => said.Right.Pen == SaidPen.Double ? Reversed(said.Right) : said.Right,
            _ => said.Bottom.Pen == SaidPen.Double ? Reversed(said.Bottom) : said.Bottom,
        });
    }

    /// <summary>
    /// The lines on the page's edges: the vertical ones before column j (the count for the last edge) in row i at
    /// [i, j], the horizontal ones above row i (the count below the last) in column j at [i, j].
    /// </summary>
    Edge[,] vertical = new Edge[0, 0], horizontal = new Edge[0, 0];

    Edge Vertical(int i, int j) => i >= 0 && i < rows.Length ? vertical[i, j] : default;

    Edge Horizontal(int i, int j) => j >= 0 && j < columns.Length ? horizontal[i, j] : default;

    /// <summary>Whether any of the edges has a line, once they are found.</summary>
    bool? lined;

    /// <summary>Finds the lines of the edges, and says whether there are any.</summary>
    bool Lined()
    {
        if (lined is { } known)
            return known;
        vertical = new Edge[rows.Length, columns.Length + 1];
        horizontal = new Edge[rows.Length + 1, columns.Length];
        var any = false;
        for (var i = 0; i < rows.Length; i++)
        {
            for (var j = 0; j <= columns.Length; j++)
            {
                if (Merge(i, j - 1) is { } range && Merge(i, j) == range)
                    continue;
                // At the page's edges only its own cells' borders print (f-dxf's D3, its column I's border beside H);
                // a conditional format's border wins over its neighbour's (f-dxf's I3 above I4).
                vertical[i, j] = Heavier(j > 0 ? EdgeAt(i, j - 1, RightEdge) : default, j < columns.Length ? EdgeAt(i, j, LeftEdge) : default, Rank(i, j - 1, RightEdge), Rank(i, j, LeftEdge));
                any |= !vertical[i, j].IsNone;
            }
        }
        for (var i = 0; i <= rows.Length; i++)
        {
            for (var j = 0; j < columns.Length; j++)
            {
                if (Merge(i - 1, j) is { } range && Merge(i, j) == range)
                    continue;
                horizontal[i, j] = Heavier(i > 0 ? EdgeAt(i - 1, j, BottomEdge) : default, i < rows.Length ? EdgeAt(i, j, TopEdge) : default, Rank(i - 1, j, BottomEdge), Rank(i, j, TopEdge));
                any |= !horizontal[i, j].IsNone;
            }
        }
        lined = any;
        return any;
    }

    /// <summary>The borders of the page's cells and their diagonals, as items; what they cover goes into <see cref="covered"/>.</summary>
    protected List<SceneItem> Borders()
    {
        var drawn = new List<SceneItem>();
        if (Lined() | FindSlants())
        {
            // First those of slanted cells, since they take theirs from the level edges.
            var slanted = SlantedLines();
            for (var i = 0; i < rows.Length; i++)
            {
                if (device.RowHeight(rows[i]) == 0)
                    continue;
                for (var j = 0; j <= columns.Length; j++)
                {
                    // Texts flowing over an edge hide its line (c-overflow's A13).
                    if (!vertical[i, j].IsNone && !crossed.Contains((i, j)))
                        VerticalLine(i, j, drawn);
                }
            }
            for (var i = 0; i <= rows.Length; i++)
            {
                for (var j = 0; j < columns.Length; j++)
                {
                    if (!horizontal[i, j].IsNone && device.ColumnWidth(columns[j]) > 0)
                        HorizontalLine(i, j, drawn);
                }
            }
            drawn.AddRange(slanted);
        }
        Diagonals(drawn);
        return drawn;
    }

    /// <summary>
    /// The line of two cells' borders on the edge between them that prints: one a conditional format gives before the
    /// others, else the heavier; where they weigh the same a cell's own before that of a table's style, of two of a
    /// table's style that of the stronger part (c-drill), else the darker one (measured with 10 colors and 16 against grays). Of two
    /// lines a file of another program says the wider prints, then the double one, else the second (measured with LibreOffice 26.8).
    /// </summary>
    static Edge Heavier(Edge a, Edge b, byte firstBy, byte secondBy)
    {
        if (!a.IsNone && !b.IsNone && (firstBy == ByCondition) != (secondBy == ByCondition))
            return firstBy == ByCondition ? a : b;
        if (a.Said.Pen != SaidPen.None && b.Said.Pen != SaidPen.None)
            return a.Said.Width != b.Said.Width ? a.Said.Width > b.Said.Width ? a : b : a.IsDouble && !b.IsDouble ? a : b;
        return a.Weight != b.Weight ? a.Weight > b.Weight ? a : b : firstBy != secondBy ? firstBy > secondBy ? a : b : Darker(a.Color, b.Color) ? a : b;
    }

    /// <summary>
    /// Whether a color is darker than another as Excel weighs them: two parts of red, five of green, one of blue; of two that come to the same the one with more blue,
    /// then the one with more red.
    /// </summary>
    static bool Darker(RgbColor a, RgbColor b)
    {
        static (double, double, double) Light(RgbColor color) => (2 * color.R + 5 * color.G + color.B, -color.B, -color.R);
        return Light(a).CompareTo(Light(b)) < 0;
    }

    /// <summary>A broken line a file says, with its strokes laid from where it begins, which may be some cells before this one.</summary>
    Edge Broken(Edge edge, bool across, int i, int j)
    {
        if (edge.Said.Strokes is not { } strokes)
            return edge;
        while (across ? j > 0 && horizontal[i, j - 1] == edge : i > 0 && vertical[i - 1, j] == edge)
            (i, j) = across ? (i, j - 1) : (i - 1, j);
        return edge with { Broken = ([.. strokes.Select(s => s / Pt * device.Percent / 100)], (across ? xs[j] : ys[i]) - edge.Width / 2.0) };
    }

    /// <summary>The line on the edge before column j in row i.</summary>
    void VerticalLine(int i, int j, List<SceneItem> drawn)
    {
        var edge = vertical[i, j];
        var (x, y0, y1) = (xs[j], ys[i], ys[i + 1]);
        // The lines across its ends, left and right of it.
        var (topLeft, topRight) = (Horizontal(i, j - 1), Horizontal(i, j));
        var (bottomLeft, bottomRight) = (Horizontal(i + 1, j - 1), Horizontal(i + 1, j));
        // A line across from the left reaches through the corner, so this one begins below it; else this one covers the
        // corner (c-borders: the right and left sides of a box).
        var from = !topLeft.IsNone ? y0 + (topLeft.Width + 1) / 2 : y0 - topRight.Width / 2;
        var to = y1 + Math.Max(1, (Math.Max(bottomLeft.Width, bottomRight.Width) + 1) / 2);
        if (edge.IsDouble)
        {
            // Each of the two lines meets the double lines across its ends: the one on the side a line runs off to
            // stops at that line's inner one, the other reaches its outer one.
            var (start, inner, outer, first) = edge.Lines;
            var leftFrom = topLeft.IsDouble ? y0 + topLeft.Lines.Inner : topRight.IsDouble ? y0 + topRight.Lines.Start : from;
            var rightFrom = topRight.IsDouble ? y0 + topRight.Lines.Inner : topLeft.IsDouble ? y0 + topLeft.Lines.Start : from;
            var leftTo = bottomLeft.IsDouble ? y1 + bottomLeft.Lines.Start + bottomLeft.Lines.First : bottomRight.IsDouble ? y1 + bottomRight.Lines.Outer : to;
            var rightTo = bottomRight.IsDouble ? y1 + bottomRight.Lines.Start + bottomRight.Lines.First : bottomLeft.IsDouble ? y1 + bottomLeft.Lines.Outer : to;
            Line(x + start, leftFrom, first, leftTo - leftFrom, edge.Color, drawn);
            Line(x + inner, rightFrom, outer - inner, rightTo - rightFrom, edge.Color, drawn);
            // No gridline shows between the two (c-borders-grid's E17).
            covered.Add((x + start, Math.Min(leftFrom, rightFrom), outer - start, Math.Max(leftTo, rightTo) - Math.Min(leftFrom, rightFrom)));
            return;
        }
        var width = edge.Width;
        Stroke(Broken(edge, false, i, j), horizontal: false, x - width / 2, from, to, drawn);
    }

    /// <summary>The line on the edge above row i in column j.</summary>
    void HorizontalLine(int i, int j, List<SceneItem> drawn)
    {
        var edge = horizontal[i, j];
        var (y, x0, x1) = (ys[i], xs[j], xs[j + 1]);
        // The lines across its ends, above and below it.
        var (leftAbove, leftBelow) = (Vertical(i - 1, j), Vertical(i, j));
        var (rightAbove, rightBelow) = (Vertical(i - 1, j + 1), Vertical(i, j + 1));
        var from = x0 + (Math.Max(leftAbove.Width, leftBelow.Width) + 1) / 2;
        var to = x1 + Math.Max(1, (Math.Max(rightAbove.Width, rightBelow.Width) + 1) / 2);
        if (edge.IsDouble)
        {
            var (start, inner, outer, first) = edge.Lines;
            var upperFrom = leftAbove.IsDouble ? x0 + leftAbove.Lines.Inner : leftBelow.IsDouble ? x0 + leftBelow.Lines.Start : from;
            var lowerFrom = leftBelow.IsDouble ? x0 + leftBelow.Lines.Inner : leftAbove.IsDouble ? x0 + leftAbove.Lines.Start : from;
            var upperTo = rightAbove.IsDouble ? x1 + rightAbove.Lines.Start + rightAbove.Lines.First : rightBelow.IsDouble ? x1 + rightBelow.Lines.Outer : to;
            var lowerTo = rightBelow.IsDouble ? x1 + rightBelow.Lines.Start + rightBelow.Lines.First : rightAbove.IsDouble ? x1 + rightAbove.Lines.Outer : to;
            Line(upperFrom, y + start, upperTo - upperFrom, first, edge.Color, drawn);
            Line(lowerFrom, y + inner, lowerTo - lowerFrom, outer - inner, edge.Color, drawn);
            covered.Add((Math.Min(upperFrom, lowerFrom), y + start, Math.Max(upperTo, lowerTo) - Math.Min(upperFrom, lowerFrom), outer - start));
            return;
        }
        Stroke(Broken(edge, true, i, j), horizontal: true, y - edge.Width / 2, from, to, drawn);
    }

    /// <summary>
    /// A line from <paramref name="from"/> to <paramref name="to"/> along its edge, its pixels across it from
    /// <paramref name="across"/> on: solid, dashed or dotted with the dashes laid from the page's corner. The dashes are
    /// scaled as the sheet is; at 100 percent Excel draws thin dashes and dots in another way (c-borders, c-linescale).
    /// </summary>
    protected virtual void Stroke(Edge edge, bool horizontal, double across, double from, double to, List<SceneItem> drawn)
    {
        var width = edge.Width;
        var (dash, dot) = (Scaled(72), Scaled(24));
        var aside = horizontal ? 0 : Aside;
        if (edge.Broken is var (strokes, first))
        {
            covered.Add(horizontal ? (from, across, to - from, width) : (across, from, width, to - from));
            var period = strokes.Sum();
            for (var start = first + Math.Floor(Math.Max(0, from - first) / period) * period; start < to; start += period)
            {
                for (var (k, at) = (0, start); k < strokes.Length; at += strokes[k] + strokes[k + 1], k += 2)
                {
                    if (Math.Max(from, at) is var a && Math.Min(to, at + strokes[k]) is var b && b > a)
                        drawn.Add(horizontal ? new RectItem(flow.X(a, b - a) * Pt, across * Pt, (b - a) * Pt, width * Pt, edge.Color) : new RectItem(flow.X(across, width) * Pt, a * Pt, width * Pt, (b - a) * Pt, edge.Color));
                }
            }
            return;
        }
        if (edge.Said.Pen != SaidPen.None)
        {
            if (horizontal)
                Line(from, across, to - from, width, edge.Color, drawn);
            else
                Line(across, from, width, to - from, edge.Color, drawn);
            return;
        }
        switch (edge.Style)
        {
            case BorderStyle.Dashed when device.Percent == 100:
                // Thin dashes stand 4 pixels further along, the line's ends with them.
                Dashes(horizontal, across, width, from + 4, to + 4, 32, 4, [(0, 24)], edge.Color, drawn, aside);
                break;
            case BorderStyle.Dashed:
                Dashes(horizontal, across, width, from, to, Scaled(32), 0, [(0, dot)], edge.Color, drawn, aside);
                break;
            case BorderStyle.MediumDashed:
                Dashes(horizontal, across, width, from, to, Scaled(96), 0, [(0, dash)], edge.Color, drawn);
                break;
            case BorderStyle.SlantDashDot:
                Slants(horizontal, across, from, to, edge.Color, drawn);
                break;
            case BorderStyle.DashDot or BorderStyle.MediumDashDot:
                Dashes(horizontal, across, width, from, to, dash + 3 * dot, 0, [(0, dash), (dash + dot, dot)], edge.Color, drawn);
                break;
            case BorderStyle.DashDotDot or BorderStyle.MediumDashDotDot:
                Dashes(horizontal, across, width, from, to, dash + 5 * dot, 0, [(0, dash), (dash + dot, dot), (dash + 3 * dot, dot)], edge.Color, drawn);
                break;
            case BorderStyle.Dotted when device.Percent != 100:
                Dashes(horizontal, across, width, from, to, 2 * width, 0, [(0, width)], edge.Color, drawn, aside);
                break;
            case BorderStyle.Dotted:
            {
                // Dots of 4 pixels with 4 of white between them, a pattern laid from the page's corner.
                byte[] tile = horizontal ? [0xF0, 0xF0, 0xF0, 0xF0, 0xF0, 0xF0, 0xF0, 0xF0] : [0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0x00, 0x00, 0x00];
                var (x, y, w, h) = horizontal ? (from, across, to - from, (double)width) : (across, from, (double)width, to - from);
                Tiled(tile, x, y, w, h, edge.Color, drawn, aside);
                break;
            }
            default:
                if (horizontal)
                    Line(from, across, to - from, width, edge.Color, drawn);
                else
                    Line(across, from, width, to - from, edge.Color, drawn, edge.Style is BorderStyle.Thin or BorderStyle.Hair ? aside : 0);
                break;
        }
    }

    /// <summary>
    /// How much further right than elsewhere the lines of a thin pen between the columns stand of a sheet from right to
    /// left: hairlines, thin, dashed and dotted ones, not those drawn as bands (see PagePainter).
    /// </summary>
    protected virtual double Aside => 0;

    /// <summary>A line's pixels in a pattern of 8 by 8 laid from the corner of what is drawn, white between them.</summary>
    protected void Tiled(byte[] tile, double x, double y, double width, double height, RgbColor color, List<SceneItem> drawn, double aside = 0)
    {
        if (width <= 0 || height <= 0)
            return;
        var fill = new DrawingPattern("excel", color, Ground) { Bits = tile, Cell = Css };
        var defs = new StringBuilder();
        var attributes = paint.Fill(fill, width * Css, height * Css, defs);
        if (defs.Length > 0)
            drawn.Add(new DefsItem(defs.ToString()));
        drawn.Add(new ShapeRectItem((flow.X(x, width) + aside) * Css, y * Css, width * Css, height * Css, fill, null, attributes));
        covered.Add((x, y, width, height));
    }

    /// <summary>
    /// The dashes of a line: the pattern's dashes (start and length within each period) repeated from page pixel
    /// <paramref name="phase"/> on, cut to the line's ends.
    /// </summary>
    protected void Dashes(bool horizontal, double across, int width, double from, double to, int period, int phase, (int Start, int Length)[] dashes,
        RgbColor color, List<SceneItem> drawn, double aside = 0)
    {
        if (to <= from)
            return;
        covered.Add(horizontal ? (from, across, to - from, width) : (across, from, width, to - from));
        for (var start = phase + Math.Floor((from - phase) / period) * period; start < to; start += period)
        {
            foreach (var (offset, length) in dashes)
            {
                var a = Math.Max(from, start + offset);
                var b = Math.Min(to, start + offset + length);
                if (b <= a)
                    continue;
                if (horizontal)
                    drawn.Add(new RectItem(flow.X(a, b - a) * Pt, across * Pt, (b - a) * Pt, width * Pt, color));
                else
                    drawn.Add(new RectItem((flow.X(across, width) + aside) * Pt, a * Pt, width * Pt, (b - a) * Pt, color));
            }
        }
    }

    /// <summary>
    /// A slanted dash-dot line (c-borders): parallelograms 15 pixels across, a dash of 72 pixels and one of 24 every
    /// 144 from the page's corner, measured along the line's lower (or right) side, the other side 16 pixels further on.
    /// </summary>
    void Slants(bool horizontal, double across, double from, double to, RgbColor color, List<SceneItem> drawn)
    {
        if (to <= from)
            return;
        var (lean, dash, dot) = (LineWidth(2), Scaled(72), Scaled(24));
        var (high, period) = (Math.Max(1, lean - 1), dash + 3 * dot);
        var paths = new List<PathItem>();
        var (x, y, w, h) = horizontal ? (from, across, to - from, (double)high) : (across, from, (double)high, to - from);
        // From right to left the slants lean as they do elsewhere, those between rows further right (c-borders turned round).
        var aside = horizontal ? Aside : 0;
        var left = flow.X(x, w) + aside;
        for (var start = Math.Floor((from - lean) / period) * period; start < to + (flow.FromRight ? lean : 0); start += period)
        {
            foreach (var (offset, length) in ((int, int)[])[(0, dash), (dash + dot, dot)])
            {
                var (a, b) = (start + offset, start + offset + length);
                (a, b) = horizontal && flow.FromRight ? (flow.X(b) + aside, flow.X(a) + aside) : (a, b);
                if (horizontal ? b + lean <= left || a >= left + w : b + lean <= from || a >= to)
                    continue;
                (double X, double Y)[] corners = horizontal
                    ? [(a, across + high), (b, across + high), (b + lean, across), (a + lean, across)]
                    : [(left + high, a), (left + high, b), (left, b + lean), (left, a + lean)];
                paths.Add(new PathItem(Polygon(corners), color, null, 0));
            }
        }
        drawn.Add(new ClipItem(left * Pt, y * Pt, w * Pt, h * Pt, [new PathsItem(paths)]));
        covered.Add((x, y, w, h));
    }

    /// <summary>The path of a polygon whose corners are in printer pixels, in points.</summary>
    string Polygon(IEnumerable<(double X, double Y)> corners)
    {
        var path = new StringBuilder();
        foreach (var (x, y) in corners)
        {
            path.Append(path.Length == 0 ? "M" : " L").Append(' ').Append((x * Pt).ToString("0.###", CultureInfo.InvariantCulture))
                .Append(' ').Append((y * Pt).ToString("0.###", CultureInfo.InvariantCulture));
        }
        return path.Append(" Z").ToString();
    }

    /// <summary>A solid line's pixels, which gridlines then leave out.</summary>
    protected void Line(double x, double y, double width, double height, RgbColor color, List<SceneItem> drawn, double aside = 0)
    {
        if (width <= 0 || height <= 0)
            return;
        drawn.Add(new RectItem((flow.X(x, width) + aside) * Pt, y * Pt, width * Pt, height * Pt, color));
        covered.Add((x, y, width, height));
    }

    /// <summary>
    /// The diagonal lines of the cells that have them, from corner to corner: bands as high as the line is wide, cut to
    /// the cell (c-borders-meet's E21 to F23); a merged range's are its first cell's, across the range. On a sheet from
    /// right to left a line up still rises from left to right (the same turned round).
    /// </summary>
    void Diagonals(List<SceneItem> drawn)
    {
        for (var i = 0; i < rows.Length; i++)
        {
            for (var j = 0; j < columns.Length; j++)
            {
                var (lastRow, lastColumn) = (i, j);
                CellFormat? format;
                if (Merge(i, j) is { } range)
                {
                    if (i > 0 && Merge(i - 1, j) == range || j > 0 && Merge(i, j - 1) == range)
                        continue;
                    while (lastRow + 1 < rows.Length && Merge(lastRow + 1, j) == range)
                        lastRow++;
                    while (lastColumn + 1 < columns.Length && Merge(i, lastColumn + 1) == range)
                        lastColumn++;
                    format = Style(range.Row, range.Column);
                }
                else
                    format = Format(i, j);
                if (format?.Border is not { Diagonal.Style: not BorderStyle.None } border || !border.DiagonalUp && !border.DiagonalDown)
                    continue;
                var (x0, x1) = Turned(xs[j], xs[lastColumn + 1]);
                var (y0, y1) = (ys[i], ys[lastRow + 1]);
                if (x1 <= x0 || y1 <= y0)
                    continue;
                var edge = Exact(device) && sheet.Workbook.Said!.BorderAt(sheet, Merge(i, j)?.Row ?? rows[i], Merge(i, j)?.Column ?? columns[j]) is var said ? EdgeOf(border.Diagonal, said.Diagonal) : EdgeOf(border.Diagonal);
                var lines = new List<SceneItem>();
                if (border.DiagonalUp)
                    Diagonal(edge, x0, y1, x1, y0, lines);
                if (border.DiagonalDown)
                    Diagonal(edge, x0, y0, x1, y1, lines);
                drawn.Add(new ClipItem(x0 * Pt, y0 * Pt, (x1 - x0) * Pt, (y1 - y0) * Pt, lines));
            }
        }
    }

    /// <summary>
    /// A diagonal from corner to corner, a band as high as the line is wide (c-borders-meet): dashed from its start as the
    /// sides' lines are; a double one is a band 26 pixels high with a white one of 8 inside, which cuts the borders too.
    /// </summary>
    void Diagonal(Edge edge, double xa, double ya, double xb, double yb, List<SceneItem> lines)
    {
        var (dx, dy) = (xb - xa, yb - ya);
        var length = Math.Sqrt(dx * dx + dy * dy);
        var cosine = Math.Abs(dx) / length;
        var (ux, uy) = (dx / length, dy / length);
        void Band(double from, double to, double height, RgbColor color) =>
            lines.Add(new LineItem((xa + ux * from) * Pt, (ya + uy * from) * Pt, (xa + ux * to) * Pt, (ya + uy * to) * Pt, height * cosine * Pt, color));
        if (edge.IsDouble)
        {
            Band(-5 * Thin, length + 5 * Thin, 3.25 * Thin, edge.Color);
            Band(-5 * Thin, length + 5 * Thin, Thin, Ground);
            return;
        }
        (int Start, int Length)[]? dashes = edge.Style switch
        {
            BorderStyle.Dashed => [(0, 24)],
            BorderStyle.MediumDashed => [(0, 72)],
            BorderStyle.Dotted => [(0, 4)],
            BorderStyle.DashDot or BorderStyle.MediumDashDot or BorderStyle.SlantDashDot => [(0, 72), (96, 24)],
            BorderStyle.DashDotDot or BorderStyle.MediumDashDotDot => [(0, 72), (96, 24), (144, 24)],
            _ => null,
        };
        if (dashes == null)
        {
            Band(-5 * Thin, length + 5 * Thin, edge.Width, edge.Color);
            return;
        }
        var period = edge.Style switch
        {
            BorderStyle.Dashed => 32,
            BorderStyle.MediumDashed => 96,
            BorderStyle.Dotted => 8,
            BorderStyle.DashDotDot or BorderStyle.MediumDashDotDot => 192,
            _ => 144,
        };
        for (var start = 0.0; start < length; start += period * Thin / 8.0)
        {
            foreach (var (offset, size) in dashes)
            {
                if (start + offset * Thin / 8.0 < length)
                    Band(start + offset * Thin / 8.0, Math.Min(length, start + (offset + size) * Thin / 8.0), edge.Width, edge.Color);
            }
        }
    }
}
