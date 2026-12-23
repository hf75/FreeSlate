using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Draws the cells of a pane of a sheet's window as Excel 16 draws them on the screen, measured in pictures of its
/// window (pixels at 100 percent):
/// <list type="bullet">
/// <item>The last column and row of pixels of a cell are its gridlines, light gray; merged cells, filled cells and texts
/// flowing over cells have none inside. A fill covers the lines around its cell too, the later cell's over the one before.</item>
/// <item>A thin border is the line itself, a medium one takes the pixel before it too, a thick one the pixels at both
/// sides, a double one those two without the line. Dashes and dots are patterns laid from the window's corner.</item>
/// <item>A text keeps a quarter of its font's widest digit, rounded up, from the lines at both sides of its cell. At the
/// bottom the texts of a row share the baseline the font with the lowest letters needs above the line below; at the
/// top a pixel is left above the font's ascent; in the middle the font's height is centred in the cell with its line.</item>
/// </list>
/// </summary>
sealed class ScreenPainter : SheetPainter
{
    readonly SheetWindowColors colors;

    ScreenPainter(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, int[] rows, int[] columns, double left, double top)
        : base(device, paint, rows, columns, left, top) => this.colors = colors;

    /// <summary>
    /// The cells of rows and columns, the first of them beginning at a pixel of the window; <paramref name="keeps"/> is
    /// what keeps the pictures the items name.
    /// </summary>
    public static List<SceneItem> Paint(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, int[] rows, int[] columns, double left, double top, bool gridlines, out object? keeps)
    {
        var painter = new ScreenPainter(device, paint, colors, rows, columns, left - 1, top - 1);
        painter.PaintCells(gridlines);
        keeps = painter.keeps;
        return painter.items;
    }

    void PaintCells(bool gridlines)
    {
        Merges();
        Fills();
        // The lines go under the texts, but which lines there are the texts decide that flow over them.
        var under = items;
        items = [];
        Marks();
        Sparklines();
        Texts();
        var texts = items;
        items = under;
        var borders = Borders();
        if (gridlines)
            Gridlines();
        items.AddRange(texts);
        items.AddRange(borders);
    }

    // ---------------------------------------------------------------- objects

    /// <summary>The objects that lie over rows and columns of a pane, and where, in the window's pixels.</summary>
    public static IEnumerable<(SheetDrawings.Anchor Anchor, double Left, double Top, double Right, double Bottom)> Placed(ScreenDevice device, Track rows, Track columns)
    {
        if (device.Drawings is not { } drawings || rows.Lines.Length == 0 || columns.Lines.Length == 0)
            yield break;
        var (ys, xs) = (Array.ConvertAll(rows.At, y => (double)y), Array.ConvertAll(columns.At, x => (double)x));
        foreach (var anchor in drawings.Anchors)
        {
            if (anchor.ToRow < rows.Lines[0] || anchor.Row > rows.Lines[^1] || anchor.ToColumn < columns.Lines[0] || anchor.Column > columns.Lines[^1])
                continue;
            // They begin on the lines before their cells.
            var (left, top, right, bottom) = Place(device, anchor, rows.Lines, ys, columns.Lines, xs, -1);
            if (!double.IsNaN(left + top + right + bottom) && right >= left && bottom >= top)
                yield return (anchor, left, top, right, bottom);
        }
    }

    /// <summary>
    /// The objects over a pane's cells: each rendered in the size it has at 100 percent, and scaled to where it lies.
    /// </summary>
    public static List<SceneItem> Objects(ScreenDevice device, SvgPaint paint, Track rows, Track columns, out object? keeps)
    {
        var drawn = new List<SceneItem>();
        var (css, scale) = (device.Point * 96 / 72, device.Percent / 100);
        // What slicers and timelines are drawn with, their patterns and dashes laid from the pane's corner.
        var panels = device.Drawings?.Panels != null ? new ScreenPainter(device, paint, new SheetWindowColors(), [], [], 0, 0) { corner = (columns.At[0] - 1, rows.At[0] - 1) } : null;
        foreach (var (anchor, left, top, right, bottom) in Placed(device, rows, columns))
        {
            if (panels?.Panel(anchor, left, top, right, bottom, drawn) == true)
                continue;
            // A chart is laid out anew for each zoom, its lines on whole pixels.
            var chart = anchor.Shape.Name.LocalName == "graphicFrame";
            var (wide, high) = chart ? ((right - left) / scale, (bottom - top) / scale)
                : anchor.Sized ? (SheetDrawings.Pixels(anchor.Width), SheetDrawings.Pixels(anchor.Height))
                : (Along(anchor.Column, anchor.ColumnOffset, anchor.ToColumn, anchor.ToColumnOffset, device.ScreenWidth), Along(anchor.Row, anchor.RowOffset, anchor.ToRow, anchor.ToRowOffset, device.ScreenHeight));
            var shown = device.Drawings!.Shown(anchor, paint, wide * 0.75, high * 0.75, scale);
            if (shown.Count == 0)
                continue;
            // The outlines of shapes run through the middle of the pixels where they are an odd number of pixels wide.
            var middle = !chart && Line(shown) is { } line && Math.Max(1, Math.Round(Units.ToPx(line.WidthEmu) * scale)) % 2 == 1 ? 0.5 : 0;
            drawn.Add(new TransformItem(Matrix.Translate((left + middle) * css, (top + middle) * css).Then(Matrix.Scale(wide > 0 ? (right - left) * css / wide : 1, high > 0 ? (bottom - top) * css / high : 1)), shown));
        }
        keeps = drawn.Count > 0 ? device.Drawings!.Pictures : null;
        return drawn;

        // The outline of an object's shape, of the first one of a group.
        static Outline? Line(List<SceneItem> items)
        {
            foreach (var item in items)
                if ((item switch { ShapePathItem path => path.Outline, ShapeRectItem box => box.Outline, IHoldsItems inner => Line(inner.Items), _ => null }) is { Visible: true } line)
                    return line;
            return null;
        }

        static double Along(int first, long offset, int last, long lastOffset, Func<int, double> size)
        {
            var sum = SheetDrawings.Pixels(lastOffset) - SheetDrawings.Pixels(offset);
            for (var i = first; i < last; i++)
                sum += size(i);
            return Math.Max(0, sum);
        }
    }

    /// <summary>How far above the bottoms of rows the baselines stand that their texts share, for the numbers in the headings.</summary>
    public static int[] Baselines(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, int[] rows)
    {
        var painter = new ScreenPainter(device, paint, colors, rows, [], 0, 0);
        var gaps = new int[rows.Length];
        for (var i = 0; i < gaps.Length; i++)
            gaps[i] = painter.RowGap(i);
        return gaps;
    }

    protected override int LineWidth(int thins) => thins;

    /// <summary>A cell's button of a pivot table, where the cell alone is drawn from a place on; null for one without.</summary>
    public static (double X, double Y, int Size)? PivotButton(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, int row, int column, double left, double top)
    {
        if (device.Labels.Find(row, column) is not { Button: true })
            return null;
        var painter = new ScreenPainter(device, paint, colors, [row], [column], left - 1, top - 1);
        painter.Merges();
        painter.Texts();
        return painter.button;
    }

    /// <summary>Where the check box of a cell stands, or of merged cells that begin with it, where they are drawn from a place on; null where there is none a click changes.</summary>
    public static (double X, double Y, double Side)? CheckBox(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, CellRef cell, RangeRef? merged, double left, double top)
    {
        if (!device.Sheet.IsCheckBox(cell.Row, cell.Column, merged) || device.Sheet.CheckBoxAt(cell.Row, cell.Column) == null)
            return null;
        var painter = new ScreenPainter(device, paint, colors, [cell.Row], [cell.Column], left - 1, top - 1);
        return painter.BoxAt(0, 0, merged, painter.Format(0, 0) ?? device.Sheet.Style(cell.Row, cell.Column));
    }

    /// <summary>Where the icon of a data type stands in a cell, as <see cref="CheckBox"/>; null where it shows none.</summary>
    public static (double X, double Y, double Side)? TypeIcon(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, CellRef cell, RangeRef? merged, double left, double top) =>
        device.Sheet[cell.Row, cell.Column].Rich == null ? null : new ScreenPainter(device, paint, colors, [cell.Row], [cell.Column], left - 1, top - 1).IconAt(0, 0, merged);

    (double X, double Y, int Size)? button;

    protected override void PivotButton(double x, double y, int size, bool closed, List<SceneItem> drawn)
    {
        button = (x, y, size);
        var (line, ground, white) = (Rgb(colors.ItemButtonLine), Rgb(colors.ItemButton), new RgbColor(1, 1, 1));
        Framed(x, y, size, closed, Mix(line, white, 0.25), line, Rgb(colors.ItemButtonText), Mix(ground, white, 0.33), Mix(ground, line, 0.11), drawn);

        static RgbColor Mix(RgbColor from, RgbColor to, double share) => new(from.R + (to.R - from.R) * share, from.G + (to.G - from.G) * share, from.B + (to.B - from.B) * share);
    }

    protected override RgbColor Ink => Rgb(colors.Text);

    protected override RgbColor Ground => Rgb(colors.Ground);

    protected override void Gridline(double x, double y, double width, double height) => Rect(x, y, width, height, Rgb(colors.GridLines));

    protected override int GradientRise => 0;

    protected override int SparklineFoot => 1;

    protected override double SparklineRise => 0.5;

    protected override double SparklineEdge(double place) => Math.Round(place);

    /// <summary>Where patterns and dashes are laid from: the window's corner, but that of the pane for what lies over its cells.</summary>
    (int X, int Y) corner;

    protected override (int X, int Y) CellsAt => corner;

    /// <summary>A tile so that the pattern laid with it begins at the corner.</summary>
    byte[] FromCorner(byte[] tile)
    {
        var (x, y) = (corner.X & 7, corner.Y & 7);
        return (x | y) == 0 ? tile : [.. Enumerable.Range(0, 8).Select(row => tile[(row - y) & 7]).Select(row => (byte)(row >> x | row << (8 - x)))];
    }

    /// <summary>The tiles of the patterns on the screen, laid from the window's corner (c-patterns).</summary>
    protected override byte[] Tile(FillPattern pattern) => FromCorner(TileOf(pattern));

    byte[] TileOf(FillPattern pattern) => pattern switch
    {
        FillPattern.MediumGray => [0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55],
        FillPattern.DarkGray => [0xEE, 0xBB, 0xEE, 0xBB, 0xEE, 0xBB, 0xEE, 0xBB],
        FillPattern.LightGray => [0x88, 0x22, 0x88, 0x22, 0x88, 0x22, 0x88, 0x22],
        FillPattern.DarkHorizontal => [0xFF, 0xFF, 0x00, 0x00, 0xFF, 0xFF, 0x00, 0x00],
        FillPattern.DarkVertical => [0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC, 0xCC],
        FillPattern.DarkDown => [0xCC, 0x66, 0x33, 0x99, 0xCC, 0x66, 0x33, 0x99],
        FillPattern.DarkUp => [0x33, 0x66, 0xCC, 0x99, 0x33, 0x66, 0xCC, 0x99],
        FillPattern.DarkGrid => [0x99, 0x66, 0x66, 0x99, 0x99, 0x66, 0x66, 0x99],
        FillPattern.DarkTrellis => [0xFF, 0x66, 0xFF, 0x99, 0xFF, 0x66, 0xFF, 0x99],
        FillPattern.LightHorizontal => [0xFF, 0x00, 0x00, 0x00, 0xFF, 0x00, 0x00, 0x00],
        FillPattern.LightVertical => [0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88],
        FillPattern.LightDown => [0x88, 0x44, 0x22, 0x11, 0x88, 0x44, 0x22, 0x11],
        FillPattern.LightUp => [0x11, 0x22, 0x44, 0x88, 0x11, 0x22, 0x44, 0x88],
        FillPattern.LightGrid => [0xFF, 0x88, 0x88, 0x88, 0xFF, 0x88, 0x88, 0x88],
        FillPattern.LightTrellis => [0x88, 0x55, 0x22, 0x55, 0x88, 0x55, 0x22, 0x55],
        FillPattern.Gray125 => [0x88, 0x00, 0x22, 0x00, 0x88, 0x00, 0x22, 0x00],
        FillPattern.Gray0625 => [0x80, 0x00, 0x08, 0x00, 0x80, 0x00, 0x08, 0x00],
        _ => base.Tile(pattern),
    };

    static readonly byte[] Hair = [0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55], Dots = [0x99, 0xCC, 0x66, 0x33, 0x99, 0xCC, 0x66, 0x33], Dashed = [0xEE, 0xDD, 0xBB, 0x77, 0xEE, 0xDD, 0xBB, 0x77];

    /// <summary>A border's line: hairs, dots and thin dashes are patterns on the window, the longer dashes go along the line from the window's edge.</summary>
    protected override void Stroke(Edge edge, bool horizontal, double across, double from, double to, List<SceneItem> drawn)
    {
        var width = edge.Width;
        var phase = horizontal ? corner.X : corner.Y;
        switch (edge.Style)
        {
            case BorderStyle.Hair or BorderStyle.Dotted or BorderStyle.Dashed:
            {
                var tile = FromCorner(edge.Style == BorderStyle.Hair ? Hair : edge.Style == BorderStyle.Dotted ? Dots : Dashed);
                if (horizontal)
                    Tiled(tile, from, across, to - from, width, edge.Color, drawn);
                else
                    Tiled(tile, across, from, width, to - from, edge.Color, drawn);
                break;
            }
            case BorderStyle.MediumDashed:
                Dashes(horizontal, across, width, from, to, 12, phase, [(0, 9)], edge.Color, drawn);
                break;
            case BorderStyle.DashDot or BorderStyle.MediumDashDot:
                Dashes(horizontal, across, width, from, to, 18, phase, [(0, 9), (12, 3)], edge.Color, drawn);
                break;
            case BorderStyle.DashDotDot or BorderStyle.MediumDashDotDot:
                Dashes(horizontal, across, width, from, to, 24, phase, [(0, 9), (12, 3), (18, 3)], edge.Color, drawn);
                break;
            case BorderStyle.SlantDashDot:
                Dashes(horizontal, across, 1, from, to, 18, phase, [(1, 11), (13, 5)], edge.Color, drawn);
                Dashes(horizontal, across + 1, 1, from, to, 18, phase, [(0, 10), (12, 4)], edge.Color, drawn);
                break;
            default:
                base.Stroke(edge, horizontal, across, from, to, drawn);
                break;
        }
    }

    // ---------------------------------------------------------------- texts

    protected override (double From, double To) Room(double from, double to) => (from + 1, to);

    protected override int Inset => 0;

    protected override int Slack => 0;

    protected override int LastRise => 0;

    protected override int AccountingEnd => 0;

    protected override double Half(double room) => Math.Ceiling(room / 2);

    protected override bool ShrinksUntilItFits => true;

    protected override (int Right, int Level, int Below) TurnedLess => (0, 0, 0);

    protected override int Above(CellFont font) => Screen.Above(font);

    protected override int Gap(CellFont font) => Screen.Gap(font);

    protected override int RunsGap(List<RichTextRun> runs) => runs.Max(r => Gap(r.Font));

    protected override int Raised(int pixels) => pixels / 2;

    protected override int Lowered(int pixels) => pixels / 5;

    /// <summary>
    /// The lines of a double underline are as thick as a single one, the upper one in its place, where both fit into the
    /// font's descent; else they and the gap between them are a quarter of the descent each and lie in its middle, as
    /// thick as those of accounting underlines, which lie below the descent.
    /// </summary>
    protected override (double First, double Thickness) Doubled(double under, double thickness, int descent, bool accounting)
    {
        if (!accounting && under + 3 * thickness <= descent)
            return (under, thickness);
        var thin = Math.Max(1, descent / 4);
        return (accounting ? descent : Math.Round((descent - 3 * thin) / 2.0, MidpointRounding.AwayFromZero), thin);
    }

    protected override double Strike(double thickness) => 0;

    // ---------------------------------------------------------------- check boxes

    protected override bool ShowsEmptyBoxes => true;

    protected override double CheckBoxLine(double thickness) => Math.Max(1, Math.Round(thickness, MidpointRounding.AwayFromZero));

    /// <summary>
    /// The room a text would have, less a pixel at the left and two at the right at 100 percent; as wide as one of them is at the
    /// zoom in whole pixels (one up to 140 %, two from 150 %, three from 250 %), half of it goes to each side. Measured at 17
    /// zooms from 50 to 400 % with 16 sizes; a box of six pixels has one of them less.
    /// </summary>
    protected override double BoxLeft(HorizontalAlignment horizontal, double left, double right, double padding, double side)
    {
        var pixel = Math.Max(1, (int)Math.Round(Screen.Percent / 100, MidpointRounding.AwayFromZero));
        return horizontal switch
        {
            HorizontalAlignment.Left => left + padding - 1 + pixel / 2,
            HorizontalAlignment.Right => right - padding - 1 - (pixel + 1) / 2 - side + (side == 6 ? 1 : 0),
            _ => left + Math.Floor((right - left - side - (side == 6 ? 0 : pixel % 2)) / 2),
        };
    }

    protected override int BoxDrop(CellFont font) => Screen.Below(font).Box;

    protected override int BoxedGap(int i, int gap) => gap;

    /// <summary>
    /// At the top as far below the line as a line of the font reaches below its baseline; in the middle that line at the zoom
    /// is centred in the row, and the box begins as far below the top of it. At the bottom of merged cells a pixel is left
    /// below it, at every zoom.
    /// </summary>
    protected override double BoxTop(VerticalAlignment vertical, CellFont font, double top, double bottom, int? gap, double side) => vertical switch
    {
        VerticalAlignment.Top => top + Screen.Below(font).Line,
        VerticalAlignment.Center => top + Math.Floor((bottom + 1 - top - Screen.ZoomedLine(font)) / 2) + Screen.Below(font).Line,
        _ when gap == null => bottom - 1 - side,
        // Of the smallest ones those of 4, 5 and 7 pixels stand a pixel higher (measured).
        _ => base.BoxTop(vertical, font, top, bottom, gap, side) - (side is 4 or 5 or 7 ? 1 : 0),
    };

    protected override int IconBefore => 0;

    ScreenDevice Screen => (ScreenDevice)device;

    protected override double Middle(List<Laid> laid, double rowTop, double rowBottom, double topBaseline, int gap, int more) =>
        Math.Floor((topBaseline + rowBottom - gap - more) / 2);

    protected override int Lowest(Laid first, int gap) => gap;

    /// <summary>
    /// Stacked characters stand in the middle of a column as wide as a line of their font is high at the zoom; the lines
    /// are as high as those of the font in the size it has at the zoom, and at the bottom a pixel is left below them.
    /// </summary>
    protected override void Stacked(List<Laid> characters, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding, int indent)
    {
        var wide = characters.Max(c => device.LineHeight(c.Run.Font));
        var high = characters.Max(c => Screen.ZoomedLine(c.Run.Font));
        var left = horizontal switch
        {
            HorizontalAlignment.Left => cellLeft + padding + indent,
            HorizontalAlignment.Right => cellRight - padding - indent - wide,
            _ => cellLeft + Math.Floor((cellRight - cellLeft - wide) / 2),
        };
        var free = rowBottom - rowTop - high * characters.Count;
        var top = rowTop + vertical switch { VerticalAlignment.Top => 0, VerticalAlignment.Bottom => free - 1, _ => Math.Truncate(free / 2) };
        var drawn = new List<SceneItem>();
        foreach (var character in characters)
        {
            var (ascent, descent, _) = Vertical(character.Run.Font);
            Draw(character, character.Run.Text, left + Math.Floor((wide - character.Width) / 2.0), top + (high - ascent - descent) / 2 + ascent, null, drawn);
            top += high;
        }
        items.Add(new ClipItem(cellLeft * Pt, rowTop * Pt, (cellRight - cellLeft) * Pt, (rowBottom - rowTop) * Pt, drawn));
    }

    // ---------------------------------------------------------------- marks and drawings

    protected override (double Left, double Right, double Top, double Bottom) BarRoom(double x0, double y0, double x1, double y1) => (x0 + 2, x1 - 1, y0 + 2, y1 - 2);

    protected override (double Axis, double Before, double After) AxisAt(double at) => (at - 1, at - 1, at);

    /// <summary>The axis of data bars through a cell: a thin dashed line, without the gridline.</summary>
    protected override void Axis(double x, double y0, double y1, RgbColor color) => Tiled(Dashed, x, y0 + 1, 1, y1 - y0 - 1, color, items);

    protected override int IconRise => 1;

    protected override int Shift => 0;
}
