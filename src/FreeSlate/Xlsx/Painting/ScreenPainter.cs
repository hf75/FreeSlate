using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Objects;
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
sealed partial class ScreenPainter : SheetPainter
{
    readonly SheetWindowColors colors;

    ScreenPainter(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, SheetFlow flow, int[] rows, int[] columns, double left, double top)
        : base(device, paint, flow, rows, columns, left, top) => this.colors = colors;

    /// <summary>
    /// The cells of rows and columns, the first of them beginning at a pixel of the window (counted from its right for a
    /// sheet from right to left); <paramref name="keeps"/> is what keeps the pictures the items name; gridlines show in the
    /// places of <paramref name="within"/> alone, where some are given.
    /// </summary>
    public static List<SceneItem> Paint(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, SheetFlow flow, int[] rows, int[] columns, double left, double top, bool gridlines, List<SceneItem> corners, out object? keeps, List<WindowRect>? within = null)
    {
        var painter = new ScreenPainter(device, paint, colors, flow, rows, columns, left - 1, top - 1) { within = within };
        painter.PaintCells(gridlines, corners);
        keeps = painter.keeps;
        return painter.items;
    }

    void PaintCells(bool gridlines, List<SceneItem> corners)
    {
        Merges();
        Fills();
        // The lines go under the texts, but which lines there are the texts decide that flow over them.
        var under = items;
        items = [];
        Marks();
        Sparklines();
        // The marks in the cells' corners lie under their texts and borders (measured).
        items.AddRange(corners);
        Texts();
        for (var i = 0; i < rows.Length; i++)
            Screen.RowGaps[rows[i]] = RowGap(i);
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
    public static IEnumerable<(SheetDrawings.Anchor Anchor, double Left, double Top, double Right, double Bottom)> Placed(ScreenDevice device, SheetFlow flow, Track rows, Track columns)
    {
        if (device.Drawings is not { } drawings || rows.Lines.Length == 0 || columns.Lines.Length == 0)
            yield break;
        var (ys, xs) = (Array.ConvertAll(rows.At, y => (double)y), Array.ConvertAll(columns.At, x => (double)x));
        foreach (var anchor in drawings.Anchors)
        {
            // A turned one may reach beyond the cells it is anchored by.
            if (anchor.Turn == 0 && (rows.Order == null && (anchor.ToRow < rows.Lines[0] || anchor.Row > rows.Lines[^1]) || anchor.ToColumn < columns.Lines[0] || anchor.Column > columns.Lines[^1]))
                continue;
            var (lines, at) = RowsFor(device, rows, ys, anchor.Row);
            // They begin on the lines before their cells, a pixel left of and above what their anchors say: left of it also
            // where the columns run from right to left (d-objects turned round).
            var (left, top, right, bottom) = Place(device, anchor, lines, at, columns.Lines, xs, 0);
            if (double.IsNaN(left + top + right + bottom) || right < left || bottom < top || rows.Order != null && anchor.Turn == 0 && (bottom < ys[0] || top > ys[^1]))
                continue;
            if (anchor.Turn != 0 && anchor.Covers(left, top, right, bottom) is var covers && (covers.Bottom < ys[0] || covers.Top > ys[^1] || covers.Right < xs[0] || covers.Left > xs[^1]))
                continue;
            var x = Turned(device, flow, anchor, lines, at, columns.Lines, xs, 0, left, right) - (flow.FromRight && anchor.Kept is { Kind: KeptKind.Picture } ? -1 : 1);
            yield return (anchor, x, top - 1, x + right - left, bottom - 1);
        }
    }

    /// <summary>
    /// The rows of a pane and where they lie, for an object or a note to be placed among them. Where a named view sorts rows it is
    /// its own row alone, at the place of that: the object goes with the row it begins in and is as high as it is without the view.
    /// </summary>
    static (int[] Lines, double[] At) RowsFor(ScreenDevice device, Track rows, double[] ys, int row)
    {
        if (rows.Order is not { } order)
            return (rows.Lines, ys);
        var top = LineAt(order.Place(row), false, rows.Places, ys, (from, to) => Enumerable.Range(from, Math.Max(0, to - from)).Sum(place => device.RowHeight(order.Row(place))));
        return ([row], [top, top + device.RowHeight(row)]);
    }

    /// <summary>
    /// The objects over a pane's cells: each rendered in the size it has at 100 percent, and scaled to where it lies. Of the
    /// ActiveX controls those a window has at work look as it says (live), in the pixels they have at 100 percent.
    /// </summary>
    public static List<SceneItem> Objects(ScreenDevice device, SvgPaint paint, SheetFlow flow, Track rows, Track columns, out object? keeps, (int Id, ControlPart Part)? pressed = null,
        Func<int, (List<SceneItem> Items, int Width, int Height)?>? live = null)
    {
        var drawn = new List<SceneItem>();
        var (css, scale) = (device.Point * 96 / 72, device.Percent / 100);
        // What slicers and timelines are drawn with, their places counted from the pane's corner. Their parts are laid
        // out as from left to right and turned round with the columns.
        var turned = PanelsOf(flow);
        var panels = device.Drawings?.Panels != null ? new ScreenPainter(device, paint, new SheetWindowColors(), turned, [], [], 0, 0) { corner = (columns.At[0] - 1, rows.At[0] - 1) } : null;
        foreach (var (anchor, left, top, right, bottom) in Placed(device, flow, rows, columns))
        {
            if (anchor.Kept is { Kind: KeptKind.Control } control)
            {
                drawn.AddRange(ControlPainter.OnScreen(device, new SheetControl(device.Sheet, control.Id), left, top, right, bottom, pressed is { } hold && hold.Id == control.Id ? hold.Part : ControlPart.None));
                continue;
            }
            if (live != null && anchor.Kept is { Kind: KeptKind.ActiveX, Id: var working } && live(working) is var (items, across, down))
            {
                drawn.Add(new TransformItem(Matrix.Translate(left * css, top * css).Then(Matrix.Scale((right - left) * css / across, (bottom - top) * css / down)), items));
                continue;
            }
            if (panels?.Panel(anchor, turned.X(left, right - left), top, turned.X(right, left - right), bottom, drawn) == true)
                continue;
            // A chart is laid out anew for each zoom, its lines and letters on whole pixels, which are those of the window: a chart that begins between two of them
            // is laid out from the one before (measured with charts a third of a pixel beside).
            var chart = anchor.Shape.Name.LocalName == "graphicFrame";
            var (fromLeft, fromTop) = chart ? (Math.Floor(left + 1e-6), Math.Floor(top + 1e-6)) : (left, top);
            var (wide, high) = chart ? ((right - left) / scale, (bottom - top) / scale)
                : anchor.Sized ? (SheetDrawings.Pixels(anchor.Width), SheetDrawings.Pixels(anchor.Height))
                : (Along(anchor.Column, anchor.ColumnOffset, anchor.ToColumn, anchor.ToColumnOffset, device.ScreenWidth), Along(anchor.Row, anchor.RowOffset, anchor.ToRow, anchor.ToRowOffset, device.ScreenHeight));
            // The outlines of shapes run through the middle of the pixels where they are an odd number of pixels wide.
            double Middle(List<SceneItem> items) => !chart && !anchor.Live && Line(items) is { } line && Math.Max(1, Math.Round(Units.ToPx(line.WidthEmu) * scale)) % 2 == 1 ? 0.5 : 0;
            // Patterns lie on the pixels of the screen from the corner of the pane on, in charts of the newer kinds from a
            // pixel before their own (c-chartpatterns).
            List<SceneItem> Shown(double middle)
            {
                var (across, down) = (wide > 0 && right > left ? wide / (right - left) : 1, high > 0 && bottom > top ? high / (bottom - top) : 1);
                PatternGrid From(double x, double y) => new((x - fromLeft - middle) * across, (y - fromTop - middle) * down, across, down);
                (paint.Patterns, paint.NewerPatterns) = (From(left + (columns.At[0] - 1 - left) % 8, top + (rows.At[0] - 1 - top) % 8), From(Math.Round(left) - 1, Math.Round(top) - 1));
                try
                {
                    return device.Drawings!.Shown(anchor, paint, wide * 0.75, high * 0.75, scale, Math.Max(0, left - fromLeft) * across * 0.75, Math.Max(0, top - fromTop) * down * 0.75);
                }
                finally
                {
                    (paint.Patterns, paint.NewerPatterns) = (null, null);
                }
            }
            var middle = Middle(device.Drawings!.ShownBefore(anchor));
            var shown = Shown(middle);
            if (Middle(shown) is var now && now != middle)
                shown = Shown(middle = now);
            if (shown.Count == 0)
                continue;
            var frame = anchor.Look is { Dash: null } look ? Frame(look, Math.Round(left), Math.Round(top), Math.Round(right) + 1, Math.Round(bottom) + 1).ToList() : [];
            drawn.AddRange(frame.Take(1));
            // The metafile of a line to sign on is played into a pixel less than it has at either zoom (measured).
            var less = anchor.Kept is { Kind: KeptKind.Picture } ? 1 : 0;
            drawn.Add(new TransformItem(Matrix.Translate((fromLeft + middle) * css, (fromTop + middle) * css).Then(Matrix.Scale(wide > 0 ? (right - left - less) * css / wide : 1, high > 0 ? (bottom - top - less) * css / high : 1)), shown));
            drawn.AddRange(frame.Skip(1));
        }
        keeps = drawn.Count > 0 ? device.Drawings!.Pictures : null;
        return drawn;

        // An embedded object's ground reaches a pixel beyond its picture, and its line lies around that (measured at 100 and
        // 200 percent: the line of an object of 118 by 54 pixels runs around 119 by 55, or 237 by 109).
        IEnumerable<SceneItem> Frame(ObjectLook look, double left, double top, double right, double bottom)
        {
            RectItem Rect(double x0, double y0, double x1, double y1, uint? rgb) =>
                new(x0 * device.Point, y0 * device.Point, (x1 - x0) * device.Point, (y1 - y0) * device.Point, rgb is { } color ? new RgbColor((color >> 16 & 0xFF) / 255.0, (color >> 8 & 0xFF) / 255.0, (color & 0xFF) / 255.0) : RgbColor.Black);
            yield return look.Ground != null ? Rect(left, top, right, bottom, look.Ground) : Rect(left, top, left, top, null);
            if (look.Line == null)
                yield break;
            var n = Math.Max(1, Math.Round(look.Width / 0.75 * scale));
            yield return Rect(left - n, top - n, right + n, top, look.Line);
            yield return Rect(left - n, bottom, right + n, bottom + n, look.Line);
            yield return Rect(left - n, top, left, bottom, look.Line);
            yield return Rect(right, top, right + n, bottom, look.Line);
        }

        // The outline of an object's shape, of the first one of a group.
        static Outline? Line(List<SceneItem> items)
        {
            foreach (var item in items)
                if ((item switch { ShapePathItem path => path.Outline, ShapeRectItem box => box.Outline, IHoldsItems inner => Line(inner.Items), _ => null }) is { Visible: true } line)
                    return line;
            return null;
        }

        // A corner lies in its cell however small that is now.
        static double Along(int first, long offset, int last, long lastOffset, Func<int, double> size)
        {
            var sum = Math.Min(SheetDrawings.Pixels(lastOffset), size(last)) - Math.Min(SheetDrawings.Pixels(offset), size(first));
            for (var i = first; i < last; i++)
                sum += size(i);
            return Math.Max(0, sum);
        }
    }

    protected override int LineWidth(int thins) => thins;

    /// <summary>A cell's button of a pivot table, where the cell alone is drawn from a place on; null for one without.</summary>
    public static (double X, double Y, int Size)? PivotButton(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, SheetFlow flow, int row, int column, double left, double top)
    {
        if (device.Labels.Find(row, column) is not { Button: true })
            return null;
        var painter = new ScreenPainter(device, paint, colors, flow, [row], [column], left - 1, top - 1);
        painter.Merges();
        painter.Texts();
        return painter.button;
    }

    /// <summary>Where the check box of a cell stands, or of merged cells that begin with it, where they are drawn from a place on; null where there is none a click changes.</summary>
    public static (double X, double Y, double Side)? CheckBox(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, SheetFlow flow, CellRef cell, RangeRef? merged, double left, double top)
    {
        if (!device.Sheet.IsCheckBox(cell.Row, cell.Column, merged) || device.Sheet.CheckBoxAt(cell.Row, cell.Column) == null)
            return null;
        var painter = new ScreenPainter(device, paint, colors, flow, [cell.Row], [cell.Column], left - 1, top - 1);
        return painter.BoxAt(0, 0, merged, painter.Format(0, 0) ?? device.Sheet.Style(cell.Row, cell.Column));
    }

    /// <summary>Where the icon of a data type stands in a cell, as <see cref="CheckBox"/>; null where it shows none.</summary>
    public static (double X, double Y, double Side)? TypeIcon(ScreenDevice device, SvgPaint paint, SheetWindowColors colors, SheetFlow flow, CellRef cell, RangeRef? merged, double left, double top) =>
        device.Sheet[cell.Row, cell.Column].Rich == null ? null : new ScreenPainter(device, paint, colors, flow, [cell.Row], [cell.Column], left - 1, top - 1).IconAt(0, 0, merged);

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

    List<WindowRect>? within;

    protected override void Gridline(double x, double y, double width, double height)
    {
        if (within == null)
        {
            Rect(x, y, width, height, Rgb(colors.GridLines));
            return;
        }
        foreach (var place in within)
        {
            var (left, top, right, bottom) = (Math.Max(x, place.X), Math.Max(y, place.Y), Math.Min(x + width, place.Right), Math.Min(y + height, place.Bottom));
            if (right > left && bottom > top)
                Rect(left, top, right - left, bottom - top, Rgb(colors.GridLines));
        }
    }

    protected override int GradientRise => 0;

    /// <summary>
    /// The rectangle's height with the grid line below it is halved to whole pixels, and as far as the top lies above that middle the bottom lies below it: a row of
    /// 53 pixels shows columns from its 4th to its 48th, one of 20 from the 4th to the 16th (n-sparks, d-sparks). The room is a trifle less than that: what lies between
    /// two pixels goes to the one nearer to the middle, and the lowest value of all lies in the pixel above the bottom.
    /// </summary>
    protected override (double Top, double Middle, double Bottom) SparklineRoom(double top, double bottom, double margin)
    {
        const double Less = 0.001;
        var half = Math.Floor((bottom - top + 1) / 2);
        var reach = Math.Max(0, half - Math.Round(margin) - Less);
        return (top + half - reach, top + half, top + half + reach);
    }

    protected override double SparklineEdge(double place) => Math.Floor(place + 0.5);

    protected override double SparklineMark(double place) => Math.Floor(place);

    protected override double SparklineFall => 0.125;

    /// <summary>1, 2, 2 and 4 pixels at 75, 100, 130 and 200 percent for lines of up to a point, 5, 6, 8 and 13 for one of 6 points (d-sparkmarks).</summary>
    protected override double SparklineReach(double radius) => Math.Max(1, Math.Floor(radius + 0.1));

    protected override double SparklinePen(double width) => Math.Max(1, Math.Round(width));

    /// <summary>A line of an odd width runs through the middle of the pixel its place lies in, one of an even width between two of them (n-sparks, d-sparkmarks).</summary>
    protected override double SparklineStroke(double place, double width) =>
        width % 2 == 1 ? Math.Floor(place) + 0.5 : Math.Ceiling(place - 0.5 - 1e-6);

    /// <summary>At 200 percent, where the axis is three pixels wide, its middle lies an even number of pixels below the top: 52 in a row of 106, 20 in one of 40 (n-sparks, d-sparks).</summary>
    protected override double SparklineHalf(double top, double middle, double width) => width > 2 ? top + 2 * Math.Floor((middle - top) / 2) : middle;

    /// <summary>Where patterns and dashes are laid from: the window's corner, but that of the pane for what lies over its cells, and its own for a slicer.</summary>
    (int X, int Y) corner;

    protected override (int X, int Y) CellsAt => corner;

    /// <summary>
    /// A slicer is a picture of its own: the dashes, the dots and the patterns in it begin at its first pixel (l-slicers and r-slicers at 75, 100, 130 and 200 percent: the dashes around
    /// the items of their sheets "Own"). A timeline's lines are never dashed; that its patterns begin there too was not measured.
    /// </summary>
    protected override void OnItsOwn(double left, double top, double right, Action draw)
    {
        var cells = corner;
        corner = ((int)Math.Round(flow.X(left, right - left)), (int)Math.Round(top));
        draw();
        corner = cells;
    }

    /// <summary>The way slicers and timelines run: that of the columns, but as all objects they stand a pixel further left (l-slicers turned round), timelines half as far (r-timelines).</summary>
    public static SheetFlow PanelsOf(SheetFlow flow, bool timeline = false) => flow with { Width = flow.Width - (timeline ? 1 : 2) };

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

    /// <summary>The lines between cells are pixels here, the ones before the cells.</summary>
    protected override double Turned(double line) => flow.X(line, 1);

    protected override int Inset => 0;

    protected override int Beside => flow.FromRight ? 1 : 0;

    protected override int Slack => 0;

    protected override int AccountingEnd(int padding) => padding;

    protected override double Half(double room) => Math.Ceiling(room / 2);

    protected override bool ShrinksUntilItFits => true;

    protected override int TurnedLess => 0;

    protected override int Above(CellFont font) => Screen.Above(font);

    protected override int Foot(int row) => Screen.Foot(row);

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
        return horizontal switch
        {
            HorizontalAlignment.Left => left + padding - 1 + Pixel / 2,
            HorizontalAlignment.Right => right - padding - 1 - (Pixel + 1) / 2 - side + (side == 6 ? 1 : 0),
            _ => left + Math.Floor((right - left - side - (side == 6 ? 0 : Pixel % 2)) / 2),
        };
    }

    protected override int BoxDrop(CellFont font) => Screen.Below(font).Box;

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

    /// <summary>
    /// The icon's lines are 946 thousandths of its side wide; of what they and a pixel and a half leave of the side and a thin
    /// line, a pixel of 100 percent at the zoom, half stands before them, in whole pixels (13 sizes at 22 zooms from 50 to 400 %).
    /// </summary>
    protected override double IconBehind(double side) => Math.Max(0, Math.Floor((Pixel - 1.5 + 0.054 * side) / 2));

    ScreenDevice Screen => (ScreenDevice)device;

    /// <summary>
    /// The line of the font as large as it is at the zoom stands in the middle of the cell with its line below, that of
    /// merged cells without it (merged: ten fonts at 17 sizes).
    /// </summary>
    protected override double Middle(CellFont font, double rowTop, double rowBottom, bool merged)
    {
        var (above, below) = Screen.ZoomedParts(font);
        return rowTop + Math.Truncate((rowBottom + Spare(merged) - rowTop - above - below) / 2) + above - 3;
    }

    protected override int Spare(bool merged) => merged ? 0 : 1;

    /// <summary>The default font as large as it is at the zoom, where the lines around are as high as the zoom makes them of those at 100 percent.</summary>
    protected override int MergedGap => Screen.ZoomedParts(styles.DefaultFont).Below + 2;

    protected override int TopRise => -1;

    protected override int LastLine(int own, int shared) => 2 * shared - own;

    protected override (double Top, double Bottom) TurnedRoom(double rowTop, double rowBottom, int padding, double sin)
    {
        var margin = Math.Floor(padding * sin + 0.5 + 1e-9);
        return (rowTop + margin, rowBottom - margin);
    }

    /// <summary>
    /// Windows counts the places of slanted letters in sixteenths of a pixel and sets each of them on a whole one (1,400 letters of
    /// two fonts at 18 angles): with half a sixteenth more they are rounded as it does. A backend that draws on just these pixels
    /// rounds them, see PageScene.Pixel.
    /// </summary>
    protected override (double X, double Y) TurnedBy(int degrees) => Math.Abs(degrees) == 90 ? (0, 0) : (1 / 32.0, 1 / 32.0);

    /// <summary>The ascent Windows takes for slanted letters on the screen is a pixel more than on paper (five fonts at eight sizes).</summary>
    protected override int TurnedAscent(Laid laid, int degrees) => base.TurnedAscent(laid, degrees) + (Math.Abs(degrees) == 90 ? 0 : 1);

    protected override int AcrossMore => 0;

    /// <summary>The columns of stacked characters may take the pixel of the line below their cell too.</summary>
    protected override int StackedSpare(VerticalAlignment vertical) => base.StackedSpare(vertical) - 1;

    /// <summary>
    /// The lines of stacked characters are as high as those of the font in the size it has at the zoom, where their columns
    /// are as wide as a line of it is high at the zoom; at the bottom a pixel is left below them.
    /// </summary>
    protected override double[] StackedBaselines(List<Laid> column, bool stretch, VerticalAlignment vertical, double rowTop, double rowBottom)
    {
        var high = column.Max(c => Screen.ZoomedLine(c.Run.Font));
        var free = rowBottom + 1 - rowTop - high * column.Count;
        var at = column.Select((c, k) => rowTop + k * high + Screen.Above(c.Run.Font)).ToArray();
        if (stretch && Widened(column, at, (int)free))
            return at;
        var by = vertical switch
        {
            VerticalAlignment.Bottom => free - 2,
            VerticalAlignment.Center => Math.Truncate((free - 1) / 2),
            VerticalAlignment.Distributed => Math.Truncate((free + 1) / 2),
            _ => 0,
        };
        return Array.ConvertAll(at, y => y + by);
    }

    // ---------------------------------------------------------------- marks and drawings

    protected override (double Left, double Right, double Top, double Bottom) BarRoom(double x0, double y0, double x1, double y1) => (x0 + 2, x1 - 1, y0 + 2, y1 - 2);

    protected override (double Axis, double Before, double After) AxisAt(double at) => (at - 1, at - 1, at);

    /// <summary>The axis of data bars through a cell: a thin dashed line, without the gridline.</summary>
    protected override void Axis(double x, double y0, double y1, RgbColor color) => Tiled(Dashed, x, y0 + 1, 1, y1 - y0 - 1, color, items);

    protected override int IconRise => 1;

    protected override int Shift => 0;
}
