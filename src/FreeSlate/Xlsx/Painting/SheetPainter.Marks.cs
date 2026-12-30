using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Printing;
using DrawingGradient = FreeSlate.Drawing.GradientFill;
using DrawingStop = FreeSlate.Drawing.GradientStop;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The data bars and icons of conditional formats, as Excel 16 prints them (tests/corpus/xlsx/print/f-bars, f-icons):
/// <list type="bullet">
/// <item>A bar stands 12 pixels inside its cell at the left, the right and the top, and 20 above its bottom, at any
/// scale; its length is its share of that room, rounded. A 2010 bar's border is 8 pixels wide inside it, and its
/// gradient runs from its color where it starts to 84 percent of the way to white at its end.</item>
/// <item>With negative values the axis stands where zero is between the lowest and the highest value (or in the
/// middle), 8 pixels wide at full scale and dashed 24 on and 8 off; the bars start 4 pixels beside its middle, each
/// side's length its share of the room on that side.</item>
/// <item>On a sheet from right to left bars start at the right unless their rule says otherwise; icons stand at the left
/// as on any other, a thin line's width behind the text's start instead of before it (both turned round).</item>
/// <item>An icon is as high as the cell's font is large and 8 pixels more (100 at 11 points), square, 8 pixels left of
/// where a text at the left starts, its bottom as low as the text's descent below the baseline the text has; a text
/// at the left moves right by it (f-sizes).</item>
/// </list>
/// </summary>
abstract partial class SheetPainter
{
    protected void Marks()
    {
        for (var i = 0; i < rows.Length; i++)
        {
            for (var j = 0; j < columns.Length; j++)
            {
                if (bars[i, j] == null && icons[i, j] == null)
                    continue;
                var (lastRow, lastColumn) = (i, j);
                if (Merge(i, j) is { } range)
                {
                    if (i > 0 && Merge(i - 1, j) == range || j > 0 && Merge(i, j - 1) == range)
                        continue;
                    while (lastRow + 1 < rows.Length && Merge(lastRow + 1, j) == range)
                        lastRow++;
                    while (lastColumn + 1 < columns.Length && Merge(i, lastColumn + 1) == range)
                        lastColumn++;
                }
                var (x0, y0, x1, y1) = (xs[j], ys[i], xs[lastColumn + 1], ys[lastRow + 1]);
                if (x1 <= x0 || y1 <= y0)
                    continue;
                if (bars[i, j] is { } bar)
                    Bar(bar, x0, y0, x1, y1);
                if (icons[i, j] is { } icon)
                    Icon(icon, i, j, x0, y0, x1, y1, lastRow > i || lastColumn > j);
            }
        }
    }

    protected int Scaled(int pixels) => PrintMetrics.Scaled(pixels, device.Percent);

    /// <summary>The room for data bars in a cell.</summary>
    protected virtual (double Left, double Right, double Top, double Bottom) BarRoom(double x0, double y0, double x1, double y1) =>
        (x0 + 12, x1 - 12, y0 + 12, y1 - 20);

    /// <summary>Where the axis of a cell's bars begins that stands so far into their room, and where the bars at its left end and those at its right begin.</summary>
    protected virtual (double Axis, double Before, double After) AxisAt(double at) => (at - Scaled(8) / 2, at - 4, at + 4);

    /// <summary>
    /// A data bar as LibreOffice prints it (measured): from side to side of its cell but for two dots, its gradient ending in white; the
    /// axis a hair's width through the whole cell, only beside a bar and between its two sides.
    /// </summary>
    void BarThere(DataBar bar, double x0, double y0, double x1, double y1)
    {
        var (left, right, top, bottom) = (x0 + 2, x1 - 2, y0 + 2, y1 - 2);
        var axis = left + (bar.Axis ?? 0) * (right - left);
        var before = bar.Axis != null && bar.Negative;
        var width = bar.Length * (before ? axis - left : right - axis);
        if (width <= 0 || bottom <= top)
            return;
        var from = before ? axis - width : axis;
        if (bar.Gradient)
        {
            var (color, white) = (Rgb(bar.Fill), Rgb(0xFFFFFF));
            List<DrawingStop> stops = before == flow.FromRight ? [new(0, color), new(1, white)] : [new(0, white), new(1, color)];
            Shape(new DrawingGradient(stops, 0, true, null, (0, 0, 0, 0), (0, 0, 0, 0), true), from, top, width, bottom - top);
        }
        else
            Rect(from, top, width, bottom - top, Rgb(bar.Fill));
        if (bar.Axis is > 0 and < 1)
            Rect(axis, y0, 1, y1 - y0, Rgb(bar.AxisColor));
    }

    void Bar(DataBar bar, double x0, double y0, double x1, double y1)
    {
        if (Exact(device))
        {
            BarThere(bar, x0, y0, x1, y1);
            return;
        }
        var (left, right, top, bottom) = BarRoom(x0, y0, x1, y1);
        if (right <= left || bottom <= top)
            return;
        var room = right - left;
        double from, to;
        bool rightward;
        // Laid out as on a sheet from left to right, a bar runs backward whose rule gives the other direction than the sheet's.
        var backward = bar.RightToLeft is { } told && told != flow.FromRight;
        if (bar.Axis is { } share)
        {
            // The next whole pixel; from right to left one more where it is one already (bars turned round).
            var into = flow.FromRight ? Math.Floor(share * room) + 1 : Math.Ceiling(share * room);
            var axis = backward ? right - into : left + into;
            var (line, before, after) = AxisAt(axis);
            Axis(line, y0, y1, Rgb(bar.AxisColor));
            // Negative values run left of the axis, positive ones right of it; right to left the other way round.
            rightward = bar.Negative == backward;
            if (rightward)
            {
                from = after;
                to = Math.Min(from + Math.Round(bar.Length * (right - axis), MidpointRounding.AwayFromZero), right);
            }
            else
            {
                to = before;
                from = Math.Max(to - Math.Round(bar.Length * (axis - left), MidpointRounding.AwayFromZero), left);
            }
        }
        else
        {
            var length = Math.Round(bar.Length * room, MidpointRounding.AwayFromZero);
            rightward = !backward;
            (from, to) = rightward ? (left, left + length) : (right - length, right);
        }
        if (to <= from)
            return;
        var (width, height) = (to - from, bottom - top);
        var color = Rgb(bar.Fill);
        if (bar.Gradient)
        {
            var light = Rgb(Lighter(bar.Fill));
            List<DrawingStop> stops = rightward != flow.FromRight ? [new(0, color), new(1, light)] : [new(0, light), new(1, color)];
            Shape(new DrawingGradient(stops, 0, true, null, (0, 0, 0, 0), (0, 0, 0, 0), true), from, top, width, height);
        }
        else
            Rect(from, top, width, height, color);
        if (bar.Border is { } border)
        {
            var (line, edge) = (device.OnPaper ? 8 : 1, Rgb(border));
            if (width <= 2 * line || height <= 2 * line)
            {
                Rect(from, top, width, height, edge);
                return;
            }
            Rect(from, top, width, line, edge);
            Rect(from, bottom - line, width, line, edge);
            Rect(from, top + line, line, height - 2 * line, edge);
            Rect(to - line, top + line, line, height - 2 * line, edge);
        }

        // The end of a gradient: 84 percent of the way from the color to white.
        static uint Lighter(uint rgb)
        {
            uint light = 0;
            for (var shift = 0; shift <= 16; shift += 8)
            {
                var channel = (int)(rgb >> shift & 0xFF);
                light |= (uint)Math.Round(channel + (255 - channel) * 0.84) << shift;
            }
            return light;
        }
    }

    /// <summary>The axis of data bars through a cell: dashes 24 pixels long with gaps of 8, in step from the page's first row.</summary>
    protected virtual void Axis(double x, double y0, double y1, RgbColor color)
    {
        var (width, period, dash) = (Scaled(8), Scaled(32), Scaled(24));
        var start = ys[0] - 2;
        var from = y0 + Scaled(4);
        for (var y = start + Math.Floor((from - start) / period) * period; y < y1; y += period)
        {
            var (a, b) = (Math.Max(y, from), Math.Min(y + dash, y1));
            if (b > a)
                Rect(x, a, width, b - a, color);
        }
    }

    /// <summary>How far above the lowest letters of a text its icon ends.</summary>
    protected virtual int IconRise => 0;

    /// <summary>The side of the icons beside a font: its size and a thin line's width more.</summary>
    protected int IconSize(CellFont font) => device.FontPixels(font.Size) + Math.Max(1, Scaled(device.OnPaper ? 8 : 1));

    /// <summary>
    /// Where a cell's icon stands: its left a thin line's width before a text's, its bottom as low as a text of the cell's
    /// font would reach.
    /// </summary>
    void Icon(CellIcon icon, int i, int j, double x0, double y0, double x1, double y1, bool merged)
    {
        var format = Format(i, j) ?? Style(rows[i], columns[j]);
        var font = format.Font;
        var size = IconSize(font);
        var own = Lay(new RichTextRun("", font));
        (x0, x1) = Turned(x0, x1);
        var ((left, _), (top, bottom)) = (Room(x0, x1), Room(y0, y1));
        // On a sheet from right to left it stands as much after where a text would start as else before it (f-icons turned round).
        var x = left + Padding(own) - (device.OnPaper ? 8 : 1) * flow.Step;
        var baseline = format.Alignment.Vertical switch
        {
            VerticalAlignment.Top => top + Above(font),
            VerticalAlignment.Center => Middle(font, top, bottom, merged),
            _ => bottom - RowGap(i),
        };
        var y = baseline + Vertical(font).Descent - IconRise - size;
        double side = size;
        if (Exact(device))
        {
            // LibreOffice prints it as high as the letters are said to be, in the lower left corner of the cell wherever the text stands
            // (measured); the icons drawn here keep a sixteenth of their size free on each side.
            var seen = font.Size / Pt;
            side = seen * 8 / 7;
            (x, y) = (x0 + 2 - side / 16, y1 - 2 - seen - side / 16);
        }
        var drawn = new List<SceneItem>();
        var defs = new StringBuilder();
        foreach (var (color, path) in ConditionIcons.Shapes(icon.Set, icon.Index, x * Css, y * Css, side * Css))
        {
            var fill = new SolidFill(Rgb(color));
            drawn.Add(new ShapePathItem(path, fill, null, paint.Fill(fill, side * Css, side * Css, defs)));
        }
        if (drawn.Count == 0)
            return;
        if (defs.Length > 0)
            items.Add(new DefsItem(defs.ToString()));
        // An icon larger than its cell is cut at the cell's edges.
        if (y < y0 || y + side > y1 || x + side > x1)
            items.Add(new ClipItem(x0 * Pt, y0 * Pt, (x1 - x0) * Pt, (y1 - y0) * Pt, drawn));
        else
            items.AddRange(drawn);
    }
}
