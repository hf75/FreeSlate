using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Styles;
using DrawingGradient = FreeSlate.Drawing.GradientFill;
using DrawingStop = FreeSlate.Drawing.GradientStop;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The data bars and icons of conditional formats, as Excel 16 prints them (tests/corpus/xlsx/print/f-bars, f-icons):
/// <list type="bullet">
/// <item>A bar stands 12 pixels inside its cell at the left, the right and the top, and 20 above its bottom, at any
/// scale; its length is its share of that room, rounded. A 2010 bar's border is 8 pixels wide inside it, and its
/// gradient runs from its color where it starts to 84 percent of the way to white at its end.</item>
/// <item>With negative values the axis stands where zero is between the lowest and the highest value (or in the
/// middle), 8 pixels wide at full scale and dashed 24 on and 8 off; the bars start 4 pixels beside its middle, each
/// side's length its share of the room on that side.</item>
/// <item>An icon is as high as the cell's font is large and 8 pixels more (100 at 11 points), square, 8 pixels left of
/// where a text at the left starts, its bottom as low as the text's descent below the baseline the text has; a text
/// at the left moves right by it (f-sizes).</item>
/// </list>
/// </summary>
sealed partial class PagePainter
{

    void Marks()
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

    int Scaled(int pixels) => PrintMetrics.Scaled(pixels, print.Scale);

    void Bar(DataBar bar, double x0, double y0, double x1, double y1)
    {
        var (left, right, top, bottom) = (x0 + 12, x1 - 12, y0 + 12, y1 - 20);
        if (right <= left || bottom <= top)
            return;
        var room = right - left;
        double from, to;
        bool rightward;
        if (bar.Axis is { } share)
        {
            const int half = 4;
            var axis = bar.RightToLeft ? right - Math.Ceiling(share * room) : left + Math.Ceiling(share * room);
            var thick = Scaled(8);
            Axis(axis - thick / 2, thick, y0, y1, bar.AxisColor);
            // Negative values run left of the axis, positive ones right of it; right to left the other way round.
            rightward = bar.Negative == bar.RightToLeft;
            if (rightward)
            {
                from = axis + half;
                to = Math.Min(from + Math.Round(bar.Length * (right - axis), MidpointRounding.AwayFromZero), right);
            }
            else
            {
                to = axis - half;
                from = Math.Max(to - Math.Round(bar.Length * (axis - left), MidpointRounding.AwayFromZero), left);
            }
        }
        else
        {
            var length = Math.Round(bar.Length * room, MidpointRounding.AwayFromZero);
            rightward = !bar.RightToLeft;
            (from, to) = rightward ? (left, left + length) : (right - length, right);
        }
        if (to <= from)
            return;
        var (width, height) = (to - from, bottom - top);
        var color = Rgb(bar.Fill);
        if (bar.Gradient)
        {
            var light = Rgb(Lighter(bar.Fill));
            List<DrawingStop> stops = rightward ? [new(0, color), new(1, light)] : [new(0, light), new(1, color)];
            Shape(new DrawingGradient(stops, 0, true, null, (0, 0, 0, 0), (0, 0, 0, 0), true), from, top, width, height);
        }
        else
            Rect(from, top, width, height, color);
        if (bar.Border is { } border)
        {
            var (line, edge) = (8, Rgb(border));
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
    void Axis(double x, double width, double y0, double y1, uint color)
    {
        var (period, dash) = (Scaled(32), Scaled(24));
        var start = ys[0] - 2;
        var from = y0 + Scaled(4);
        for (var y = start + Math.Floor((from - start) / period) * period; y < y1; y += period)
        {
            var (a, b) = (Math.Max(y, from), Math.Min(y + dash, y1));
            if (b > a)
                Rect(x, a, width, b - a, Rgb(color));
        }
    }

    /// <summary>The side of the icons beside a font: its size and 8 pixels.</summary>
    int IconSize(CellFont font) => print.FontPixels(font.Size) + Scaled(8);

    void Icon(CellIcon icon, int i, int j, double x0, double y0, double x1, double y1, bool merged)
    {
        var format = Format(i, j) ?? Style(rows[i], columns[j]);
        var font = format.Font;
        var size = IconSize(font);
        var own = Lay(new Run("", font));
        var x = x0 + 4 + (own.Widths.DigitWidth + 3) / 4 - 8;
        // On the baseline a text of the cell's font would have, reaching down as far as the font's descent.
        var topBaseline = y0 + 4 + Above(font);
        var baseline = format.Alignment.Vertical switch
        {
            VerticalAlignment.Top => topBaseline,
            VerticalAlignment.Center => Math.Ceiling((topBaseline + y1 - Gap(font)) / 2),
            _ => y1 - (merged ? Gap(font) : RowGap(i)),
        };
        var family = PrintMetrics.FamilyOf(font, styles);
        var (_, descent, _) = PrintMetrics.Vertical(PrintMetrics.Font(family, font.Family, font.Bold, font.Italic).Data, print.FontPixels(font.Size));
        var y = baseline + descent - size;
        var drawn = new List<SceneItem>();
        var defs = new StringBuilder();
        foreach (var (color, path) in ConditionIcons.Shapes(icon.Set, icon.Index, x, y, size))
        {
            var fill = new SolidFill(Rgb(color));
            drawn.Add(new ShapePathItem(path, fill, null, job.Paint.Fill(fill, size * Css, size * Css, defs)));
        }
        if (drawn.Count == 0)
            return;
        if (defs.Length > 0)
            items.Add(new DefsItem(defs.ToString()));
        // An icon larger than its cell is cut at the cell's edges.
        if (y < y0 || y + size > y1 || x + size > x1)
            items.Add(new ClipItem(x0 * Pt, y0 * Pt, (x1 - x0) * Pt, (y1 - y0) * Pt, drawn));
        else
            items.AddRange(drawn);
    }
}
