using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The sparklines on a page, drawn in their cells as Excel prints them (tests/corpus/xlsx/print/d-sparks, d-sparkmarks;
/// printer pixels at 100 percent, all of it scaled with the sheet):
/// <list type="bullet">
/// <item>A sparkline takes its cell but the cell's first column and row of pixels, 4 pixels left of and above where the
/// cell begins, as drawings lie.</item>
/// <item>Its values stand in as many slots as there are values across the cell less 12.5 pixels at either side, each
/// in its slot's middle; they reach over the cell's height less 25 pixels at the top and at the bottom, the highest
/// at the top, the lowest at the bottom, or a pixel above it where all are above zero (a pixel below the top where all
/// are below), so that the columns of the lowest show. Values that are all the same stand at the top.</item>
/// <item>Columns are five sevenths of their slots wide and stand on zero, or on the bottom (the top) where all values
/// lie above (below) it; win/loss columns reach from the middle to the top or the bottom.</item>
/// <item>A line is the group's weight wide with round ends and joins, cut off at the top of the values' room (and 6
/// pixels below its bottom); its markers are diamonds that grow with the weight, drawn whole.</item>
/// <item>On a date axis the slots are those of the days, months or years from the first date to the last (see
/// SheetSparklines.Values), and a column is five sevenths of one wide (n-sparks).</item>
/// <item>The axis is a band 8 pixels high across the slots through zero (win/loss: the middle), under a line and over
/// columns. Of the colors a value can take the later wins: markers, negative, first, last, high, low.</item>
/// </list>
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>Excel's default colors of sparklines, where a group gives none.</summary>
    static readonly RgbColor SparklineSeries = Rgb(0x376092), SparklineNegative = Rgb(0xD00000);

    protected void Sparklines()
    {
        if (device.Sparklines is not { } sparklines)
            return;
        for (var i = 0; i < rows.Length; i++)
        {
            for (var j = 0; j < columns.Length; j++)
            {
                if (sparklines.At(rows[i], columns[j]) is not { } line)
                    continue;
                var (right, bottom) = (j + 1, i + 1);
                if (Merge(i, j) is { } merged)
                {
                    if (merged.Row != rows[i] || merged.Column != columns[j])
                        continue;
                    while (right < columns.Length && columns[right] <= merged.LastColumn)
                        right++;
                    while (bottom < rows.Length && rows[bottom] <= merged.LastRow)
                        bottom++;
                }
                // Its values run from left to right also where the sheet runs from right to left (d-sparks turned round).
                var (left, end) = Turned(xs[j], xs[right]);
                Sparkline(sparklines, line, left + 1 + Shift, ys[i] + 1 + Shift, end + Shift, ys[bottom] + Shift);
            }
        }
    }

    /// <summary>How many pixels the columns of sparklines reach further down than their lines: one on the screen (d-sparks).</summary>
    protected virtual int SparklineFoot => 0;

    /// <summary>What is added to the places of a sparkline's line and markers: half a pixel on the screen, where a line runs through the middle of its pixels.</summary>
    protected virtual double SparklineRise => 0;

    /// <summary>The top and the height of a sparkline's axis about a place: on the screen whole pixels, as many wherever it lies.</summary>
    protected virtual (double From, double High) SparklineAxis(double at, double thick) => (at - thick / 2, thick);

    /// <summary>An edge of a sparkline's column: on the screen on a whole pixel.</summary>
    protected virtual double SparklineEdge(double place) => place;

    /// <summary>A sparkline in its rectangle of the page, in the device's pixels.</summary>
    void Sparkline(SheetSparklines sparklines, SheetSparklines.Sparkline line, double x0, double y0, double x1, double y1)
    {
        var group = line.Group;
        if (group.Type != SheetSparklines.Kind.Line)
            y1 += SparklineFoot;
        var plot = sparklines.Values(line);
        var values = plot.Values;
        if (values.Length == 0 || x1 - x0 <= 0 || y1 - y0 <= 0 || sparklines.Axis(line, values) is not (var low, var high))
            return;
        // Measured on the printer: a pixel of its 600 to the inch, at the size the sheet is drawn at.
        var scale = device.Percent / 100.0 * (Paper.Point / Pt);
        var slot = (x1 - x0 - 25 * scale) / plot.Count;
        if (slot <= 0)
            return;
        double X(int k) => x0 + 12.5 * scale + (plot.Slot(k) + 0.5) * slot;
        var (top, bottom) = (y0 + 25 * scale, y1 - 25 * scale);
        if (bottom < top)
            (top, bottom) = ((y0 + y1) / 2, (y0 + y1) / 2);
        // Where values stand: all of the same at the top, all above zero a pixel above the bottom (below zero a pixel
        // below the top), and the columns' base.
        Func<double, double> y;
        var ground = bottom;
        if (high <= low)
            y = _ => top;
        else if (low > 0)
            y = v => bottom - scale - (v - low) / (high - low) * (bottom - scale - top);
        else if (high < 0)
        {
            y = v => bottom - (v - low) / (high - low) * (bottom - top - scale);
            ground = top;
        }
        else
        {
            y = v => bottom - (v - low) / (high - low) * (bottom - top);
            ground = y(0);
        }
        var drawn = new List<SceneItem>();
        var series = Color(group.Series, SparklineSeries);
        var axis = group.Axis ? Color(group.AxisColor, RgbColor.Black) : (RgbColor?)null;
        var thick = 8 * scale;
        switch (group.Type)
        {
            case SheetSparklines.Kind.Line:
            {
                if (axis is { } under && high > low && low <= 0 && high >= 0)
                    drawn.Add(Axis(ground, under));
                var path = new StringBuilder();
                var open = false;
                for (var k = 0; k < values.Length; k++)
                {
                    if (values[k] is not { } v || double.IsNaN(v))
                    {
                        // A gap ends the line here; across an empty cell the line goes on to the next value, and always across #N/A.
                        if (group.Blanks == SheetSparklines.Blanks.Gap && values[k] == null)
                            open = false;
                        continue;
                    }
                    path.Append(open ? " L" : " M").Append(Points(X(k) + SparklineRise)).Append(' ').Append(Points(y(v) + SparklineRise));
                    open = true;
                }
                if (path.Length > 0 && group.LineWeight > 0)
                {
                    var stroke = new PathItem(path.ToString().Trim(), null, series, group.LineWeight * device.Percent / 100.0) { Round = true };
                    drawn.Add(new ClipItem(x0 * Pt, top * Pt, (x1 - x0) * Pt, (bottom - top + 6 * scale) * Pt, [new PathsItem([stroke])]));
                }
                var radius = MarkerRadius(group.LineWeight) * scale;
                var markers = new List<PathItem>();
                for (var k = 0; k < values.Length; k++)
                {
                    if (values[k] is not { } v || double.IsNaN(v) || Marked(group, plot, k, v, null) is not { } mark)
                        continue;
                    var (cx, cy) = (X(k) + SparklineRise, y(v) + SparklineRise);
                    markers.Add(new PathItem(
                        $"M{Points(cx)} {Points(cy - radius)} L{Points(cx + radius)} {Points(cy)} L{Points(cx)} {Points(cy + radius)} L{Points(cx - radius)} {Points(cy)} Z",
                        mark, null, 0));
                }
                if (markers.Count > 0)
                    drawn.Add(new PathsItem(markers));
                break;
            }
            default:
            {
                var width = slot * 5 / 7;
                var middle = (y0 + y1) / 2;
                for (var k = 0; k < values.Length; k++)
                {
                    if (values[k] is not { } v || v == 0 || double.IsNaN(v))
                        continue;
                    var (from, to) = group.Type == SheetSparklines.Kind.WinLoss
                        ? v > 0 ? (top, middle) : (middle, bottom)
                        : (Math.Min(y(v), ground), Math.Max(y(v), ground));
                    if (to - from <= 0)
                        continue;
                    var color = Marked(group, plot, k, v, series) ?? series;
                    // On the screen a column is at least a pixel high, away from its base.
                    var (upper, lower, left, right) = (SparklineEdge(from), SparklineEdge(to), SparklineEdge(X(k) - width / 2), SparklineEdge(X(k) + width / 2));
                    if (lower <= upper && to <= ground)
                        upper = lower - 1;
                    else if (lower <= upper)
                        lower = upper + 1;
                    // Days of a long time are thinner than a pixel.
                    right = Math.Max(right, left + scale);
                    drawn.Add(new RectItem(left * Pt, upper * Pt, (right - left) * Pt, (lower - upper) * Pt, color));
                }
                var at = group.Type == SheetSparklines.Kind.WinLoss ? middle : high > low && low <= 0 && high >= 0 ? ground : double.NaN;
                if (axis is { } over && !double.IsNaN(at))
                    // Where it lies for a line of the same values.
                    drawn.Add(Axis(bottom > top ? at - SparklineFoot * (at - top) / (bottom - top) : at, over));
                break;
            }
        }
        if (drawn.Count > 0)
            items.Add(new ClipItem(x0 * Pt, y0 * Pt, (x1 - x0) * Pt, (y1 - y0) * Pt, drawn));

        RectItem Axis(double at, RgbColor color)
        {
            var (from, high) = SparklineAxis(at, thick);
            return new RectItem((x0 + 12.5 * scale) * Pt, from * Pt, (x1 - x0 - 25 * scale) * Pt, high * Pt, color);
        }
    }

    /// <summary>
    /// The color a value of a sparkline takes beyond its series' (a line's marker, a column's color), the later of
    /// those that hold winning: markers (lines only), negative, first, last, high, low; or <paramref name="otherwise"/>.
    /// On a date axis all values of the first date are the first (measured), so those of the last one are the last.
    /// </summary>
    RgbColor? Marked(SheetSparklines.Group group, SheetSparklines.Plot plot, int k, double value, RgbColor? otherwise)
    {
        var color = otherwise;
        var values = plot.Values;
        bool At(int end) => plot.Slot(end) == plot.Slot(k);
        if (group.Markers && group.Type == SheetSparklines.Kind.Line)
            color = Color(group.MarkerColor, Color(group.Series, SparklineSeries));
        if (group.Negative && value < 0)
            color = Color(group.NegativeColor, SparklineNegative);
        static bool Held(double? value) => value is { } held && !double.IsNaN(held);
        var first = group.First && At(Array.FindIndex(values, Held));
        if (first)
            color = Color(group.FirstColor, Color(group.Series, SparklineSeries));
        if (group.Last && At(Array.FindLastIndex(values, Held)) && !(first && plot.Slots != null))
            color = Color(group.LastColor, Color(group.Series, SparklineSeries));
        if ((group.High || group.Low) && SheetSparklines.Extent(values) is (var lowest, var highest))
        {
            if (group.High && value == highest)
                color = Color(group.HighColor, Color(group.Series, SparklineSeries));
            if (group.Low && value == lowest)
                color = Color(group.LowColor, Color(group.Series, SparklineSeries));
        }
        return color;
    }

    /// <summary>
    /// The half diagonal of a line's markers in printer pixels at 100 percent by the line's weight in points, as
    /// measured (d-sparkmarks): 12.25 up to a point, then growing, 41.75 at 6 points, beyond as the root of the weight.
    /// </summary>
    static double MarkerRadius(double weight)
    {
        ReadOnlySpan<(double Weight, double Radius)> measured = [(1, 12.25), (1.5, 16.3), (2.25, 25.4), (3, 29.5), (6, 41.75)];
        if (weight <= measured[0].Weight)
            return measured[0].Radius;
        for (var k = 1; k < measured.Length; k++)
        {
            if (weight <= measured[k].Weight)
            {
                var (a, b) = (measured[k - 1], measured[k]);
                return a.Radius + (weight - a.Weight) / (b.Weight - a.Weight) * (b.Radius - a.Radius);
            }
        }
        return measured[^1].Radius * Math.Sqrt(weight / measured[^1].Weight);
    }

    /// <summary>A length in printer pixels in points, written for path data.</summary>
    string Points(double pixels) => Math.Round(pixels * Pt, 3).ToString("0.###", CultureInfo.InvariantCulture);
}
