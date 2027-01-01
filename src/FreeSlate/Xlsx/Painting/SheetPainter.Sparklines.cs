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
/// at the top, the lowest at the bottom, or a hundredth of that height above it where all are above zero (below the top
/// where all are below), so that the columns of the lowest show. Values that are all the same stand at the top.</item>
/// <item>Columns are five sevenths of their slots wide and stand on zero, or on the bottom (the top) where all values
/// lie above (below) it, at least a pixel high; win/loss columns reach from the middle to the top or the bottom.</item>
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

    /// <summary>Between which places the values of a sparkline stand, and its middle, by its rectangle and the margin above and below: on the screen whole pixels.</summary>
    protected virtual (double Top, double Middle, double Bottom) SparklineRoom(double top, double bottom, double margin) => ((top + margin), (top + bottom) / 2, bottom - margin);

    /// <summary>An edge of a sparkline's column, or the middle of a marker: on the screen the pixel next to it.</summary>
    protected virtual double SparklineEdge(double place) => place;

    /// <summary>The middle of a marker in a color of its own (first, last, high, low, negative): on the screen the pixel it lies in.</summary>
    protected virtual double SparklineMark(double place) => place;

    /// <summary>How much lower than their places a sparkline's line and markers are drawn: an eighth of a pixel on the screen, as Windows smooths them.</summary>
    protected virtual double SparklineFall => 0;

    /// <summary>How far a sparkline's markers reach to every side: on the screen whole pixels.</summary>
    protected virtual double SparklineReach(double radius) => radius;

    /// <summary>How wide a sparkline's line and its axis are: on the screen whole pixels.</summary>
    protected virtual double SparklinePen(double width) => width;

    /// <summary>The middle of a line of that width: on the screen its sides lie on whole pixels.</summary>
    protected virtual double SparklineStroke(double place, double width) => place;

    /// <summary>Where the axis of won and lost games lies, so wide, by the top and the middle of the rectangle.</summary>
    protected virtual double SparklineHalf(double top, double middle, double width) => middle;

    /// <summary>A sparkline in its rectangle of the page, in the device's pixels.</summary>
    void Sparkline(SheetSparklines sparklines, SheetSparklines.Sparkline line, double x0, double y0, double x1, double y1)
    {
        var group = line.Group;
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
        var (top, middle, bottom) = SparklineRoom(y0, y1, 25 * scale);
        if (bottom < top)
            (top, bottom) = (middle, middle);
        // Where values stand: all of the same at the top, all above zero a hundredth of the height above the bottom
        // (below zero as much below the top), and the columns' base.
        Func<double, double> y;
        var ground = bottom;
        if (high <= low)
            y = _ => top;
        else
        {
            var (from, to) = (low > 0 ? bottom - (bottom - top) / 100 : bottom, high < 0 ? top + (bottom - top) / 100 : top);
            y = v => from - (v - low) / (high - low) * (from - to);
            ground = low > 0 ? bottom : high < 0 ? top : y(0);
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
                var pen = SparklinePen(group.LineWeight * device.Percent / 100.0 / Pt);
                for (var k = 0; k < values.Length; k++)
                {
                    if (values[k] is not { } v || double.IsNaN(v))
                    {
                        // A gap ends the line here; across an empty cell the line goes on to the next value, and always across #N/A.
                        if (group.Blanks == SheetSparklines.Blanks.Gap && values[k] == null)
                            open = false;
                        continue;
                    }
                    path.Append(open ? " L" : " M").Append(Points(SparklineStroke(X(k), pen))).Append(' ').Append(Points(SparklineStroke(y(v), pen) + SparklineFall));
                    open = true;
                }
                if (path.Length > 0 && group.LineWeight > 0)
                {
                    var stroke = new PathItem(path.ToString().Trim(), null, series, pen * Pt) { Round = true };
                    drawn.Add(new ClipItem(x0 * Pt, top * Pt, (x1 - x0) * Pt, (bottom - top + 6 * scale) * Pt, [new PathsItem([stroke])]));
                }
                var radius = SparklineReach(MarkerRadius(group.LineWeight) * scale);
                var markers = new List<PathItem>();
                for (var k = 0; k < values.Length; k++)
                {
                    if (values[k] is not { } v || double.IsNaN(v) || Marked(group, plot, k, v, null) is not ({ } mark, var own))
                        continue;
                    var (cx, cy) = own ? (SparklineMark(X(k)), SparklineMark(y(v))) : (SparklineEdge(X(k)), SparklineEdge(y(v)));
                    cy += SparklineFall;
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
                for (var k = 0; k < values.Length; k++)
                {
                    if (values[k] is not { } v || v == 0 || double.IsNaN(v))
                        continue;
                    var (from, to) = group.Type == SheetSparklines.Kind.WinLoss
                        ? v > 0 ? (top, middle) : (middle, bottom)
                        : (Math.Min(y(v), ground), Math.Max(y(v), ground));
                    if (bottom <= top)
                        continue;
                    var color = Marked(group, plot, k, v, series).Color ?? series;
                    // A column is at least a pixel high, away from its base.
                    var (upper, lower, left, right) = (SparklineEdge(from), SparklineEdge(to), SparklineEdge(X(k) - width / 2), SparklineEdge(X(k) + width / 2));
                    if (lower - upper < 1 && to <= ground)
                        upper = lower - 1;
                    else if (lower - upper < 1)
                        lower = upper + 1;
                    // Days of a long time are thinner than a pixel.
                    right = Math.Max(right, left + scale);
                    drawn.Add(new RectItem(left * Pt, upper * Pt, (right - left) * Pt, (lower - upper) * Pt, color));
                }
                var at = group.Type == SheetSparklines.Kind.WinLoss ? SparklineHalf(y0, middle, SparklinePen(thick)) : high > low && low <= 0 && high >= 0 ? ground : double.NaN;
                if (axis is { } over && !double.IsNaN(at))
                    drawn.Add(Axis(at, over));
                break;
            }
        }
        if (drawn.Count > 0)
            items.Add(new ClipItem(x0 * Pt, y0 * Pt, (x1 - x0) * Pt, (y1 - y0) * Pt, drawn));

        RectItem Axis(double at, RgbColor color)
        {
            var pen = SparklinePen(thick);
            var (from, to) = (SparklineStroke(x0 + 12.5 * scale, pen), SparklineStroke(x1 - 12.5 * scale, pen));
            return new RectItem(from * Pt, (SparklineStroke(at, pen) - pen / 2) * Pt, (to - from) * Pt, pen * Pt, color);
        }
    }

    /// <summary>
    /// The color a value of a sparkline takes beyond its series' (a line's marker, a column's color), the later of
    /// those that hold winning: markers (lines only), negative, first, last, high, low; or <paramref name="otherwise"/>.
    /// And whether it is one of its own, not that of all markers.
    /// On a date axis all values of the first date are the first (measured), so those of the last one are the last.
    /// </summary>
    (RgbColor? Color, bool Own) Marked(SheetSparklines.Group group, SheetSparklines.Plot plot, int k, double value, RgbColor? otherwise)
    {
        var (color, own) = (otherwise, false);
        var values = plot.Values;
        bool At(int end) => plot.Slot(end) == plot.Slot(k);
        if (group.Markers && group.Type == SheetSparklines.Kind.Line)
            color = Color(group.MarkerColor, Color(group.Series, SparklineSeries));
        if (group.Negative && value < 0)
            (color, own) = (Color(group.NegativeColor, SparklineNegative), true);
        static bool Held(double? value) => value is { } held && !double.IsNaN(held);
        var first = group.First && At(Array.FindIndex(values, Held));
        if (first)
            (color, own) = (Color(group.FirstColor, Color(group.Series, SparklineSeries)), true);
        if (group.Last && At(Array.FindLastIndex(values, Held)) && !(first && plot.Slots != null))
            (color, own) = (Color(group.LastColor, Color(group.Series, SparklineSeries)), true);
        if ((group.High || group.Low) && SheetSparklines.Extent(values) is (var lowest, var highest))
        {
            if (group.High && value == highest)
                (color, own) = (Color(group.HighColor, Color(group.Series, SparklineSeries)), true);
            if (group.Low && value == lowest)
                (color, own) = (Color(group.LowColor, Color(group.Series, SparklineSeries)), true);
        }
        return (color, own);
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
