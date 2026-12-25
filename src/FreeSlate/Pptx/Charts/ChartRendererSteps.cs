namespace FreeSlate.Pptx.Charts;

/// <summary>Into how many steps an axis of values is divided: by the room its numbers take, told or not.</summary>
public sealed partial class ChartRenderer
{
    /// <summary>
    /// How many intervals an axis has room for, up to ten. Numbers that stand along it take five fourths of the width of their
    /// digits each, which are those of the largest value the axis has room for and at least six, whatever their format says and the unit
    /// they are shown in; of numbers across it, as beside an upright axis, fit as many as lines less two. Turned ones take the
    /// width or the height of their box, but between 45 and 90 degrees the other one of the two (measured in Excel: the lengths at
    /// which axes of 17 ranges of values change their steps, within 0.05 pt, with letters of seven fonts and turned by 20 angles, and
    /// that long names do not count; PowerPoint and Word step 46 axes of charts just as long as Excel would: xlsx/print/c-steps).
    /// </summary>
    /// <param name="length">The length of the plot area with the labels, without the titles.</param>
    /// <param name="largest">The largest value with the room above it.</param>
    int Intervals(AxisLayout layout, double length, double largest)
    {
        var (angle, along) = (Math.Min(90, Math.Abs(HandTurn(layout) ?? 0)), layout.Axis.Horizontal);
        var (width, line) = (1.25 * Math.Max(6, Digits(largest)) * Width("0", layout.Style), LineStep(layout.Style));
        var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
        var each = along == angle is <= 45 or 90 ? width * cos + line * sin : width * sin + line * cos;
        var across = along ? angle > 45 : angle < 45;
        return Math.Clamp((int)Math.Floor((length - ValueAxisSlack) / Math.Max(1, each)) - (across ? 2 : 0), 1, 10);
    }

    /// <summary>The digits before the point.</summary>
    static int Digits(double value) => Math.Abs(value) is >= 10 and < double.PositiveInfinity and var size ? (int)Math.Floor(Math.Log10(size) + 1e-12) + 1 : 1;

    /// <summary>
    /// How far the numbers at the ends of an axis reach beyond it, that at its beginning (at the left or below) first. Those of a level
    /// axis: half of their width, and turned, where they hang from their marks by an end, the width across on that side and the line's
    /// height across on the other; upright ones take no room. Those of an upright axis: half of the height of their box less
    /// <paramref name="margin"/> (measured in Excel at eleven angles, also with the axis reversed and at the other side, in PowerPoint
    /// and Word with numbers turned by 45, 60 and 90 degrees: xlsx/print/c-steps).
    /// </summary>
    (double Beginning, double End) NumberReach(AxisLayout layout, double margin = 6)
    {
        if (layout.Labels.Count == 0)
            return (0, 0);
        // A number counts as it would without the unit of the axis (measured in Excel: 0,15 like 15).
        double Wide(double value) => Width(AxisNumber(value, Format(layout)), layout.Style);
        var ticks = layout.Scale.Ticks().ToList();
        var (first, last) = (Wide(ticks[0]), Wide(ticks[^1]));
        if (layout.Axis.Reversed)
            (first, last) = (last, first);
        var (sin, cos) = Turned(layout);
        var line = LineHeight(layout.Style);
        if (!layout.Axis.Horizontal)
            return (Math.Max(0, (first * sin + line * cos) / 2 - margin), Math.Max(0, (last * sin + line * cos) / 2 - margin));
        return layout.Rotation == 0 ? (first / 2, last / 2) : layout.Rotation < 0 ? (first * cos, line * cos) : (line * cos, last * cos);
    }

    /// <summary>The sine and the cosine of the turn of an axis's labels, whichever way they are turned.</summary>
    static (double Sin, double Cos) Turned(AxisLayout layout)
    {
        var (sin, cos) = Math.SinCos(layout.Rotation * Math.PI / 180);
        return (Math.Abs(sin), Math.Abs(cos));
    }

    /// <summary>
    /// A level axis whose steps are narrower than the digits of its longer end takes every second one only, once, and keeps the small steps
    /// between them (measured in Excel, also where the ends are said and the numbers are turned; the room at the end of the axis stays
    /// that of its last number: xlsx/print/c-steps).
    /// </summary>
    /// <param name="length">The width of the plot area without the labels, also around a box in space.</param>
    void TakeEverySecond(AxisLayout layout, double length)
    {
        var scale = layout.Scale;
        if (!layout.Axis.Horizontal || layout.Axis.MajorUnit != null || scale.LogBase != null || scale.Max <= scale.Min
            || length / Math.Max(1, (scale.Max - scale.Min) / scale.MajorUnit) >= Digits(Math.Max(Math.Abs(scale.Min), Math.Abs(scale.Max))) * Width("0", layout.Style))
            return;
        layout.Scale = Scales[layout.Axis.Id] = scale with { MajorUnit = 2 * scale.MajorUnit };
        var widest = layout.MaxLabelWidth;
        TellNumbers(layout);
        layout.MaxLabelWidth = widest;
    }

    /// <summary>
    /// A number at an axis, where General has room for nine characters with the sign (measured in Excel on 48 axes, whose numbers are
    /// 333333333, 3,333E+09, -2E+08 and 6,667E-05: xlsx/print/c-formats; labels at points write 1700000000).
    /// </summary>
    string AxisNumber(double value, string format) => ex != null ? Told(value, format) : NumberFormat.Format(value, format, culture, model.Date1904, general: 9);

    /// <summary>The numbers at the steps of an axis, with the colors of their format.</summary>
    void TellNumbers(AxisLayout layout)
    {
        var (unit, format) = (DisplayUnit(layout.Axis), Format(layout));
        layout.Labels = layout.Scale.Ticks().Select(v => AxisNumber(v / unit, format)).ToList();
        layout.LabelColors = layout.Scale.Ticks().Select(v => NumberFormat.Color(v / unit, format)).ToList();
        layout.MaxLabelWidth = layout.Labels.Count == 0 ? 0 : layout.Labels.Max(l => Width(l, layout.Style));
    }
}
