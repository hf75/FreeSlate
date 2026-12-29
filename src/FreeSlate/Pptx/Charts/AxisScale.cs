using System.Globalization;

namespace FreeSlate.Pptx.Charts;

/// <summary>The scale of a value axis: range, major and minor unit.</summary>
public readonly record struct AxisScale(double Min, double Max, double MajorUnit, double MinorUnit, double? LogBase = null)
{
    /// <summary>Position of <paramref name="value"/> between Min (0) and Max (1).</summary>
    public double Fraction(double value)
    {
        if (LogBase is { } b)
        {
            var lo = Math.Log(Min, b);
            var hi = Math.Log(Max, b);
            return value <= 0 || hi <= lo ? 0 : (Math.Log(value, b) - lo) / (hi - lo);
        }
        return Max > Min ? (value - Min) / (Max - Min) : 0;
    }

    /// <summary>The major tick values from Min to Max.</summary>
    public IEnumerable<double> Ticks() => Steps(MajorUnit);

    public IEnumerable<double> MinorTicks() => LogBase is { } b ? Between(b) : Steps(MinorUnit);

    /// <summary>
    /// Between two powers of a base the smaller steps are the parts of the greater one: 2 to 9 below 10, 10 to 90 below 100, none below 2
    /// (measured: xlsx/print/k-powers).
    /// </summary>
    IEnumerable<double> Between(double b)
    {
        foreach (var tick in Ticks())
        {
            var next = tick * Power(b, MajorUnit);
            for (var k = 1; k < Math.Min(b, 1000); k++)
            {
                if (k * next / b is var minor && minor > tick * (1 + 1e-9) && minor <= Max * (1 + 1e-9))
                    yield return minor;
            }
        }
    }

    /// <summary>The unit of such a scale is a factor, a power of its base.</summary>
    static double Power(double b, double unit) => Math.Pow(b, Math.Max(1, Math.Round(Math.Log(Math.Max(unit, b), b))));

    IEnumerable<double> Steps(double unit)
    {
        if (LogBase is { } b)
        {
            // At most as many as on an even scale: a file may say a base next to 1 (the format allows 2 to 1000).
            var (v, step) = (Min, Power(b, unit));
            for (var i = 0; i <= 1000 && v > 0 && v <= Max * (1 + 1e-9); i++, v *= step)
                yield return v;
            yield break;
        }
        if (unit <= 0 || Max <= Min)
            yield break;
        // The ends are as exact as numbers of their size are: from 99999999.9 to 100000000.1 it is four steps of 0.05.
        var count = (int)Math.Floor((Max - Min) / unit + Math.Min(1e-3, 1e-9 + (Math.Abs(Min) + Math.Abs(Max)) * 1e-15 / unit));
        for (var i = 0; i <= Math.Min(count, 1000); i++)
            yield return Clean(Min + i * unit, unit);
    }

    /// <summary>The same for a multiple of a unit, which is zero where it is nothing beside it.</summary>
    public static double Clean(double value, double unit) => Math.Abs(value) < 1e-9 * unit ? 0 : Clean(value);

    /// <summary>Removes floating point noise such as 0.30000000000000004 (rounds to 13 significant digits).</summary>
    public static double Clean(double value)
    {
        if (!double.IsFinite(value) || Math.Abs(value) < 1e-290)
            return value;
        // Math.Round takes 0 to 15 decimals; values below 0.001 or from 10^13 on round at a power of ten instead.
        var digits = 12 - (int)Math.Floor(Math.Log10(Math.Abs(value)));
        if (digits is >= 0 and <= 15)
            return Math.Round(value, digits);
        var scale = Math.Pow(10, Math.Abs(digits));
        return digits > 0 ? Math.Round(value * scale) / scale : Math.Round(value / scale) * scale;
    }
}

/// <summary>
/// Automatic value axis scaling like Office (catalog: chart.axisScaling): zero is included unless the data lie
/// within the top sixth of their maximum, the maximum gets 5 % headroom, and the major unit is the smallest
/// 1-2-5 step that keeps the number of intervals within what the axis length allows.
/// </summary>
public static class AxisScaling
{
    /// <param name="headroom">Whether the maximum gets 5 % headroom (flat charts; 3D charts do without).</param>
    /// <param name="powers">How many powers a logarithmic scale has room to mark; where there are more it marks every second, third, …</param>
    /// <param name="points">Whether the axis is one of points with x and y, which begins as close below the lowest as it ends above the highest.</param>
    /// <param name="bubbles">The share of the range by which bubbles reach beyond their middles (see <see cref="Bubbles"/>), 0 for all other kinds.</param>
    public static AxisScale Compute(double dataMin, double dataMax, ChartAxis axis, int maxIntervals, bool percent = false, bool headroom = true, double powers = double.MaxValue,
        bool points = false, double bubbles = 0) => Compute(dataMin, dataMax, axis, _ => maxIntervals, percent, headroom, powers, points, bubbles);

    /// <param name="maxIntervals">How many intervals the axis has room for by the largest value on it with the room above it.</param>
    internal static AxisScale Compute(double dataMin, double dataMax, ChartAxis axis, Func<double, int> maxIntervals, bool percent = false, bool headroom = true, double powers = double.MaxValue,
        bool points = false, double bubbles = 0)
    {
        if (axis.LogBase is { } logBase and > 1)
            return Logarithmic(dataMin, dataMax, axis, logBase, powers, bubbles);

        // 100 % stacked: nothing stands above the whole.
        headroom &= !percent;
        if (double.IsInfinity(dataMin) || double.IsInfinity(dataMax) || double.IsNaN(dataMin) || double.IsNaN(dataMax))
            (dataMin, dataMax) = (0, 1);
        var (least, most) = (dataMin, dataMax);
        if (dataMin == dataMax)
        {
            if (dataMax == 0) (dataMin, dataMax, headroom) = (0, 1, false);
            else if (dataMax > 0) dataMin = 0;
            else dataMax = 0;
        }

        // The minimum: zero unless all values are positive and close together (or all negative). Where they are close, the axis
        // begins half their range below them, that of points 5 % (measured in Excel: 240 of 240 ranges of all sizes and signs
        // for each of eight kinds). An end that is said counts as the last value there.
        var near = bubbles > 0 ? 0 : points ? 0.05 : 0.5;
        double lo = dataMin, hi = dataMax;
        if (axis.Min is { } fixedMin) lo = fixedMin;
        else if (dataMin >= 0) lo = (axis.Max ?? dataMax) is var highest && highest - dataMin > highest / 6 ? 0 : dataMin - (highest - dataMin) * near;
        if (axis.Max is { } fixedMax) hi = fixedMax;
        else if (dataMax <= 0) hi = (axis.Min ?? dataMin) is var lowest && dataMax - lowest > -lowest / 6 ? 0 : dataMax + (dataMax - lowest) * near;

        // Headroom of 5 % of the range on the open ends; that of bubbles counts from the values themselves, not from zero.
        var range = Math.Max(hi - lo, Math.Abs(hi) * 1e-9 + 1e-300);
        var top = axis.Max != null ? hi : bubbles > 0 ? Math.Max(hi, most + bubbles * range) : hi > 0 && headroom ? hi + 0.05 * range : hi;
        var bottom = axis.Min != null ? lo : bubbles > 0 ? Math.Min(lo, least - bubbles * range) : lo < 0 && dataMin < 0 && headroom ? lo - 0.05 * range : lo;
        // An end said beyond all values has the other one as far from it as zero is (measured: 11 and values up to 10 give 11 … 23
        // by 2, -5 as the maximum of values from 2 on -10 … -5 by 0.5), a unit away where the unit is said.
        if (hi <= lo && (axis.Min == null || axis.Max == null))
        {
            if (axis.Min is { } first)
                top = axis.MajorUnit is { } step and > 0 ? first + step : first == 0 ? 1 : first + Math.Abs(first);
            else if (axis.Max is { } last)
                bottom = axis.MajorUnit is { } step and > 0 ? last - step : last == 0 ? -1 : last - Math.Abs(last);
        }

        var major = axis.MajorUnit is { } fixedMajor and > 0 ? fixedMajor : NiceUnit(top - bottom, Math.Max(1, maxIntervals(top)));
        // Where one end is said and the other automatic, the ticks count from the one said (measured: a maximum of 700000 and
        // data down to -479325 give -700000 … 700000 by 200000; in Excel a minimum of 7 and data up to 100 give 7 … 107 by 10).
        var min = axis.Min ?? (axis.Max is { } ceiling
            ? ceiling - Math.Ceiling(AxisScale.Clean((ceiling - bottom) / major)) * major
            : Math.Floor(AxisScale.Clean(bottom / major)) * major);
        var max = axis.Max ?? (axis.Min is { } floor
            ? floor + Math.Ceiling(AxisScale.Clean((top - floor) / major)) * major
            : Math.Ceiling(AxisScale.Clean(top / major)) * major);
        if (axis.Min == null && axis.Max == null && dataMin >= 0 && min < 0 && bubbles <= 0) min = 0;
        if (max <= min) max = min + major;
        var minor = axis.MinorUnit is { } fixedMinor and > 0 ? fixedMinor : major / 5;
        return new AxisScale(AxisScale.Clean(min, major), AxisScale.Clean(max, major), major, minor);
    }

    /// <summary>
    /// The scale of an axis in LibreOffice. It begins at zero where Excel's does, and leaves a twentieth beyond the values, at the top of all that lies
    /// below them down to where the axis begins, but no more than a step that is said; the smallest step of 1, 2 or 5 counts with which it has no more steps than have
    /// room. An axis across of points never begins at zero for its own sake; it keeps that twentieth on both sides, and goes from a single value to its double
    /// (measured with LibreOffice 26.8 on 220 axes).
    /// </summary>
    /// <param name="intervals">How many steps have room.</param>
    /// <param name="percent">Whether the axis shows shares of a whole, above which nothing stands.</param>
    /// <param name="across">Whether it is the axis across of points.</param>
    internal static AxisScale Near(double least, double most, ChartAxis axis, int intervals, bool percent, bool across)
    {
        if (!double.IsFinite(least) || !double.IsFinite(most))
            (least, most) = (0, 1);
        if (axis.LogBase is { } power and > 1)
            return NearPowers(least, most, axis, power, across);
        var (lo, hi, below, above) = (least, most, !percent, !percent);
        if (least == most)
        {
            if (most == 0) (lo, hi, below, above) = (0, 1, false, false);
            else if (across) (lo, hi, below, above) = most > 0 ? (0.95 * most, 2 * most, false, false) : (2 * most, 0.95 * most, false, false);
            else if (most > 0) (lo, below) = (0, false);
            else (hi, above) = (0, false);
        }
        else if (!across)
        {
            if (least >= 0) (lo, below) = ((axis.Max ?? most) - least > (axis.Max ?? most) / 6 ? 0 : least - (most - least) / 2, false);
            else if (most <= 0) (hi, above) = (most - (axis.Min ?? least) > -(axis.Min ?? least) / 6 ? 0 : most + (most - least) / 2, false);
        }
        // Ends that are said and have no value between them are left to the common rule.
        if (axis.Min >= hi || axis.Max <= lo || axis.Min >= axis.Max)
            return Compute(least, most, axis, intervals, percent);

        var beyond = axis.MajorUnit is > 0 and var unit ? unit : double.PositiveInfinity;
        var bottom = axis.Min ?? lo - (below ? Math.Min(beyond, 0.05 * (hi - lo)) : 0);
        if (across && least >= 0 && axis.Min == null)
            bottom = Math.Max(0, bottom);
        (double Down, double Up) Ends(double step)
        {
            // Steps count from an end that is said.
            var down = axis.Min ?? (axis.Max is { } last ? last - Math.Ceiling(AxisScale.Clean((last - bottom) / step)) * step : Math.Floor(AxisScale.Clean(bottom / step)) * step);
            var top = hi + (above ? Math.Min(beyond, 0.05 * (hi - down)) : 0);
            if (across && most <= 0)
                top = Math.Min(0, top);
            return (down, axis.Max ?? (axis.Min is { } first ? first + Math.Ceiling(AxisScale.Clean((top - first) / step)) * step : Math.Ceiling(AxisScale.Clean(top / step)) * step));
        }
        var major = axis.MajorUnit is { } said and > 0 ? said : NiceUnit((axis.Max ?? hi) - bottom, Math.Max(1, intervals));
        for (var tries = 0; axis.MajorUnit is not > 0 && tries < 9 && Ends(major) is var (from, to) && Math.Ceiling(AxisScale.Clean((to - from) / major)) > intervals; tries++)
            major = NiceUnit(major * 1.5, 1);
        var (min, max) = Ends(major);
        if (max <= min) max = min + major;
        // Steps have a half, unless the file says into how many parts they are divided.
        var parts = int.TryParse(ChartRemarks.Read(axis.Element, "parts"), NumberStyles.None, CultureInfo.InvariantCulture, out var several) && several is > 0 and < 100 ? several : 2;
        return new AxisScale(AxisScale.Clean(min, major), AxisScale.Clean(max, major), major, axis.MinorUnit is { } minor and > 0 ? minor : major / parts);
    }

    /// <summary>The powers around the values in LibreOffice; one whose least value is a power itself begins at the power before it, but an axis across of points.</summary>
    static AxisScale NearPowers(double least, double most, ChartAxis axis, double power, bool across)
    {
        least = least > 0 ? least : 1;
        most = Math.Max(most, least);
        var (from, to) = (Math.Log(least, power), Math.Log(most, power));
        var min = axis.Min is > 0 and var first ? first : Math.Pow(power, across ? Math.Floor(from + 1e-9) : Math.Ceiling(from - 1e-9) - 1);
        var max = axis.Max is { } last && last > min ? last : Math.Pow(power, Math.Ceiling(to - 1e-9));
        if (max <= min) max = min * power;
        return new AxisScale(min, max, axis.MajorUnit ?? power, axis.MinorUnit ?? power, power);
    }

    /// <summary>The smallest 1, 2 or 5 × 10ⁿ step that divides <paramref name="range"/> into at most <paramref name="maxIntervals"/> parts.</summary>
    public static double NiceUnit(double range, int maxIntervals)
    {
        if (range <= 0)
            return 1;
        var raw = range / maxIntervals;
        var power = Math.Pow(10, Math.Floor(Math.Log10(raw)));
        foreach (var step in new[] { 1.0, 2, 5, 10 })
        {
            if (step * power >= raw * (1 - 1e-9))
                return AxisScale.Clean(step * power);
        }
        return AxisScale.Clean(10 * power);
    }

    /// <summary>
    /// The share of the range of the values by which the axes of bubbles reach beyond their middles, at a bubble scale (1 for
    /// 100 %), however large each bubble is, the chart or the axis: 0.165 of the scale (measured in Excel: 1,600 of 1,600
    /// axes of two bubbles at five scales in four sizes of the chart, 480 of 480 of other values).
    /// </summary>
    public static double Bubbles(double scale) => 0.165 * scale;

    /// <summary>The powers around the data, and always 1 (measured in Excel: vbaexcel3/12, Powers: data from 1000 on begin at 1, data up to 0.004 end there).</summary>
    static AxisScale Logarithmic(double dataMin, double dataMax, ChartAxis axis, double logBase, double powers, double bubbles)
    {
        dataMin = dataMin > 0 ? dataMin : 1;
        dataMax = Math.Max(dataMax, dataMin);
        // A fixed minimum of zero or below stands on no such scale.
        var min = axis.Min is > 0 and var least ? least : Math.Min(1, Math.Pow(logBase, Math.Floor(Math.Log(dataMin, logBase) + 1e-9)));
        var max = axis.Max ?? Math.Max(1, Math.Pow(logBase, Math.Ceiling(Math.Log(dataMax, logBase) - 1e-9)));
        if (max <= min) max = min * logBase;
        // Excel mixes the values with their logarithms for bubbles (measured: values up to 1000 end at 997495, up to 50 at 4833).
        if (bubbles > 0 && axis.Max == null && Math.Log(max, logBase) is var end && max * (dataMax - end + bubbles * (end - Math.Log(min, logBase))) is var odd && odd > min)
            max = odd;
        var major = axis.MajorUnit ?? Math.Pow(logBase, Math.Clamp(Math.Ceiling(Math.Log(max / min, logBase) / Math.Max(1, powers) - 1e-9), 1, 300));
        return new AxisScale(min, max, major, axis.MinorUnit ?? major, logBase);
    }
}
