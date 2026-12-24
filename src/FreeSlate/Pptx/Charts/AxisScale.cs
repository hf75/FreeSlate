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
        var count = (int)Math.Floor((Max - Min) / unit + 1e-9);
        for (var i = 0; i <= Math.Min(count, 1000); i++)
            yield return Clean(Min + i * unit);
    }

    /// <summary>Removes floating point noise such as 0.30000000000000004 (rounds to 13 significant digits).</summary>
    public static double Clean(double value)
    {
        if (Math.Abs(value) < 1e-12)
            return 0;
        if (!double.IsFinite(value))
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
    public static AxisScale Compute(double dataMin, double dataMax, ChartAxis axis, int maxIntervals, bool percent = false, bool headroom = true, double powers = double.MaxValue)
    {
        if (axis.LogBase is { } logBase and > 1)
            return Logarithmic(dataMin, dataMax, axis, logBase, powers);

        if (percent)
        {
            // 100 % stacked: exactly 0 … 100 % (or −100 %), without headroom.
            var pMin = axis.Min ?? (dataMin < -1e-12 ? -1 : 0);
            var pMax = axis.Max ?? (dataMax > 1e-12 || pMin == 0 ? 1 : 0);
            var pMajor = axis.MajorUnit is { } m and > 0 ? m : NiceUnit(pMax - pMin, Math.Max(1, maxIntervals));
            return new AxisScale(pMin, pMax, pMajor, axis.MinorUnit is { } n and > 0 ? n : pMajor / 5);
        }
        if (double.IsInfinity(dataMin) || double.IsInfinity(dataMax) || double.IsNaN(dataMin) || double.IsNaN(dataMax))
            (dataMin, dataMax) = (0, 1);
        if (dataMin == dataMax)
        {
            if (dataMax == 0) (dataMin, dataMax, headroom) = (0, 1, false);
            else if (dataMax > 0) dataMin = 0;
            else dataMax = 0;
        }

        // The minimum: zero unless all values are positive and close together (or all negative).
        double lo = dataMin, hi = dataMax;
        if (axis.Min is { } fixedMin) lo = fixedMin;
        else if (dataMin >= 0) lo = dataMax - dataMin > dataMax / 6 ? 0 : dataMin - (dataMax - dataMin) / 2;
        if (axis.Max is { } fixedMax) hi = fixedMax;
        else if (dataMax <= 0) hi = dataMax - dataMin > -dataMin / 6 ? 0 : dataMax + (dataMax - dataMin) / 2;

        // Headroom of 5 % of the range on the open ends.
        var range = Math.Max(hi - lo, Math.Abs(hi) * 1e-9 + 1e-300);
        var top = axis.Max == null && hi > 0 && headroom ? hi + 0.05 * range : hi;
        var bottom = axis.Min == null && lo < 0 && dataMin < 0 && headroom ? lo - 0.05 * range : lo;

        var major = axis.MajorUnit is { } fixedMajor and > 0 ? fixedMajor : NiceUnit(top - bottom, Math.Max(1, maxIntervals));
        // With a fixed maximum and an automatic minimum the ticks count down from the maximum (measured: a maximum of
        // 700000 and data down to -479325 give -700000 … 700000 by 200000).
        var min = axis.Min ?? (axis.Max is { } ceiling
            ? ceiling - Math.Ceiling(AxisScale.Clean((ceiling - bottom) / major)) * major
            : Math.Floor(AxisScale.Clean(bottom / major)) * major);
        var max = axis.Max ?? Math.Ceiling(AxisScale.Clean(top / major)) * major;
        if (axis.Min == null && dataMin >= 0 && min < 0) min = 0;
        if (max <= min) max = min + major;
        var minor = axis.MinorUnit is { } fixedMinor and > 0 ? fixedMinor : major / 5;
        return new AxisScale(AxisScale.Clean(min), AxisScale.Clean(max), major, minor);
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

    /// <summary>The powers around the data, and always 1 (measured in Excel: vbaexcel3/12, Powers: data from 1000 on begin at 1, data up to 0.004 end there).</summary>
    static AxisScale Logarithmic(double dataMin, double dataMax, ChartAxis axis, double logBase, double powers)
    {
        dataMin = dataMin > 0 ? dataMin : 1;
        dataMax = Math.Max(dataMax, dataMin);
        // A fixed minimum of zero or below stands on no such scale.
        var min = axis.Min is > 0 and var least ? least : Math.Min(1, Math.Pow(logBase, Math.Floor(Math.Log(dataMin, logBase) + 1e-9)));
        var max = axis.Max ?? Math.Max(1, Math.Pow(logBase, Math.Ceiling(Math.Log(dataMax, logBase) - 1e-9)));
        if (max <= min) max = min * logBase;
        var major = axis.MajorUnit ?? Math.Pow(logBase, Math.Clamp(Math.Ceiling(Math.Log(max / min, logBase) / Math.Max(1, powers) - 1e-9), 1, 300));
        return new AxisScale(min, max, major, axis.MinorUnit ?? major, logBase);
    }
}
