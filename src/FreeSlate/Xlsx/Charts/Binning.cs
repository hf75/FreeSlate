namespace FreeSlate.Xlsx.Charts;

/// <summary>The intervals a histogram has where its file says none.</summary>
static class Binning
{
    /// <summary>
    /// How wide they are: Scott's normal reference rule, 3.5 sample standard deviations over the cube root of the number of the values, to two significant digits
    /// (measured: 4.047 gives intervals 4 wide, 3.3214 3.3, 2204.8 2200, 0.27623 0.28, 17.505 18).
    /// </summary>
    public static double Width(IReadOnlyList<double> values) => Short(3.5 * Deviation(values) / Math.Cbrt(values.Count));

    /// <summary>The bounds beyond which all values share an interval: three standard deviations from their mean, to two significant digits (measured: 73.03 gives 73, −12.43 −12, 46.48 46).</summary>
    public static (double Overflow, double Underflow) Bounds(IReadOnlyList<double> values) =>
        values.Count == 0 ? (0, 0) : (Short(values.Average() + 3 * Deviation(values)), Short(values.Average() - 3 * Deviation(values)));

    /// <summary>The intervals of values as they are drawn: how wide each is, and how many there are with those beyond the bounds.</summary>
    public static (double Width, int Count) Of(IReadOnlyList<double> values, ChartBins bins)
    {
        if (values.Count == 0)
            return (1, 1);
        var (over, under) = Bounds(values);
        var (overflow, underflow) = (bins.Overflow is { } o ? double.IsNaN(o) ? over : o : (double?)null, bins.Underflow is { } u ? double.IsNaN(u) ? under : u : (double?)null);
        var inner = values.Where(v => (underflow == null || v > underflow) && (overflow == null || v <= overflow)).DefaultIfEmpty(values[0]).ToList();
        var length = (overflow ?? inner.Max()) - (underflow ?? inner.Min());
        var beyond = (overflow != null ? 1 : 0) + (underflow != null ? 1 : 0);
        if (bins is { Kind: BinKind.Count, Value: >= 1 })
            return (length / bins.Value, (int)bins.Value + beyond);
        var width = bins is { Kind: BinKind.Width, Value: > 0 } ? bins.Value : Width(values);
        if (!(width > 0))
            width = Math.Max(1, length);
        return (width, Math.Max(1, (int)Math.Ceiling(length / width - 1e-9)) + beyond);
    }

    static double Deviation(IReadOnlyList<double> values)
    {
        var mean = values.Average();
        return Math.Sqrt(values.Sum(v => (v - mean) * (v - mean)) / Math.Max(1, values.Count - 1));
    }

    static double Short(double value)
    {
        if (value == 0 || !double.IsFinite(value))
            return value;
        var magnitude = Math.Pow(10, Math.Floor(Math.Log10(Math.Abs(value))) - 1);
        return Math.Round(value / magnitude, MidpointRounding.AwayFromZero) * magnitude;
    }
}
