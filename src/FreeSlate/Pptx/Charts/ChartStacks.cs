namespace FreeSlate.Pptx.Charts;

/// <summary>How the values of stacked series add up.</summary>
static class ChartStacks
{
    /// <summary>
    /// Where the values of a category end, one on another, each as its share of them all where <paramref name="percent"/> says so:
    /// bars stack what lies above zero and what lies below it apart, lines and areas all of it. A value axis spans these ends and
    /// begins at zero by the same rule as with other series, so that small series on a tall one leave it far above (measured in
    /// Excel: 90 sets of values for each of eight stacked kinds; shares of 0.98 and more begin at 97.5 %).
    /// </summary>
    public static IEnumerable<double> Ends(IEnumerable<double?> values, bool percent, bool bars) =>
        Places(values, percent, bars).Places.OfType<double>();

    /// <summary>The same with null where a series has no value, and the whole the values are shares of (1 where they are none).</summary>
    static (List<double?> Places, double Whole) Places(IEnumerable<double?> values, bool percent, bool bars)
    {
        var all = values.ToList();
        var whole = percent ? all.Sum(v => Math.Abs(v ?? 0)) : 1;
        double above = 0, below = 0;
        return (all.ConvertAll<double?>(value =>
        {
            if (value is not { } own)
                return null;
            var part = percent ? whole == 0 ? 0 : own / whole : own;
            return bars && part < 0 ? below += part : above += part;
        }), whole);
    }

    /// <summary>Where the values of a series lie on its axis, stacked or not, and the whole each of them is a share of.</summary>
    public static (List<double?> Places, List<double> Wholes) Of(ChartGroup group, ChartSeries series)
    {
        if (!group.Stacked)
            return (series.Values, [.. series.Values.Select(_ => 1.0)]);
        var place = group.Series.IndexOf(series);
        List<double?> places = [];
        List<double> wholes = [];
        for (var i = 0; i < series.Values.Count; i++)
        {
            var (ends, whole) = Places(group.Series.Select(s => s.Values.ElementAtOrDefault(i)), group.PercentStacked, group.IsBar);
            places.Add(ends[place]);
            wholes.Add(whole);
        }
        return (places, wholes);
    }
}
