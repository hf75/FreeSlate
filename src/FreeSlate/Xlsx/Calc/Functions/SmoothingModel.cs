namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// Exponential smoothing with an additive error, trend and season, fitted to a row of values as Excel does it:
/// <code>
/// error = value - (level + trend + season)
/// level = level + trend + alpha * error,  trend = trend + beta * error,  season = season + gamma * error
/// forecast(h) = level + h * trend + season of that place
/// </code>
/// Excel does not search the parameters freely: it tries a fixed list of them and takes the one whose errors are
/// smallest, those of the last values being the errors of a forecast made before them (measured: alpha, beta and gamma
/// of all series are one of these, .9/.001, .751/.001/.001 …).
/// </summary>
sealed class SmoothingModel
{
    /// <summary>What is tried without a season: alpha and beta. Where several fit alike, the first is taken.</summary>
    static readonly (double Alpha, double Beta, double Gamma)[] Flat =
    [
        (0.9, 0.001, 0), (0.75, 0.001, 0), (0.5, 0.001, 0), (0.25, 0.001, 0), (0.1, 0.001, 0), (0.9, 0.899, 0), (0.75, 0.749, 0), (0.5, 0.499, 0), (0.25, 0.249, 0), (0.1, 0.099, 0),
        (0.998, 0.899, 0), (0.998, 0.749, 0), (0.998, 0.499, 0), (0.998, 0.249, 0), (0.998, 0.099, 0), (0.002, 0.001, 0), (0.126, 0.001, 0), (0.126, 0.125, 0), (0.5, 0.25, 0),
        (0.333333, 0.166667, 0), (0.666667, 0.166667, 0), (0.666667, 0.5, 0), (0.166667, 0.0833333, 0), (0.833333, 0.0833333, 0), (0.833333, 0.75, 0),
    ];

    /// <summary>What is tried with one: alpha, beta and gamma.</summary>
    static readonly (double Alpha, double Beta, double Gamma)[] Seasonal =
    [
        (0.751, 0.001, 0.001), (0.501, 0.001, 0.001), (0.251, 0.001, 0.001), (0.126, 0.001, 0.001), (0.9, 0.001, 0.099), (0.75, 0.001, 0.249), (0.5, 0.001, 0.499), (0.25, 0.001, 0.749), (0.1, 0.001, 0.899),
        (0.9, 0.899, 0.099), (0.75, 0.749, 0.249), (0.5, 0.499, 0.499), (0.25, 0.249, 0.749), (0.1, 0.099, 0.899), (0.998, 0.899, 0.001), (0.998, 0.749, 0.001), (0.998, 0.499, 0.001), (0.998, 0.249, 0.001),
        (0.998, 0.099, 0.001), (0.002, 0.001, 0.125), (0.002, 0.001, 0.25), (0.002, 0.001, 0.5), (0.002, 0.001, 0.75), (0.126, 0.125, 0.001), (0.251, 0.25, 0.001), (0.501, 0.5, 0.001), (0.751, 0.75, 0.001),
        (0.5, 0.25, 0.001), (0.251, 0.001, 0.25), (0.251, 0.25, 0.25), (0.5, 0.25, 0.25), (0.333333, 0.166667, 0.166667), (0.666667, 0.166667, 0.166667), (0.666667, 0.5, 0.166667), (0.333333, 0.166667, 0.5),
        (0.166667, 0.0833333, 0.0833333), (0.833333, 0.0833333, 0.0833333), (0.833333, 0.75, 0.0833333), (0.166667, 0.0833333, 0.75),
    ];

    readonly int count;
    readonly double level, trend, variance;

    /// <summary>What each place of the season adds, by the place of the first value; one place without a season.</summary>
    readonly double[] seasons;

    /// <summary>How fast the level follows the errors.</summary>
    public double Alpha { get; }

    /// <summary>How fast the trend does.</summary>
    public double Beta { get; }

    /// <summary>How fast the seasons do. Without a season Excel tells the smallest step of the numbers around 1.</summary>
    public double Gamma { get; }

    /// <summary>The mean absolute error over the mean absolute step of the values before those it was measured at (MASE).</summary>
    public double ScaledError { get; }

    /// <summary>The mean of the errors as parts of the mean of value and forecast (SMAPE).</summary>
    public double PercentageError { get; }

    /// <summary>The mean absolute error (MAE).</summary>
    public double AbsoluteError { get; }

    /// <summary>The root of the mean square error (RMSE).</summary>
    public double SquareError { get; }

    /// <summary>Fits the model to values one step apart.</summary>
    /// <param name="season">The length of the season; 0 for none. One that is too long for the values is left out as if there were none.</param>
    public SmoothingModel(double[] values, int season)
    {
        count = values.Length;
        // The values have to go seven tenths of the way beyond one season (measured for seasons of 2 to 60: 5 values for 2, 19 for 12, 88 for 60).
        var length = season >= 2 && 7L * count >= 10L * (season + 1) ? season : 1;
        var rows = Extended(values, length);
        var begin = Begin(rows, length, out var slope);
        var candidates = length > 1 ? Seasonal : Flat;
        var chosen = candidates[0];
        var smallest = double.PositiveInfinity;
        foreach (var candidate in candidates)
        {
            var sum = Judge(rows, candidate, slope, begin, smallest);
            if (sum < smallest)
                (smallest, chosen) = (sum, candidate);
        }
        (Alpha, Beta, Gamma) = chosen;
        // Once more over the values given, now for their errors and the state at the end. The errors told are those of the last values, though followed.
        seasons = (double[])begin.Clone();
        var (l, b) = (values[0] - slope - seasons[0], slope);
        var first = count - KeptBack(count, length);
        var measured = first < count ? first : 0;
        var trends = new double[count];
        double absolute = 0, squares = 0, parts = 0, all = 0;
        for (var t = 0; t < count; t++)
        {
            ref var s = ref seasons[t % length];
            var error = values[t] - (l + b + s);
            l += b + Alpha * error;
            b += Beta * error;
            s += Gamma * error;
            trends[t] = b;
            all += error * error;
            if (t < measured)
                continue;
            absolute += Math.Abs(error);
            squares += error * error;
            var mean = (Math.Abs(values[t]) + Math.Abs(values[t] - error)) / 2;
            parts += mean > 0 ? Math.Abs(error) / mean : 0;
        }
        AbsoluteError = absolute / (count - measured);
        SquareError = Math.Sqrt(squares / (count - measured));
        PercentageError = parts / (count - measured);
        variance = all / count;
        double steps = 0;
        for (var t = 1; t < first; t++)
            steps += Math.Abs(values[t] - values[t - 1]);
        ScaledError = steps > 0 ? AbsoluteError / (steps / (first - 1)) : 0;
        // A trend that swung more in the later half than it went anywhere is not trusted: Excel goes on from the last value
        // with the slope it began with then, and tells a beta of .001.
        var half = count > 10 ? count / 2 : 0;
        var later = trends.AsSpan(Math.Min(half + 1, count));
        if (later.Length > 0)
        {
            double sum = 0, swing = 0;
            foreach (var x in later)
                sum += x;
            foreach (var x in later)
                swing += (x - sum / later.Length) * (x - sum / later.Length);
            if (Math.Sqrt(swing / later.Length) > Math.Abs(sum / (half > 0 ? half : count)))
            {
                Beta = 0.001;
                b = slope;
                l = values[count - 1] - seasons[(count - 1) % length];
            }
        }
        (level, trend) = (l, b);
        if (length == 1)
            Gamma = Math.BitIncrement(1.0) - 1;
    }

    /// <summary>
    /// How many of the last values are kept back to judge the forecast by: none of ten, else a fifth, but at least ten
    /// and two seasons, and never more than four tenths.
    /// </summary>
    static int KeptBack(int count, int season) => count <= 10 ? 0 : (int)Math.Min(4L * count / 10, Math.Max(Math.Max(10, 2L * season), (count + 4L) / 5));

    /// <summary>
    /// The values with more behind them where they are fewer than three and a half seasons (without one: seven values):
    /// the first season again and again, each raised by how much a season's places rise on the average.
    /// </summary>
    static double[] Extended(double[] values, int season)
    {
        var period = Math.Max(season, 2);
        var length = (int)((7L * period + 1) / 2);
        if (values.Length >= length)
            return values;
        var rows = new double[length];
        values.CopyTo(rows, 0);
        double rise = 0;
        if (season < 2)
            rise = Slope(values, 0, 1) * period;
        else
        {
            for (var p = 0; p < period; p++)
                rise += Slope(values, p, period);
            rise /= period;
        }
        for (var t = values.Length; t < length; t++)
            rows[t] = values[t % period] + rise * (t / period);
        return rows;
    }

    /// <summary>The slope of the line through every so-manieth value from one on, by its place among them; 0 through one.</summary>
    static double Slope(double[] values, int from, int by)
    {
        var n = (values.Length - from + by - 1) / by;
        if (n < 2)
            return 0;
        double mean = 0, products = 0, squares = 0;
        for (var i = 0; i < n; i++)
            mean += values[from + i * by];
        mean /= n;
        var middle = (n - 1) / 2.0;
        for (var i = 0; i < n; i++)
        {
            products += (i - middle) * (values[from + i * by] - mean);
            squares += (i - middle) * (i - middle);
        }
        return products / squares;
    }

    /// <summary>
    /// What each place of the season adds at the beginning, and the slope of what is left: how far the values lie from
    /// the mean of two seasons around them, in the first three seasons, less the mean of all places.
    /// </summary>
    static double[] Begin(double[] rows, int season, out double slope)
    {
        var begin = new double[season];
        if (season > 1)
        {
            var windows = Math.Min(rows.Length - 2 * season, 3 * season);
            var counts = new int[season];
            for (var i = 0; i < windows; i++)
            {
                double mean = 0;
                for (var k = i; k < i + 2 * season; k++)
                    mean += rows[k];
                var t = i + season / 2 - 1;
                begin[t % season] += rows[t] - mean / (2 * season);
                counts[t % season]++;
            }
            double all = 0;
            for (var p = 0; p < season; p++)
                all += begin[p] /= Math.Max(counts[p], 1);
            for (var p = 0; p < season; p++)
                begin[p] -= all / season;
        }
        var rest = new double[rows.Length];
        for (var t = 0; t < rest.Length; t++)
            rest[t] = rows[t] - begin[t % season];
        slope = Slope(rest, 0, 1);
        return begin;
    }

    /// <summary>
    /// The sum of the square errors of parameters: one step ahead up to where values are kept back, from there on
    /// those of the forecast made at that point. Stops where it is beyond the smallest found.
    /// </summary>
    static double Judge(double[] rows, (double Alpha, double Beta, double Gamma) candidate, double slope, double[] begin, double smallest)
    {
        var length = begin.Length;
        var state = (double[])begin.Clone();
        var (l, b) = (rows[0] - slope - state[0], slope);
        var followed = rows.Length - KeptBack(rows.Length, length);
        double sum = 0;
        for (var t = 0; t < followed; t++)
        {
            ref var s = ref state[t % length];
            var error = rows[t] - (l + b + s);
            l += b + candidate.Alpha * error;
            b += candidate.Beta * error;
            s += candidate.Gamma * error;
            sum += error * error;
        }
        for (var t = followed; t < rows.Length && sum < smallest; t++)
        {
            var error = rows[t] - (l + (t - followed + 1) * b + state[t % length]);
            sum += error * error;
        }
        return sum;
    }

    double At(double steps)
    {
        var place = (count - 1 + steps) % seasons.Length;
        return level + steps * trend + seasons[(int)(place < 0 ? place + seasons.Length : place)];
    }

    /// <summary>The forecast for a number of steps after the last value; between two steps on the line from one to the other. Before the last value it is the same line and season continued backwards.</summary>
    public double Forecast(double steps)
    {
        var whole = Math.Truncate(steps);
        var value = At(whole);
        // Backwards, a part of a step goes on from the later step the way the one behind it leads (measured: with a season
        // the forecast for -15.75 steps goes on from that for -15 by the difference to -14).
        return whole == steps ? value : value + (steps - whole) * (At(whole + 1) - value);
    }

    /// <summary>
    /// The standard deviation of the forecast's error so many steps after the last value: the errors made so far, each
    /// step further adding what the parameters would have carried on of its own. Between two steps the variance lies on a line.
    /// </summary>
    public double Deviation(double steps)
    {
        var whole = Math.Floor(steps);
        var value = Spread(whole);
        return Math.Sqrt(variance * (whole == steps ? value : value + (steps - whole) * (Spread(whole + 1) - value)));
    }

    /// <summary>The variance so many whole steps ahead in units of the errors': 1 and the squares of alpha + j beta (and gamma where j is a whole season) for every j before.</summary>
    double Spread(double steps)
    {
        if (steps < 1)
            return 0;
        var m = steps - 1;
        var sum = 1 + m * Alpha * Alpha + Alpha * Beta * m * (m + 1) + Beta * Beta * (m * (m + 1) * (2 * m + 1) / 6);
        if (seasons.Length > 1)
        {
            // Where j is k seasons, gamma comes to it: (x + gamma)^2 is x^2 + gamma (2 x + gamma).
            var k = Math.Floor(m / seasons.Length);
            sum += Gamma * ((2 * Alpha + Gamma) * k + Beta * seasons.Length * k * (k + 1));
        }
        return sum;
    }
}
