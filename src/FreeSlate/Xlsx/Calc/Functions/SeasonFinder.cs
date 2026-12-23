namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// Finds the length of the season of a row of values the way Excel does when none is given (FORECAST.ETS.SEASONALITY).
/// The parts of the spectrum that stand out are only hints: they say near which lags to look for a hill of the
/// autocorrelation, and the top of the hill is the length. Where no hint leads to one, a single part that outshines all
/// others decides by itself. The idea is that of published methods for finding periods; the tests and limits are read
/// off Excel's answers: this gives 98 % of those to some 10,000 series, most of them made to lie on its limits.
/// </summary>
static class SeasonFinder
{
    /// <summary>The least correlation of the values with themselves a season later.</summary>
    const double LeastCorrelation = 0.45;

    /// <summary>How many parts of the spectrum are followed, the strongest first.</summary>
    const int MostHints = 12;

    /// <summary>The length of the season; 0 where there is none.</summary>
    public static int Find(double[] values)
    {
        var count = values.Length;
        // A season has to fit into the values two and a half times.
        var longest = (int)Math.Min(2L * count / 5, Functions.LongestSeason);
        if (longest < 2)
            return 0;
        var rest = WithoutLine(values);
        double squares = 0, all = 0;
        for (var i = 0; i < count; i++)
            (squares, all) = (squares + rest[i] * rest[i], all + values[i] * values[i]);
        // A straight line: what is left are the errors of the arithmetic.
        if (!double.IsFinite(squares) || squares <= 1e-24 * all)
            return 0;
        for (var i = 0; i < count; i++)
            rest[i] /= Math.Sqrt(squares / count);
        var powers = Fourier.Powers(Tapered(rest));
        var order = new int[powers.Length];
        for (var i = 0; i < order.Length; i++)
            order[i] = i;
        Array.Sort(order, (i, j) => powers[i] != powers[j] ? powers[j].CompareTo(powers[i]) : i.CompareTo(j));
        double mean = 0;
        foreach (var power in powers)
            mean += power / powers.Length;
        if (count > 10)
        {
            var correlation = Fourier.Correlation(rest);
            for (var i = 0; i < Math.Min(order.Length, MostHints) && powers[order[i]] >= mean; i++)
            {
                var season = Follow(correlation, count, order[i] + 1);
                if (season >= 2 && season <= longest)
                    return season;
            }
        }
        return Outstanding(powers, order, mean, count) is var found && found <= longest ? found : 0;
    }

    /// <summary>The values less the line through them.</summary>
    static double[] WithoutLine(double[] values)
    {
        double mean = 0, products = 0, squares = 0;
        foreach (var value in values)
            mean += value / values.Length;
        var middle = (values.Length - 1) / 2.0;
        for (var i = 0; i < values.Length; i++)
            (products, squares) = (products + (i - middle) * (values[i] - mean), squares + (i - middle) * (i - middle));
        var rest = new double[values.Length];
        for (var i = 0; i < rest.Length; i++)
            rest[i] = values[i] - mean - products / squares * (i - middle);
        return rest;
    }

    /// <summary>The values faded in and out over a tenth of them on each side, in cosine shape, so that the ends make no spectrum of their own.</summary>
    static double[] Tapered(double[] values)
    {
        var tapered = (double[])values.Clone();
        var side = values.Length / 10;
        for (var i = 0; i < side; i++)
        {
            var weight = (1 - Math.Cos(Math.PI * (2 * i + 1) / (2 * side))) / 2;
            tapered[i] *= weight;
            tapered[^(i + 1)] *= weight;
        }
        return tapered;
    }

    /// <summary>The season a part of the spectrum leads to that swings so many times over all values; 0 where it leads nowhere.</summary>
    static int Follow(double[] correlation, int count, int swings)
    {
        var near = (int)Math.Floor((double)count / swings + 0.5);
        if (near is 4 or 5 && Short(correlation, count, near))
            return near;
        if (near < 4)
            return 0;
        var top = Hill(correlation, count, near);
        return top >= 6 || top is 4 or 5 && near >= 6 && Short(correlation, count, top) ? top : 0;
    }

    /// <summary>
    /// Whether 4 or 5 is the season. So short a hill has no slopes to be measured. It counts where the correlation falls behind
    /// it (from 5 to 6, from 6 to 9), or where that two seasons later is the highest around and falls behind it.
    /// </summary>
    static bool Short(double[] correlation, int count, int season)
    {
        if (correlation[season] < LeastCorrelation)
            return false;
        var end = Math.Min(season == 4 ? 6 : 9, correlation.Length - 1);
        if (end >= season + 2 && new Line(correlation, season + 1, end).Slope < 0)
            return true;
        var twice = 2 * season;
        if (twice + 2 >= correlation.Length || twice > 0.625 * count || correlation[twice + 1] <= correlation[twice + 2])
            return false;
        var far = Math.Min(3 * season - (count > (season == 4 ? 30 : 20) ? 1 : 0), correlation.Length - 1);
        return Top(correlation, season + 1, far) == twice;
    }

    /// <summary>
    /// The top of the hill of the correlation near a lag, 0 where there is none. The lags looked at are those the neighbouring
    /// parts of the spectrum stand for, and one more on each side. Two lines are laid through them that meet at the lag where
    /// they fit best; the first has to rise more and the second less than the line through three lags on either side of them.
    /// </summary>
    static int Hill(double[] correlation, int count, int near)
    {
        if (near >= count)
            return 0;
        var last = correlation.Length - 1;
        var from = Math.Max(2, (int)Math.Floor((double)count * near / (count + near) + 0.5) - 1);
        var beyond = (int)Math.Min(Math.Floor((double)count * near / (count - near) + 0.5), int.MaxValue - 9);
        var to = Math.Min(beyond + 1, last);
        if (to - from < 4)
            return 0;
        var (least, rises, falls) = (double.PositiveInfinity, 0.0, 0.0);
        var (left, right) = (new Line(correlation, from, from + 1), new Line(correlation, from + 1, to));
        for (var meet = from + 2; meet <= to - 2; meet++)
        {
            left.Add(meet, correlation[meet]);
            right.Take(meet - 1, correlation[meet - 1]);
            var misfit = left.Misfit + right.Misfit;
            if (misfit < least)
                (least, rises, falls) = (misfit, left.Slope, right.Slope);
        }
        var around = new Line();
        for (var lag = Math.Max(2, from - 3); lag < from; lag++)
            around.Add(lag, correlation[lag]);
        for (var lag = beyond; lag <= Math.Min(beyond + 2, last); lag++)
            around.Add(lag, correlation[lag]);
        if (!(rises > around.Slope && falls < around.Slope))
            return 0;
        var top = Top(correlation, from, to);
        return correlation[top] >= LeastCorrelation ? top : 0;
    }

    static int Top(double[] correlation, int from, int to)
    {
        var top = from;
        for (var lag = from + 1; lag <= to; lag++)
        {
            if (correlation[lag] > correlation[top])
                top = lag;
        }
        return top;
    }

    /// <summary>
    /// The season of the strongest part of the spectrum where it stands out: nearly twice as strong as the next for
    /// seasons up to 5, else two and a half standard deviations above the mean of all.
    /// </summary>
    static int Outstanding(double[] powers, int[] order, double mean, int count)
    {
        if (powers.Length < 2)
            return 0;
        var highest = powers[order[0]];
        var season = (int)Math.Ceiling((double)count / (order[0] + 1) - 0.5);
        if (season < 2)
            return 0;
        if (season <= 5)
            return highest >= (2 - 3.0 / count) * powers[order[1]] ? season : 0;
        // Excel's deviation takes the mean of the squares over one fewer than there are, but not that of the powers (measured to ten digits).
        double squares = 0;
        foreach (var power in powers)
            squares += power * power;
        return highest - mean >= 2.5 * Math.Sqrt(squares / (powers.Length - 1) - mean * mean) ? season : 0;
    }

    /// <summary>The line of least squares through values at lags, which can be added and taken away.</summary>
    struct Line
    {
        double count, x, y, xx, xy, yy;

        public Line(double[] values, int from, int to)
        {
            for (var i = from; i <= to; i++)
                Add(i, values[i]);
        }

        public void Add(double at, double value) => Change(at, value, 1);

        public void Take(double at, double value) => Change(at, value, -1);

        void Change(double at, double value, int sign)
        {
            count += sign;
            x += sign * at;
            y += sign * value;
            xx += sign * at * at;
            xy += sign * at * value;
            yy += sign * value * value;
        }

        /// <summary>How much it rises from lag to lag; 0 through fewer than two values.</summary>
        public readonly double Slope => count < 2 ? 0 : (xy - x * y / count) / (xx - x * x / count);

        /// <summary>The mean of the squares of what lies beside it.</summary>
        public readonly double Misfit => Math.Max(0, yy - y * y / count - Slope * (xy - x * y / count)) / count;
    }

    /// <summary>Discrete Fourier transforms, straight from their definition for few values and by halving for many.</summary>
    static class Fourier
    {
        /// <summary>The powers of the waves that swing 1, 2 … and up to half as many times over the values as there are.</summary>
        public static double[] Powers(double[] values)
        {
            var count = values.Length;
            var powers = new double[count / 2];
            if (count <= 1024)
            {
                var (cosines, sines) = (new double[count], new double[count]);
                for (var i = 0; i < count; i++)
                    (sines[i], cosines[i]) = Math.SinCos(2 * Math.PI * i / count);
                for (var k = 1; k <= powers.Length; k++)
                {
                    double re = 0, im = 0;
                    for (int i = 0, at = 0; i < count; i++, at = (at + k) % count)
                        (re, im) = (re + values[i] * cosines[at], im - values[i] * sines[at]);
                    powers[k - 1] = re * re + im * im;
                }
                return powers;
            }
            // For any count: k i = (k^2 + i^2 - (k - i)^2) / 2 makes the sum a convolution with the wave exp(pi i j^2 / count),
            // which transforms of a power of two can do.
            var size = 1;
            while (size < 2 * count)
                size *= 2;
            var (waveRe, waveIm) = (new double[count], new double[count]);
            for (long i = 0; i < count; i++)
                (waveIm[i], waveRe[i]) = Math.SinCos(Math.PI * (i * i % (2L * count)) / count);
            var (a, b, c, d) = (new double[size], new double[size], new double[size], new double[size]);
            for (var i = 0; i < count; i++)
            {
                (a[i], b[i]) = (values[i] * waveRe[i], -values[i] * waveIm[i]);
                (c[i], d[i]) = (waveRe[i], waveIm[i]);
                if (i > 0)
                    (c[size - i], d[size - i]) = (waveRe[i], waveIm[i]);
            }
            Transform(a, b);
            Transform(c, d);
            // The way back is the way there with the imaginary part turned around; the length does not matter for comparing powers but is put right.
            for (var i = 0; i < size; i++)
                (a[i], b[i]) = (a[i] * c[i] - b[i] * d[i], -(a[i] * d[i] + b[i] * c[i]));
            Transform(a, b);
            for (var k = 1; k <= powers.Length; k++)
                powers[k - 1] = (a[k] * a[k] + b[k] * b[k]) / size / size;
            return powers;
        }

        /// <summary>
        /// The mean product of the values with those some lags later, for lags up to two fewer than there are values.
        /// </summary>
        public static double[] Correlation(double[] values)
        {
            var count = values.Length;
            var correlation = new double[count - 1];
            if (count <= 1024)
            {
                for (var lag = 0; lag < correlation.Length; lag++)
                {
                    double sum = 0;
                    for (var i = lag; i < count; i++)
                        sum += values[i] * values[i - lag];
                    correlation[lag] = sum / (count - lag);
                }
                return correlation;
            }
            // The products of all lags are the transform of the powers, with as many zeros behind the values as there are.
            var size = 1;
            while (size < 2 * count)
                size *= 2;
            var (re, im) = (new double[size], new double[size]);
            values.CopyTo(re, 0);
            Transform(re, im);
            for (var i = 0; i < size; i++)
                (re[i], im[i]) = (re[i] * re[i] + im[i] * im[i], 0);
            Transform(re, im);
            for (var lag = 0; lag < correlation.Length; lag++)
                correlation[lag] = re[lag] / size / (count - lag);
            return correlation;
        }

        /// <summary>
        /// The transform in place of a power of two of complex values: the values at even and at odd places are
        /// transformed by themselves, and each pair of results put together, X(k) = E(k) + w^k O(k), X(k + half) = E(k) - w^k O(k).
        /// </summary>
        static void Transform(double[] re, double[] im)
        {
            var size = re.Length;
            // Taking even before odd places again and again puts a value where the bits of its place read backwards.
            for (int i = 1, j = 0; i < size; i++)
            {
                var bit = size / 2;
                for (; (j & bit) != 0; bit /= 2)
                    j ^= bit;
                j |= bit;
                if (i < j)
                    ((re[i], re[j]), (im[i], im[j])) = ((re[j], re[i]), (im[j], im[i]));
            }
            var (cosines, sines) = (new double[size / 2], new double[size / 2]);
            for (var i = 0; i < size / 2; i++)
                (sines[i], cosines[i]) = Math.SinCos(-2 * Math.PI * i / size);
            for (var half = 1; half < size; half *= 2)
            {
                var stride = size / (2 * half);
                for (var start = 0; start < size; start += 2 * half)
                {
                    for (var k = 0; k < half; k++)
                    {
                        var (i, j) = (start + k, start + k + half);
                        var (c, s) = (cosines[k * stride], sines[k * stride]);
                        var (x, y) = (re[j] * c - im[j] * s, re[j] * s + im[j] * c);
                        (re[j], im[j]) = (re[i] - x, im[i] - y);
                        (re[i], im[i]) = (re[i] + x, im[i] + y);
                    }
                }
            }
        }
    }
}
