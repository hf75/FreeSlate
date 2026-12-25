namespace FreeSlate.Xlsx.Calc;

// Statistical tests and confidence intervals.
static partial class Functions
{
    static void RegisterHypothesis()
    {
        // The half width of the interval: the normal (or t) quantile of 1 − alpha/2 times the deviation over the root
        // of the size. The size is cut to a whole number and must be at least 1; with one, CONFIDENCE.T has no degrees
        // of freedom and is #DIV/0!.
        Set("CONFIDENCE.NORM", static (ref Args a) => Confidence(ref a, student: false));
        Set("CONFIDENCE", static (ref Args a) => Confidence(ref a, student: false));
        Set("CONFIDENCE.T", static (ref Args a) => Confidence(ref a, student: true));
        Set("CHISQ.TEST", ChiSquaredTest);
        Set("CHITEST", ChiSquaredTest);
        Set("F.TEST", FisherTest);
        Set("FTEST", FisherTest);
        Set("T.TEST", StudentTest);
        Set("TTEST", StudentTest);
        Set("Z.TEST", NormalTest);
        Set("ZTEST", NormalTest);
    }

    static Value Confidence(ref Args a, bool student)
    {
        var (alpha, deviation, size) = (a.Number(0), a.Number(1), a.Number(2));
        if (a.Failed)
            return a.Failure;
        size = Math.Truncate(size);
        if (alpha <= 0 || alpha >= 1 || deviation <= 0 || size < 1)
            return Value.BadNumber;
        double quantile;
        if (student)
        {
            if (size == 1)
                return Value.DivisionByZero;
            if (size - 1 > 1e10)
                return Value.BadNumber;
            quantile = StudentInverse(1 - alpha / 2, alpha / 2, size - 1);
        }
        else
        {
            var p = 1 - alpha / 2;
            if (!IsProbability(p))
                return Value.BadNumber;
            quantile = SpecialMath.NormalQuantile(p);
        }
        return SpecialMath.Flush(quantile * deviation / Math.Sqrt(size));
    }

    /// <summary>The numbers of a test's sample: logical values, texts and empty cells do not count, in ranges and in
    /// arrays alike (measured: Z.TEST({3,TRUE,2,6},4) is Z.TEST({3,2,6},4)).</summary>
    /// <param name="ranges">Whether a range among the items (what OFFSET gives for several rows at once) is passed over; else it is #NUM!.</param>
    static bool Sample(Evaluator e, ArrayValue items, List<double> numbers, out Value failure, bool ranges = true)
    {
        failure = default;
        for (long i = 0; i < items.Count; i++)
        {
            var item = !ranges && items.At(i).IsReference ? Value.BadNumber : e.CountedItem(items.At(i));
            if (item.IsError)
            {
                failure = item;
                return false;
            }
            if (item.IsNumber)
                numbers.Add(item.Number);
        }
        return true;
    }

    static (double Mean, double Squares) Moments(List<double> numbers)
    {
        var sum = 0.0;
        foreach (var x in numbers)
            sum += x;
        var mean = sum / numbers.Count;
        var squares = 0.0;
        foreach (var x in numbers)
            squares += (x - mean) * (x - mean);
        return (mean, squares);
    }

    /// <summary>CHISQ.TEST: Pearson's statistic over the pairs of observed and expected numbers, taken in reading order
    /// from two ranges or arrays of the same size (measured: a column of four against a row of four), pairs with
    /// anything but two numbers left out. The degrees of freedom follow the observed shape whatever pairs are left:
    /// (rows − 1)·(columns − 1) for a table, one less than the count for a row or a column. An expected value of zero
    /// is #DIV/0!, and so are observed or expected values without any number, where numbers that make no pair are 1; one
    /// below zero is reckoned with, a statistic below zero in the end #NUM! (measured: CHISQ.TEST({1,"a"},{"b",2}) is 1,
    /// CHISQ.TEST({1,10,1;2,5,1},{1,3,7;1,4,-1}) 8.583401042653362E-05).</summary>
    static Value ChiSquaredTest(ref Args a)
    {
        if (!a.E.ToItems(a[0], out var observed, out var failure) || !a.E.ToItems(a[1], out var expected, out failure))
            return failure;
        if (observed.Count != expected.Count || observed.Count == 1)
            return Value.NA;
        // An error among the observed numbers comes before any among the expected ones.
        var blank = false;
        foreach (var array in new[] { observed, expected })
        {
            var any = false;
            for (long i = 0; i < array.Count; i++)
            {
                if (array.At(i).IsError)
                    return array.At(i);
                if (array.At(i).IsReference)
                    return Value.BadNumber;
                any |= array.At(i).IsNumber;
            }
            blank |= !any;
        }
        if (blank)
            return Value.DivisionByZero;
        var statistic = 0.0;
        for (long i = 0; i < observed.Count; i++)
        {
            var (o, e) = (observed.At(i), expected.At(i));
            if (!o.IsNumber || !e.IsNumber)
                continue;
            if (e.Number == 0)
                return Value.DivisionByZero;
            statistic += (o.Number - e.Number) * (o.Number - e.Number) / e.Number;
        }
        if (statistic < 0)
            return Value.BadNumber;
        var freedom = observed.Rows == 1 || observed.Columns == 1 ? observed.Count - 1 : (double)(observed.Rows - 1) * (observed.Columns - 1);
        return SpecialMath.Flush(SpecialMath.IncompleteGamma(freedom / 2, statistic / 2).Upper);
    }

    /// <summary>F.TEST: twice the smaller tail of the F distribution at the ratio of the two sample variances.</summary>
    static Value FisherTest(ref Args a)
    {
        if (!a.E.ToItems(a[0], out var one, out var failure) || !a.E.ToItems(a[1], out var two, out failure))
            return failure;
        var first = new List<double>();
        var second = new List<double>();
        if (!Sample(a.E, one, first, out failure, ranges: false) || !Sample(a.E, two, second, out failure, ranges: false))
            return failure;
        if (first.Count < 2 || second.Count < 2)
            return Value.DivisionByZero;
        var (_, squaresFirst) = Moments(first);
        var (_, squaresSecond) = Moments(second);
        var varianceFirst = squaresFirst / (first.Count - 1);
        var varianceSecond = squaresSecond / (second.Count - 1);
        if (varianceFirst == 0 || varianceSecond == 0)
            return Value.DivisionByZero;
        var (lower, upper) = FisherTailPair(varianceFirst / varianceSecond, first.Count - 1, second.Count - 1);
        return SpecialMath.Flush(2 * Math.Min(lower, upper));
    }

    /// <summary>T.TEST: paired (type 1), two samples of equal variance (2) or of unequal variance with Welch's
    /// degrees of freedom (3); one or two tails. Tails and type are read the old way. Pairs leave out those with
    /// anything but two numbers.</summary>
    static Value StudentTest(ref Args a)
    {
        var (tails, type) = (Arithmetic.Near(a.Number(2)), Arithmetic.Near(a.Number(3)));
        if (!a.Items(0, out var one) | !a.Items(1, out var two) || a.Failed)
            return a.Failure;
        if (tails is not (1 or 2) || type is not (1 or 2 or 3))
            return Value.BadNumber;
        double t, freedom;
        if (type == 1)
        {
            if (one.Count != two.Count)
                return Value.NA;
            var differences = new List<double>();
            for (long i = 0; i < one.Count; i++)
            {
                var (x, y) = (one.At(i), two.At(i));
                if (x.IsError)
                    return x;
                if (y.IsError)
                    return y;
                if (x.IsReference || y.IsReference)
                    return Value.BadNumber;
                if (x.IsNumber && y.IsNumber)
                    differences.Add(x.Number - y.Number);
            }
            if (differences.Count < 2)
                return Value.DivisionByZero;
            var (mean, squares) = Moments(differences);
            if (squares == 0)
                return Value.DivisionByZero;
            var n = differences.Count;
            t = mean / Math.Sqrt(squares / (n - 1) / n);
            freedom = n - 1;
        }
        else
        {
            var first = new List<double>();
            var second = new List<double>();
            if (!Sample(a.E, one, first, out var failure, ranges: false) || !Sample(a.E, two, second, out failure, ranges: false))
                return failure;
            if (first.Count < 2 || second.Count < 2)
                return Value.DivisionByZero;
            var (meanFirst, squaresFirst) = Moments(first);
            var (meanSecond, squaresSecond) = Moments(second);
            double n1 = first.Count, n2 = second.Count;
            if (type == 2)
            {
                freedom = n1 + n2 - 2;
                var pooled = (squaresFirst + squaresSecond) / freedom;
                var spread = Math.Sqrt(pooled * (1 / n1 + 1 / n2));
                if (spread == 0)
                    return Value.DivisionByZero;
                t = (meanFirst - meanSecond) / spread;
            }
            else
            {
                var u = squaresFirst / (n1 - 1) / n1;
                var v = squaresSecond / (n2 - 1) / n2;
                if (u + v == 0)
                    return Value.DivisionByZero;
                t = (meanFirst - meanSecond) / Math.Sqrt(u + v);
                freedom = (u + v) * (u + v) / (u * u / (n1 - 1) + v * v / (n2 - 1));
            }
        }
        var tail = SpecialMath.StudentTails(Math.Abs(t), freedom, SpecialMath.BetaForm.Logarithms).Upper;
        return SpecialMath.Flush(tails * tail);
    }

    /// <summary>Z.TEST: the upper tail of the normal distribution at the mean's distance from x in standard errors,
    /// with the given deviation or the sample's own. A single value for the sample is read as a number, a text that
    /// is none being #VALUE! (measured: Z.TEST("5",4,2) and Z.TEST(TRUE,4,2) are #DIV/0!, one number being too few
    /// even with the deviation given).</summary>
    static Value NormalTest(ref Args a)
    {
        var numbers = new List<double>();
        var single = !a[0].IsArray && !a[0].IsReference;
        var first = single ? a.Number(0) : 0;
        var x = a.Number(1);
        var given = a.Count > 2;
        var deviation = given ? a.Number(2) : 0;
        if (a.Failed)
            return a.Failure;
        if (single)
            numbers.Add(first);
        // Several rectangles are one sample (measured: Z.TEST((D1:D2,D3),1) is Z.TEST(D1:D3,1)).
        for (var area = a[0].IsReference ? a[0].Reference : null; area != null; area = area.LastSheet == null ? area.Next : null)
        {
            var part = area.Next == null ? area : new Reference(area.Sheet, area.Range);
            if (!a.E.ToArray(Value.Of(part), out var cells, out var failure) || !Sample(a.E, cells, numbers, out failure))
                return failure;
        }
        if (a[0].IsArray && !Sample(a.E, a[0].Array, numbers, out var bad))
            return bad;
        if (numbers.Count == 0)
            return Value.NA;
        if (given && deviation <= 0)
            return Value.BadNumber;
        if (numbers.Count < 2)
            return Value.DivisionByZero;
        var (mean, squares) = Moments(numbers);
        if (!given)
        {
            if (squares == 0)
                return Value.DivisionByZero;
            deviation = Math.Sqrt(squares / (numbers.Count - 1));
        }
        var z = (mean - x) / (deviation / Math.Sqrt(numbers.Count));
        return SpecialMath.Flush(SpecialMath.NormalCdf(-z));
    }
}
