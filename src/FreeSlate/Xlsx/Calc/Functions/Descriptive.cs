namespace FreeSlate.Xlsx.Calc;

// What describes a set of numbers: spread, shape, the most frequent value, frequencies.
static partial class Functions
{
    static void RegisterDescriptive()
    {
        Set("VAR", static (ref Args a) => Spread(ref a, all: false, sample: true, root: false));
        Set("VAR.S", static (ref Args a) => Spread(ref a, all: false, sample: true, root: false));
        Set("VARA", static (ref Args a) => Spread(ref a, all: true, sample: true, root: false));
        Set("VARP", static (ref Args a) => Spread(ref a, all: false, sample: false, root: false));
        Set("VAR.P", static (ref Args a) => Spread(ref a, all: false, sample: false, root: false));
        Set("VARPA", static (ref Args a) => Spread(ref a, all: true, sample: false, root: false));
        Set("STDEV", static (ref Args a) => Spread(ref a, all: false, sample: true, root: true));
        Set("STDEV.S", static (ref Args a) => Spread(ref a, all: false, sample: true, root: true));
        Set("STDEVA", static (ref Args a) => Spread(ref a, all: true, sample: true, root: true));
        Set("STDEVP", static (ref Args a) => Spread(ref a, all: false, sample: false, root: true));
        Set("STDEV.P", static (ref Args a) => Spread(ref a, all: false, sample: false, root: true));
        Set("STDEVPA", static (ref Args a) => Spread(ref a, all: true, sample: false, root: true));
        Set("DEVSQ", static (ref Args a) =>
        {
            var numbers = new List<double>();
            if (!GatherNumbers(ref a, numbers, all: false, listed: false, out var failure))
                return failure;
            if (numbers.Count == 0)
                return Value.BadNumber;
            // Always from the deviations from the mean (measured: unlike VAR, never from the sum of squares).
            var squares = Deviations(numbers, Mean(numbers));
            return Value.Of(Arithmetic.TooSmall(squares) ? 0 : squares);
        });
        Set("AVEDEV", static (ref Args a) =>
        {
            var numbers = new List<double>();
            if (!GatherNumbers(ref a, numbers, all: false, listed: false, out var failure))
                return failure;
            if (numbers.Count == 0)
                return Value.BadNumber;
            var mean = Mean(numbers);
            double sum = 0;
            foreach (var x in numbers)
                sum += Math.Abs(x - mean);
            // A mean deviation nearer to zero than the smallest number is 0 (measured: AVEDEV(EXP(-740),0)).
            var deviation = sum / numbers.Count;
            return Value.Of(Arithmetic.TooSmall(deviation) ? 0 : deviation);
        });
        Set("SKEW", static (ref Args a) => Skew(ref a, population: false));
        Set("SKEW.P", static (ref Args a) => Skew(ref a, population: true));
        Set("KURT", Kurtosis);
        Set("GEOMEAN", static (ref Args a) =>
        {
            var numbers = new List<double>();
            if (!GatherNumbers(ref a, numbers, all: false, listed: false, out var failure))
                return failure;
            if (numbers.Count == 0)
                return Value.BadNumber;
            // Only numbers above zero; one too near to zero to divide by is zero (measured: GEOMEAN(EXP(-740),1) is #NUM!).
            foreach (var x in numbers)
            {
                if (x <= 0 || Arithmetic.TooSmall(x))
                    return Value.BadNumber;
            }
            // The logarithms taken of the numbers over their mean, which keeps the digits of numbers near each other
            // (measured: GEOMEAN of 1E9+1, 1E9+2, ... 1E9+32 is 1000000010.4999999, where the plain logarithms lose
            // the last six digits). Excel's own way is not this one: of 49 results measured, 9 are one step away.
            var mean = Mean(numbers);
            if (!double.IsFinite(mean))
                mean = 1;
            double logs = 0;
            foreach (var x in numbers)
                logs += Math.Log(x / mean);
            return Value.Of(mean * Math.Exp(logs / numbers.Count));
        });
        Set("HARMEAN", static (ref Args a) =>
        {
            var numbers = new List<double>();
            if (!GatherNumbers(ref a, numbers, all: false, listed: true, out var failure))
                return failure;
            if (numbers.Count == 0)
                return Value.NA;
            double sum = 0;
            foreach (var x in numbers)
            {
                if (x <= 0 || Arithmetic.TooSmall(x))
                    return Value.BadNumber;
                sum += 1 / x;
            }
            // One over the mean of the reciprocals (measured: all 49 results, where n over their sum differs in 10).
            return Value.Of(1 / (sum / numbers.Count));
        });
        Set("STANDARDIZE", static (ref Args a) =>
        {
            var (x, mean, deviation) = (a.Number(0), a.Number(1), a.Number(2));
            if (a.Failed)
                return a.Failure;
            if (deviation <= 0 || Arithmetic.TooSmall(deviation))
                return Value.BadNumber;
            return Value.Of(Arithmetic.Divide(Arithmetic.Subtract(x, mean), deviation));
        });
        Set("FISHER", static (ref Args a) =>
        {
            var x = a.Number(0);
            if (a.Failed)
                return a.Failure;
            if (!(x > -1 && x < 1))
                return Value.BadNumber;
            return Value.Of(0.5 * Extended.Log(Arithmetic.Divide(Arithmetic.Add(1, x), Arithmetic.Subtract(1, x))));
        });
        Set("FISHERINV", static (ref Args a) =>
        {
            var y = a.Number(0);
            if (a.Failed)
                return a.Failure;
            // (e^2y - 1) / (e^2y + 1); where e^2y is too large for a number the quotient is 1 (measured: FISHERINV(1000) is 1).
            var e = Extended.Exp(2 * y);
            if (double.IsPositiveInfinity(e))
                return Value.Of(1.0);
            return Value.Of(Arithmetic.Divide(Arithmetic.Subtract(e, 1), Arithmetic.Add(e, 1)));
        });
        Set("TRIMMEAN", TrimmedMean);
        Set("MODE", static (ref Args a) => Mode(ref a, all: false));
        Set("MODE.SNGL", static (ref Args a) => Mode(ref a, all: false));
        Set("MODE.MULT", static (ref Args a) => Mode(ref a, all: true));
        Set("FREQUENCY", Frequency);
        SetForm("FREQUENCY", FitArguments);
        Set("PROB", Probability);
    }

    /// <summary>
    /// The numbers the spread and shape functions are given: as SUM counts them, but for the functions whose names end
    /// in A the texts and logical values of ranges count too (texts as 0), and still not those of an array (measured:
    /// VARA({1,TRUE,"a",4}) is VAR(1,4)). A range among the items of an array counts as its first cell, but for
    /// SKEW, SKEW.P, KURT, HARMEAN, TRIMMEAN and MODE it is #VALUE! (measured with OFFSET and an array of rows: VAR,
    /// STDEVA, VARPA, DEVSQ, AVEDEV and GEOMEAN take the first cells).
    /// </summary>
    static bool GatherNumbers(ref Args a, List<double> into, bool all, bool listed, out Value failure)
    {
        for (var i = 0; i < a.Count; i++)
        {
            var how = all && a[i].IsReference ? Evaluator.Counting.All : Evaluator.Counting.Plain;
            if (listed)
                how |= Evaluator.Counting.Listed;
            if (!a.E.EachNumber(a.From(i)[..1], ref into, static (ref List<double> list, double x) => list.Add(x), how, out failure))
                return false;
        }
        failure = default;
        return true;
    }

    /// <summary>The mean as the spread functions take it: the numbers added one after the other, over their count.</summary>
    static double Mean(List<double> numbers)
    {
        double sum = 0;
        foreach (var x in numbers)
            sum += x;
        return sum / numbers.Count;
    }

    /// <summary>The sum of the squared deviations from the mean.</summary>
    static double Deviations(List<double> numbers, double mean)
    {
        double sum = 0;
        foreach (var x in numbers)
        {
            var d = x - mean;
            sum += d * d;
        }
        return sum;
    }

    /// <summary>
    /// The variance the way Excel calculates it: from the sum and the sum of squares in one pass, the sample variance
    /// as (Σx² - (Σx)²/n)/(n-1) and the population variance as (nΣx² - (Σx)²)/n². Where that loses too much, Excel goes
    /// over the numbers again and takes the squared deviations from the mean: where what is left of the sum of
    /// squares is less than a hundredth of it, and where the variance comes out below a thousandth of the mean's size
    /// (measured with sets made for it: the two switch exactly there, VAR and VARP each by its own variance, for
    /// numbers as large as 1E16 and as small as 1E-12). A sum of squares, or a square of the sum, too large for a
    /// number is #NUM!, even where the deviations would fit (measured: VAR(1E154,2E154), and ten numbers 2E153 and
    /// 3E153); a variance nearer to zero than the smallest number is 0 (measured: VAR(1E-155,2E-155)).
    /// </summary>
    static double Variance(List<double> numbers, bool sample)
    {
        var n = numbers.Count;
        double sum = 0, squares = 0;
        foreach (var x in numbers)
        {
            sum += x;
            squares += x * x;
        }
        if (!double.IsFinite(squares) || !double.IsFinite(sum * sum) || !double.IsFinite(n * squares))
            return double.PositiveInfinity;
        var mean = sum / n;
        double left, variance, whole;
        if (sample)
        {
            left = squares - sum * sum / n;
            variance = left / (n - 1);
            whole = squares;
        }
        else
        {
            left = n * squares - sum * sum;
            variance = left / ((double)n * n);
            whole = n * squares;
        }
        if (!(left >= 0.01 * whole && variance >= 0.001 * Math.Abs(mean)))
            variance = Deviations(numbers, mean) / (sample ? n - 1 : n);
        return Arithmetic.TooSmall(variance) ? 0 : variance;
    }

    /// <summary>VAR, VARP, STDEV, STDEVP and their like.</summary>
    static Value Spread(ref Args a, bool all, bool sample, bool root)
    {
        var numbers = new List<double>();
        if (!GatherNumbers(ref a, numbers, all, listed: false, out var failure))
            return failure;
        if (numbers.Count == 0 || sample && numbers.Count == 1)
            return Value.DivisionByZero;
        var variance = Variance(numbers, sample);
        return Value.Of(root ? Math.Sqrt(variance) : variance);
    }

    /// <summary>
    /// SKEW and SKEW.P: the mean of the cubed standard scores, (x - mean)/s, with the sample's correction n/((n-1)(n-2))
    /// for SKEW. The deviation is taken from the deviations, never from the sum of squares, and each score is
    /// divided out before it is cubed (measured: all 47 and 45 results).
    /// </summary>
    static Value Skew(ref Args a, bool population)
    {
        var numbers = new List<double>();
        if (!GatherNumbers(ref a, numbers, all: false, listed: true, out var failure))
            return failure;
        var n = numbers.Count;
        if (n < 3)
            return Value.DivisionByZero;
        var mean = Mean(numbers);
        var variance = Deviations(numbers, mean) / (population ? n : n - 1);
        // No spread, or one too large for a number, is no skewness (measured: SKEW(1E154,2E154,4E154) is #DIV/0!).
        if (!(variance > 0) || !double.IsFinite(variance))
            return Value.DivisionByZero;
        var deviation = Math.Sqrt(variance);
        double cubes = 0;
        foreach (var x in numbers)
        {
            var z = (x - mean) / deviation;
            cubes += z * z * z;
        }
        return Value.Of(population ? cubes / n : n / ((double)(n - 1) * (n - 2)) * cubes);
    }

    /// <summary>
    /// KURT: n(n+1)/((n-1)(n-2)(n-3)) times the sum of the standard scores to the fourth power, less
    /// 3(n-1)²/((n-2)(n-3)); each score squared and the square squared (measured: 39 of 40 results; the one apart is
    /// KURT(-5,5,-5,5), -6.000000000000003 in Excel and -6.000000000000001 here).
    /// </summary>
    static Value Kurtosis(ref Args a)
    {
        var numbers = new List<double>();
        if (!GatherNumbers(ref a, numbers, all: false, listed: true, out var failure))
            return failure;
        var n = numbers.Count;
        if (n < 4)
            return Value.DivisionByZero;
        var mean = Mean(numbers);
        var variance = Deviations(numbers, mean) / (n - 1);
        if (!(variance > 0) || !double.IsFinite(variance))
            return Value.DivisionByZero;
        var deviation = Math.Sqrt(variance);
        double fourth = 0;
        foreach (var x in numbers)
        {
            var z = (x - mean) / deviation;
            var square = z * z;
            fourth += square * square;
        }
        var scale = (double)((long)n * (n + 1)) / ((double)(n - 1) * (n - 2) * (n - 3));
        var shift = 3 * (double)((long)(n - 1) * (n - 1)) / ((double)(n - 2) * (n - 3));
        return Value.Of(scale * fourth - shift);
    }

    /// <summary>
    /// TRIMMEAN: the mean of the numbers without the smallest and the largest, as many at each end as half the share
    /// asked for comes to, rounded down (measured: 7 numbers with 0.285714285714285 keep all, with
    /// 0.285714285714286 drop one at each end). The share is read before the numbers, its range checked after them.
    /// Excel adds up the numbers from the smallest kept to the largest kept in the order they come, and then takes
    /// off one at a time those equal to the smallest kept that were to be dropped, then those equal to the largest
    /// kept (measured: all 208 results; four times 0.1 with 0.5 is 0.10000000000000002, where adding the two kept
    /// gives 0.1).
    /// </summary>
    static Value TrimmedMean(ref Args a)
    {
        var share = a.Number(1);
        if (a.Failed)
            return a.Failure;
        var numbers = new List<double>();
        if (!a.E.EachNumber(a.From(0)[..1], ref numbers, static (ref List<double> list, double x) => list.Add(x), Evaluator.Counting.Listed, out var failure))
            return failure;
        if (numbers.Count == 0 || !(share >= 0 && share < 1))
            return Value.BadNumber;
        var n = numbers.Count;
        var cut = (int)Math.Floor(n * share / 2);
        var sorted = numbers.ToArray();
        System.Array.Sort(sorted);
        var (low, high) = (sorted[cut], sorted[n - cut - 1]);
        double sum = 0;
        int below = 0, above = 0;
        foreach (var x in numbers)
        {
            if (x < low)
                below++;
            else if (x > high)
                above++;
            else
                sum += x;
        }
        for (var i = below; i < cut; i++)
            sum -= low;
        for (var i = above; i < cut; i++)
            sum -= high;
        return Value.Of(sum / (n - 2 * cut));
    }

    /// <summary>What MODE gathers: the numbers in their order, and the first error.</summary>
    struct ModeTally
    {
        public List<double> Numbers;
        public Value Failure;
    }

    /// <summary>
    /// MODE, MODE.SNGL and MODE.MULT: the number that comes most often, compared exactly (0.1+0.2 is not 0.3). Of
    /// numbers that come equally often the one that came first; MODE.MULT gives all of them in a column, in the
    /// order they first came. Only numbers count: a text or logical value written as an argument too is passed over
    /// (measured: MODE(TRUE,1) is #N/A, MODE(1,1,"a") is 1), but an argument left empty or a single empty cell is
    /// #VALUE!, and so are several rectangles and the ranges among an array's items; the cells of several sheets are
    /// #REF!. Any error value is the result. No number twice is #N/A.
    /// </summary>
    static Value Mode(ref Args a, bool all)
    {
        var modes = new ModeTally { Numbers = [] };
        for (var i = 0; i < a.Count && modes.Failure.Kind != Kind.Error; i++)
        {
            ref readonly var value = ref a[i];
            switch (value.Kind)
            {
                case Kind.Number:
                    modes.Numbers.Add(value.Number);
                    break;
                case Kind.Error:
                    modes.Failure = value;
                    break;
                case Kind.Missing:
                case Kind.Empty:
                case Kind.Lambda:
                    modes.Failure = Value.BadValue;
                    break;
                case Kind.Reference:
                    {
                        var reference = value.Reference;
                        if (reference.Next != null)
                            modes.Failure = Value.BadValue;
                        else if (reference.LastSheet != null)
                            modes.Failure = Value.BadReference;
                        else if (reference.IsSingleCell)
                        {
                            var cell = a.E.Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column);
                            if (cell.IsNumber)
                                modes.Numbers.Add(cell.Number);
                            else if (cell.IsError)
                                modes.Failure = cell;
                            else if (cell.Kind == Kind.Empty)
                                modes.Failure = Value.BadValue;
                        }
                        else
                            a.E.Scan(reference, ref modes, static (ref ModeTally m, in Value cell) =>
                            {
                                if (cell.IsNumber)
                                    m.Numbers.Add(cell.Number);
                                else if (cell.IsError)
                                {
                                    m.Failure = cell;
                                    return false;
                                }
                                return true;
                            });
                        break;
                    }
                case Kind.Array:
                    {
                        var array = value.Array;
                        for (long k = 0; k < array.Count; k++)
                        {
                            var item = array.At(k);
                            if (item.IsNumber)
                                modes.Numbers.Add(item.Number);
                            else if (item.IsError || item.IsReference)
                            {
                                modes.Failure = item.IsError ? item : Value.BadValue;
                                break;
                            }
                        }
                        break;
                    }
            }
        }
        return modes.Failure.Kind == Kind.Error ? modes.Failure : Commonest(modes.Numbers, all);
    }

    /// <summary>The number that comes most often, the first of them where several do; with all, each of those in a column.</summary>
    static Value Commonest(List<double> numbers, bool all)
    {
        // How often each number comes, and where it came first.
        var counts = new Dictionary<double, (int Count, int First)>();
        var most = 0;
        for (var i = 0; i < numbers.Count; i++)
        {
            var x = numbers[i] == 0 ? 0 : numbers[i];
            var seen = counts.TryGetValue(x, out var known) ? (known.Count + 1, known.First) : (1, i);
            counts[x] = seen;
            most = Math.Max(most, seen.Item1);
        }
        if (most < 2)
            return Value.NA;
        var found = new List<(int First, double Number)>();
        foreach (var (number, (count, first)) in counts)
        {
            if (count == most)
                found.Add((first, number));
        }
        found.Sort((x, y) => x.First.CompareTo(y.First));
        if (!all || found.Count == 1)
            return found[0].Number;
        var column = new Value[found.Count];
        for (var i = 0; i < column.Length; i++)
            column[i] = found[i].Number;
        return ArrayValue.Column(column);
    }

    /// <summary>What FREQUENCY gathers of its data or its bins.</summary>
    struct Counted
    {
        public List<double> Numbers;
        public Value Failure;
        public bool Bins;
    }

    /// <summary>
    /// The numbers of FREQUENCY's data or bins: only numbers count, in ranges and arrays and written as arguments
    /// (measured: FREQUENCY("5",B1:B3) counts nothing). An error among the data is the result; among the bins it is
    /// passed over. Several rectangles and the cells of several sheets count as their cells do. Of an array of ranges
    /// (what OFFSET gives for several rows at once in a formula of today) each range counts among the data with its
    /// first cell, among the bins it is #VALUE! (measured: FREQUENCY(OFFSET(A1,{0;1},0,2,1),2) counts A1 and A2,
    /// FREQUENCY(A1:A8,OFFSET(B1,{0;4},0,4,1)) is #VALUE!).
    /// </summary>
    static bool FrequencyNumbers(Evaluator e, in Value value, bool bins, List<double> into, out Value failure)
    {
        var counted = new Counted { Numbers = into, Bins = bins };
        failure = default;
        switch (value.Kind)
        {
            case Kind.Number:
            case Kind.Text or Kind.Logical when e.Lotus:
                into.Add(Evaluator.Counted(value).Number);
                return true;
            case Kind.Error:
                failure = value;
                return false;
            case Kind.Missing:
            case Kind.Lambda:
                failure = Value.BadValue;
                return false;
            case Kind.Reference:
                e.Scan(value.Reference, ref counted, static (ref Counted c, in Value cell) =>
                {
                    if (cell.IsNumber)
                        c.Numbers.Add(cell.Number);
                    else if (cell.IsError && !c.Bins)
                    {
                        c.Failure = cell;
                        return false;
                    }
                    return true;
                });
                break;
            case Kind.Array:
                {
                    var array = value.Array;
                    for (long k = 0; k < array.Count; k++)
                    {
                        var item = array.At(k);
                        if (item.IsReference && bins)
                        {
                            counted.Failure = Value.BadValue;
                            break;
                        }
                        if (item.IsReference)
                        {
                            var cells = item.Reference;
                            item = cells.IsSimple ? e.Calc.Read(cells.Sheet, cells.Range.Row, cells.Range.Column) : e.One(item);
                        }
                        // By the rules of Lotus 1-2-3 the texts and logical values of the data count, those of the bins do not (measured).
                        if (!bins)
                            item = e.CountedItem(item);
                        if (item.IsNumber)
                            into.Add(item.Number);
                        else if (item.IsError && !bins)
                        {
                            counted.Failure = item;
                            break;
                        }
                    }
                    break;
                }
        }
        if (counted.Failure.Kind == Kind.Error)
        {
            failure = counted.Failure;
            return false;
        }
        return true;
    }

    /// <summary>
    /// FREQUENCY: how many of the data fall into each bin, a column one longer than the bins: a number counts for the
    /// lowest bin it is not above, and the last row counts those above every bin. The bins are taken in their order
    /// but counted as if sorted; of two equal bins the first takes the numbers and the second has none (measured:
    /// bins 10,2,10,2 give 3,3,0,0,4). Without a single bin there is one row of nothing and one of all.
    /// </summary>
    static Value Frequency(ref Args a)
    {
        var data = new List<double>();
        if (!FrequencyNumbers(a.E, a[0], bins: false, data, out var failure))
            return failure;
        var bins = new List<double>();
        if (!FrequencyNumbers(a.E, a[1], bins: true, bins, out failure))
            return failure;
        if (bins.Count == 0)
            return ArrayValue.Column([0.0, (double)data.Count]);
        var order = new int[bins.Count];
        for (var i = 0; i < order.Length; i++)
            order[i] = i;
        // A stable sort: equal bins keep their order.
        System.Array.Sort(order, (x, y) => bins[x] != bins[y] ? bins[x].CompareTo(bins[y]) : x.CompareTo(y));
        var sorted = new double[bins.Count];
        for (var i = 0; i < order.Length; i++)
            sorted[i] = bins[order[i]];
        var counts = new long[bins.Count + 1];
        foreach (var x in data)
        {
            // The first bin, in sorted order, that the number is not above.
            int low = 0, high = sorted.Length;
            while (low < high)
            {
                var middle = (low + high) >>> 1;
                if (x <= sorted[middle])
                    high = middle;
                else
                    low = middle + 1;
            }
            counts[low]++;
        }
        var column = new Value[bins.Count + 1];
        for (var i = 0; i < order.Length; i++)
            column[order[i]] = (double)counts[i];
        column[^1] = (double)counts[^1];
        return ArrayValue.Column(column);
    }

    /// <summary>
    /// PROB: the sum of the probabilities of the values between the lower and the upper limit, both included; without
    /// an upper limit of the values equal to the lower one. Pairs where the value or the probability is no number are
    /// passed over; the probabilities of the others must add up to one in fifteen digits (measured:
    /// 0.9999999999999996 does, 0.9999999999999994 does not), and may be below zero.
    /// </summary>
    static Value Probability(ref Args a)
    {
        if (a.E.IsNoItem(a[0]) || a[0].IsReference && a[0].Reference.Next != null)
            a.Fail(Value.BadValue, 0);
        if (a.E.IsNoItem(a[1]) || a[1].IsReference && a[1].Reference.Next != null)
            a.Fail(Value.BadValue, 1);
        if (a.Failed)
            return a.Failure;
        if (!a.E.ToArray(a[0], out var values, out var failure) || !a.E.ToArray(a[1], out var probabilities, out failure))
            return failure;
        if (values.Count != probabilities.Count)
            return Value.NA;
        var lower = a.Number(2);
        var upper = a.Has(3) ? a.Number(3) : lower;
        if (a.Failed)
            return a.Failure;
        double total = 0, inside = 0;
        // Without a number on one side it is #DIV/0!, with numbers that make no pair #NUM! (measured: PROB({1,"a"},{"b",1},1)).
        var blank = false;
        // The first error among the values comes before any among the probabilities (measured: PROB({1,#N/A},{#DIV/0!,0.5},1,2)
        // is #N/A).
        foreach (var items in (ReadOnlySpan<ArrayValue>)[values, probabilities])
        {
            var any = false;
            for (long k = 0; k < items.Count; k++)
            {
                if (items.At(k) is { IsError: true } wrong)
                    return wrong;
                any |= items.At(k).IsNumber || items.At(k).IsReference;
            }
            blank |= !any;
        }
        if (blank)
            return Value.DivisionByZero;
        for (long k = 0; k < values.Count; k++)
        {
            var (x, p) = (values.At(k), probabilities.At(k));
            // A range among the items (what OFFSET gives for several rows at once) is #NUM! on either side (measured:
            // PROB(OFFSET(B1,{0;4},0,4,1),{0.5;0.5},1) and PROB({1;5},OFFSET(B1,{0;4},0,4,1),1)).
            if (x.IsReference || p.IsReference)
                return Value.BadNumber;
            if (!x.IsNumber || !p.IsNumber)
                continue;
            total += p.Number;
            if (x.Number >= lower && x.Number <= upper)
                inside += p.Number;
        }
        if (Operators.Round15(total) != 1)
            return Value.BadNumber;
        return Value.Of(inside);
    }
}
