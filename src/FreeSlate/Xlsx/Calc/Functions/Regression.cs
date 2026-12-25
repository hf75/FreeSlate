using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// Two sets of numbers held against each other: correlation, lines and curves fitted, forecasts.
static partial class Functions
{
    static void RegisterRegression()
    {
        Set("COVAR", static (ref Args a) => Paired(ref a, 0, static p => p.Count > 0 ? Final(p.Products / p.Count) : Value.DivisionByZero));
        Set("COVARIANCE.P", static (ref Args a) => Paired(ref a, 0, static p => p.Count > 0 ? Final(p.Products / p.Count) : Value.DivisionByZero));
        Set("COVARIANCE.S", static (ref Args a) => Paired(ref a, 0, static p => p.Count > 1 ? Final(p.Products / (p.Count - 1)) : Value.DivisionByZero));
        Set("CORREL", static (ref Args a) => Paired(ref a, 0, Correlation));
        Set("PEARSON", static (ref Args a) => Paired(ref a, 0, Correlation));
        Set("RSQ", static (ref Args a) => Paired(ref a, 0, static p =>
        {
            // Not CORREL squared: the covariance and the deviations of a sample, the root of each deviation apart
            // (measured to the last digit: RSQ of {1,2,3,4} and {2,4,6,8} is 1.0000000000000004, CORREL's is 1).
            if (p.Count < 2)
                return Value.DivisionByZero;
            if (Overflows(p.FirstSquares) || Overflows(p.SecondSquares) || Overflows(p.Products))
                return Value.BadNumber;
            if (p.FirstSquares == 0 || p.SecondSquares == 0)
                return Value.DivisionByZero;
            var n = p.Count - 1.0;
            var r = p.Products / n / (Math.Sqrt(p.FirstSquares / n) * Math.Sqrt(p.SecondSquares / n));
            return Final(r * r);
        }));
        // The y deviations' squares may overflow where the line is wanted, the x deviations' not (measured:
        // SLOPE({1E200;2E200;3E200},{1;2;3}) is 1E+200, SLOPE({1E154;2E154;3E154},{1E154;3E154;2E154}) #NUM!).
        Set("SLOPE", static (ref Args a) => Paired(ref a, 0, static p =>
            Overflows(p.SecondSquares) ? Value.BadNumber : p.SecondSquares == 0 ? Value.DivisionByZero : Final(p.Products / p.SecondSquares)));
        Set("INTERCEPT", static (ref Args a) => Paired(ref a, 0, static p =>
            Overflows(p.SecondSquares) ? Value.BadNumber
            : p.SecondSquares == 0 ? Value.DivisionByZero : Final(p.FirstMean - p.Products / p.SecondSquares * p.SecondMean)));
        Set("STEYX", static (ref Args a) => Paired(ref a, 0, static p =>
        {
            if (p.Count < 3)
                return Value.DivisionByZero;
            if (Overflows(p.FirstSquares) || Overflows(p.SecondSquares))
                return Value.BadNumber;
            if (p.SecondSquares == 0)
                return Value.DivisionByZero;
            // What the line leaves of the y deviations: their squares less the products squared over the x deviations' squares.
            var left = p.FirstSquares - p.Products * p.Products / p.SecondSquares;
            return Final(Math.Sqrt(left / (p.Count - 2)));
        }));
        Set("FORECAST", Forecast);
        Set("FORECAST.LINEAR", Forecast);
        Set("LINEST", static (ref Args a) => Estimate(ref a, logarithmic: false));
        Set("LOGEST", static (ref Args a) => Estimate(ref a, logarithmic: true));
        Set("TREND", static (ref Args a) => Extend(ref a, logarithmic: false));
        Set("GROWTH", static (ref Args a) => Extend(ref a, logarithmic: true));
        foreach (var name in (ReadOnlySpan<string>)["LINEST", "LOGEST", "TREND", "GROWTH"])
            SetForm(name, FitArguments);
    }

    /// <summary>
    /// The arguments of LINEST, LOGEST, TREND, GROWTH and FREQUENCY brought into the form their classes ask for, with
    /// two differences Excel shows. A function giving a reference (OFFSET, INDIRECT, INDEX, CHOOSE, IF) where the
    /// ranges go is calculated as the formula's own value is, wherever the function stands: in a formula of the older
    /// kind its arguments are cut to one value, in an array formula each cell takes the value at its place, while
    /// anything else written there is calculated as arrays are (measured: Excel writes
    /// SUM(TREND(OFFSET(A1,@{0;4},0,4,1))), SUMPRODUCT(FREQUENCY(OFFSET(A1,@{0;4},0,4,1),5)) and
    /// SUMPRODUCT(TREND(IF(@B1:B8>0,A1:A8))), but SUM(TREND(A1:A8*1)) adds all eight values; as an array formula for
    /// E2:E3, SUM(TREND(OFFSET(A1,{0;4},0,4,1))) adds the fitted values of A1:A4 in E2 and of A5:A8 in E3). And in an
    /// array formula an array constant given for const or stats stays whole, the function then calculated for each of
    /// its values as in a formula of today, where the class would take the value at the cell's place (measured:
    /// LINEST(A1:A8,B1:B8,{0;1}) as an array formula for E2:F3 has the slope without a constant in E2 and F2 and the
    /// one with in E3 and F3).
    /// </summary>
    static Value FitArguments(Evaluator e, FunctionNode node, State state, bool single)
    {
        var function = (Function)node.Bound!;
        var written = node.Arguments;
        var rootSlot = e.IsRoot(node);
        var arguments = new Value[written.Length];
        for (var i = 0; i < written.Length; i++)
        {
            arguments[i] = e.Operand(written[i], FitClass(function.Class(i), written[i], e.Mode), state, rootSlot);
            // An empty value is no array, nor is one left empty to FREQUENCY (measured: LINEST(D1:D3,+Z99) is #VALUE!,
            // LINEST(D1:D3,Z99) #REF!).
            if (function.Class(i) == 'A' && (arguments[i].IsEmpty || arguments[i].IsMissing && function.Name == "FREQUENCY"))
                arguments[i] = Value.BadValue;
        }
        e.Here = state;
        return e.Invoke(function, arguments);
    }

    /// <summary>
    /// The class an argument of TREND, LINEST, LOGEST, GROWTH or FREQUENCY is taken in, as written: a function giving a
    /// reference in the class of a single value that keeps a range as it is, so its parts are calculated in the
    /// formula's own state (cut, at the cell's place, or as written in a formula of today); const and stats in an
    /// array formula as arrays.
    /// </summary>
    internal static char FitClass(char cls, Node written, FormulaKind mode) =>
        cls == 'A' && GivesReference(written) ? 'B' : cls == 'B' && mode == FormulaKind.Array ? 'A' : cls;

    /// <summary>Whether what is written is a function that gives a reference, OFFSET and its like, or a range operator.</summary>
    static bool GivesReference(Node node)
    {
        while (node is ParenNode paren)
            node = paren.Inner;
        return node switch
        {
            BinaryNode { Op: BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersect } => true,
            FunctionNode function => (function.Bound as Function ?? Find(function.Name)) is { } known
                                     && known.Is(FunctionFlags.Reference) && known.Is(FunctionFlags.Transparent),
            _ => false,
        };
    }

    /// <summary>A result of the pair functions: one too near zero to be a number is 0, one beyond the numbers #NUM!.</summary>
    static Value Final(double result) => Value.Of(Arithmetic.TooSmall(result) ? 0 : result);

    /// <summary>
    /// Whether a sum of the pair functions went beyond the numbers: Excel's answer is then #NUM!, though the formula
    /// would still come to a number (measured: CORREL({1E200;2E200;3E200},{1;2;3}) is #NUM!, not 0).
    /// </summary>
    static bool Overflows(double sum) => !double.IsFinite(sum);

    /// <summary>
    /// The sums the pair functions are made of, the way Excel forms them (measured to the last digit): the means as the
    /// plain sums over the count, then the squares and products of the deviations from them, added in order.
    /// </summary>
    readonly struct PairSums(int count, double firstMean, double secondMean, double firstSquares, double secondSquares, double products)
    {
        public readonly int Count = count;
        public readonly double FirstMean = firstMean, SecondMean = secondMean;
        public readonly double FirstSquares = firstSquares, SecondSquares = secondSquares, Products = products;
    }

    static Value Correlation(PairSums p)
    {
        if (Overflows(p.FirstSquares) || Overflows(p.SecondSquares) || Overflows(p.Products))
            return Value.BadNumber;
        if (p.FirstSquares == 0 || p.SecondSquares == 0)
            return Value.DivisionByZero;
        // The covariance over the product of the standard deviations, each of the whole set (measured to the last digit).
        double n = p.Count;
        return Final(p.Products / n / (Math.Sqrt(p.FirstSquares / n) * Math.Sqrt(p.SecondSquares / n)));
    }

    /// <summary>FORECAST and FORECAST.LINEAR: the line through the pairs at a point, its value there as the intercept plus the slope times the point.</summary>
    static Value Forecast(ref Args a)
    {
        // The point is read before the pairs: FORECAST("a",B1:B6,A1:A5) is #VALUE!, not the #N/A of the counts (measured).
        var x = a.Number(0);
        if (a.Failed)
            return a.Failure;
        return Paired(ref a, 1, p =>
        {
            if (Overflows(p.SecondSquares))
                return Value.BadNumber;
            if (p.SecondSquares == 0)
                return Value.DivisionByZero;
            var slope = p.Products / p.SecondSquares;
            var intercept = p.FirstMean - slope * p.SecondMean;
            return Value.Of(intercept + slope * x);
        });
    }

    /// <summary>
    /// What a pair function makes of the two arguments from <paramref name="first"/> on. The items go together by their
    /// place, counted row by row: the shapes may differ where the counts agree (measured: {1,2,3} goes with {1;2;3}),
    /// counts that differ are #N/A. A pair with a text, a logical value or an empty cell on either side counts for
    /// nothing; an error decides at its place, the first argument's before the second's.
    /// </summary>
    static Value Paired(ref Args a, int first, Func<PairSums, Value> result)
    {
        // An error given as an argument decides before anything else (measured: CORREL("a",1/0) and CORREL(E1:E6,1/0)
        // are #DIV/0!, though E3 is #N/A), and so does nothing given, an argument left out, an empty value or one empty
        // cell, which is #VALUE!: the one written first (CORREL(Z99,1/0) is #VALUE!, CORREL(1/0,Z99) #DIV/0!).
        for (var i = first; i < first + 2; i++)
        {
            if (a[i].IsError)
                return a[i];
            if (a.E.IsNoItem(a[i]))
                return Value.BadValue;
        }
        // Several ranges are no array (#VALUE!); the cells of several sheets are a wrong reference (#REF!).
        if (!a.E.ToArray(a[first], out var one, out var failure) || !a.E.ToArray(a[first + 1], out var two, out failure))
            return failure;
        if (one.Count != two.Count)
            return Value.NA;
        var firsts = new List<double>();
        var seconds = new List<double>();
        for (long i = 0; i < one.Count; i++)
        {
            var p = one.At(i);
            var q = two.At(i);
            if (p.IsError)
                return p;
            // A range among the items of the first array (what OFFSET gives for several rows at once) is #NUM!; among
            // those of the second it is no number (measured: CORREL(OFFSET(A1,{0;4},0,4,1),OFFSET(B1,{0;4},0,4,1)) and
            // SLOPE(OFFSET(A1,{0;4},0,4,1),B1:B2) are #NUM!, CORREL(A1:A2,OFFSET(B1,{0;4},0,4,1)) is #DIV/0!).
            if (p.IsReference)
                return Value.BadNumber;
            if (q.IsError)
                return q;
            if (p.IsNumber && q.IsNumber)
            {
                firsts.Add(p.Number);
                seconds.Add(q.Number);
            }
        }
        var n = firsts.Count;
        if (n == 0)
            return Value.DivisionByZero;
        double sumFirst = 0, sumSecond = 0;
        for (var i = 0; i < n; i++)
        {
            sumFirst += firsts[i];
            sumSecond += seconds[i];
        }
        double firstMean = sumFirst / n, secondMean = sumSecond / n;
        double firstSquares = 0, secondSquares = 0, products = 0;
        for (var i = 0; i < n; i++)
        {
            var d1 = firsts[i] - firstMean;
            var d2 = seconds[i] - secondMean;
            firstSquares += d1 * d1;
            secondSquares += d2 * d2;
            products += d1 * d2;
        }
        return result(new PairSums(n, firstMean, secondMean, firstSquares, secondSquares, products));
    }

    /// <summary>
    /// The values LINEST, LOGEST, TREND and GROWTH fit: y, and the x variables as one array of as many values each.
    /// <see cref="ByRows"/> says that the variables are the rows of known_x (known_y is a row).
    /// </summary>
    sealed class Observed(double[] y, double[][] x, bool byRows, ArrayValue? knownX, int rows, int columns)
    {
        public readonly double[] Y = y;
        public readonly double[][] X = x;
        public readonly bool ByRows = byRows;

        /// <summary>known_x as given, which TREND and GROWTH take for the new values where these are left out.</summary>
        public readonly ArrayValue? KnownX = knownX;

        /// <summary>The shape of known_y.</summary>
        public readonly int Rows = rows, Columns = columns;
    }

    /// <summary>
    /// An argument of numbers only, as LINEST takes one: an error given is that error, one left out #VALUE!, several
    /// ranges or sheets a wrong reference, and a text, a logical value, an empty cell or an error among the values
    /// #VALUE! (measured: LINEST(A1:A8,B1:B8) with an error or a text in either is #VALUE!, LINEST(TRUE) too).
    /// </summary>
    static bool NumbersOnly(Evaluator e, in Value value, out ArrayValue array, out Value failure) =>
        Arranged(e, value, out array, out failure) && Numeric(array, out failure);

    /// <summary>The array an argument of <see cref="NumbersOnly"/> stands for, its values not yet looked at.</summary>
    static bool Arranged(Evaluator e, in Value value, out ArrayValue array, out Value failure)
    {
        array = null!;
        failure = default;
        if (value.IsError)
        {
            failure = value;
            return false;
        }
        if (value.IsMissing)
        {
            failure = Value.BadValue;
            return false;
        }
        if (value.IsReference && !value.Reference.IsSimple)
        {
            failure = Value.BadReference;
            return false;
        }
        return e.ToArray(value, out array, out failure);
    }

    /// <summary>Whether all the values are numbers; a text, a logical value, an empty cell or an error is #VALUE!.</summary>
    static bool Numeric(ArrayValue array, out Value failure)
    {
        failure = default;
        for (long i = 0; i < array.Count; i++)
        {
            if (!array.At(i).IsNumber)
            {
                failure = Value.BadValue;
                return false;
            }
        }
        return true;
    }

    /// <summary>
    /// known_y and known_x as LINEST lays them out (measured): x left out is 1, 2, 3 … in y's shape; x of y's shape
    /// is one variable, the values going together by their place (so a y of several rows and columns needs an x of the
    /// same); with a column of y, each column of x is a variable, with a row of y each row; anything else is #REF!,
    /// which goes before what the values are (measured: LINEST(A1:A8,B1:B9) with B9 empty is #REF!).
    /// </summary>
    static bool Observe(ref Args a, out Observed data, out Value failure)
    {
        data = null!;
        if (!Arranged(a.E, a[0], out var known, out failure))
            return false;
        ArrayValue? given = null;
        if (a.Has(1))
        {
            if (!Arranged(a.E, a[1], out var x, out failure))
                return false;
            given = x;
        }
        int rows = known.Rows, columns = known.Columns;
        if (given != null && !(given.Rows == rows && given.Columns == columns) && !(columns == 1 && given.Rows == rows) && !(rows == 1 && given.Columns == columns))
        {
            failure = Value.BadReference;
            return false;
        }
        if (!Numeric(known, out failure) || (given != null && !Numeric(given, out failure)))
            return false;
        var n = rows * columns;
        var y = new double[n];
        for (var i = 0; i < n; i++)
            y[i] = known.At(i).Number;
        if (given == null)
        {
            var counted = new double[n];
            for (var i = 0; i < n; i++)
                counted[i] = i + 1;
            data = new Observed(y, [counted], false, null, rows, columns);
            return true;
        }
        if (given.Rows == rows && given.Columns == columns)
        {
            var single = new double[n];
            for (var i = 0; i < n; i++)
                single[i] = given.At(i).Number;
            data = new Observed(y, [single], false, given, rows, columns);
            return true;
        }
        if (columns == 1 && given.Rows == rows)
        {
            var variables = new double[given.Columns][];
            for (var j = 0; j < variables.Length; j++)
            {
                variables[j] = new double[n];
                for (var i = 0; i < n; i++)
                    variables[j][i] = given[i, j].Number;
            }
            data = new Observed(y, variables, false, given, rows, columns);
            return true;
        }
        if (rows == 1 && given.Columns == columns)
        {
            var variables = new double[given.Rows][];
            for (var j = 0; j < variables.Length; j++)
            {
                variables[j] = new double[n];
                for (var i = 0; i < n; i++)
                    variables[j][i] = given[j, i].Number;
            }
            data = new Observed(y, variables, true, given, rows, columns);
            return true;
        }
        failure = Value.BadReference;
        return false;
    }

    /// <summary>
    /// What LINEST and LOGEST make of const and stats: left out between commas the default, a number or a logical value
    /// as it is, an empty cell FALSE (measured: LINEST(A1:A8,B1:B8,Z99) fits without a constant), and a text #VALUE!,
    /// "TRUE" too. A range is one of its cells: in a formula of the older kind the cell in the formula's row or column,
    /// #VALUE! where there is none, otherwise its first cell; an error value in the cell is #VALUE! (measured:
    /// LINEST(A1:A8,B1:B8,C1:C8) in E1 to E9 as a formula of the older kind, in E2 as an array formula and one of today).
    /// </summary>
    static bool Switch(Evaluator e, Value value, bool otherwise, out bool on, out Value failure)
    {
        on = otherwise;
        failure = default;
        if (value.IsReference)
        {
            if (e.Mode == FormulaKind.Plain)
                value = e.Intersect(value.Reference);
            else
            {
                if (!e.ToArray(value, out var cells, out failure))
                    return false;
                value = cells.First;
            }
            if (value.IsError)
            {
                failure = Value.BadValue;
                return false;
            }
        }
        if (value.IsArray)
            value = value.Array.First;
        switch (value.Kind)
        {
            case Kind.Missing:
                return true;
            case Kind.Empty:
                on = false;
                return true;
            case Kind.Number:
            case Kind.Logical:
                on = value.Number != 0;
                return true;
            case Kind.Error:
                failure = value;
                return false;
            default:
                failure = Value.BadValue;
                return false;
        }
    }

    /// <summary>LINEST and LOGEST: the coefficients, and with stats the table of statistics under them.</summary>
    static Value Estimate(ref Args a, bool logarithmic)
    {
        if (!Observe(ref a, out var data, out var failure))
            return failure;
        if (logarithmic && !Logarithms(data.Y, out failure))
            return failure;
        var constant = a.Count > 2 ? a[2] : Value.Missing;
        var statistics = a.Count > 3 ? a[3] : Value.Missing;
        var state = (data, logarithmic);
        // An array for const or stats is worked on item by item, each item the first value of its table (measured:
        // LINEST(A1:A8,B1:B8,{0,1}) is the slope without a constant beside the one with).
        if (constant.IsArray || statistics.IsArray)
        {
            return a.E.Broadcast([constant, statistics], ref state,
                static (Evaluator e, ref (Observed Data, bool Logarithmic) s, ReadOnlySpan<Value> items) => Estimated(e, s.Data, s.Logarithmic, items[0], items[1]));
        }
        return Estimated(a.E, data, logarithmic, constant, statistics);
    }

    /// <summary>The logarithms of y for LOGEST and GROWTH; a y of zero or below is #NUM!.</summary>
    static bool Logarithms(double[] y, out Value failure)
    {
        failure = default;
        for (var i = 0; i < y.Length; i++)
        {
            if (y[i] <= 0)
            {
                failure = Value.BadNumber;
                return false;
            }
            y[i] = Math.Log(y[i]);
        }
        return true;
    }

    static Value Estimated(Evaluator e, Observed data, bool logarithmic, in Value constantGiven, in Value statisticsGiven)
    {
        if (!Switch(e, constantGiven, true, out var constant, out var failure) || !Switch(e, statisticsGiven, false, out var statistics, out failure))
            return failure;
        var fit = LeastSquares.Fit(data.Y, data.X, constant, statistics);
        var k = data.X.Length;
        var table = new ArrayValue(statistics ? 5 : 1, k + 1);
        // The variables from the last to the first, then the constant (LOGEST: the bases, e to the coefficients).
        for (var j = 0; j < k; j++)
            table[0, k - 1 - j] = Value.Of(logarithmic ? Math.Exp(fit.Slopes[j]) : fit.Slopes[j]);
        table[0, k] = Value.Of(logarithmic ? Math.Exp(fit.Intercept) : fit.Intercept);
        if (!statistics)
            return Value.Of(table);
        for (var j = 0; j < k; j++)
            table[1, k - 1 - j] = Value.Of(fit.SlopeErrors[j]);
        table[1, k] = constant ? Value.Of(fit.InterceptError) : Value.NA;
        for (var r = 2; r < 5; r++)
        {
            for (var c = 2; c <= k; c++)
                table[r, c] = Value.NA;
        }
        table[2, 0] = Value.Of(fit.Determination);
        table[2, 1] = Value.Of(fit.ErrorY);
        table[3, 0] = double.IsNaN(fit.F) ? Value.BadNumber : Value.Of(fit.F);
        table[3, 1] = Value.Of(fit.Freedom);
        table[4, 0] = Value.Of(fit.Regression);
        table[4, 1] = Value.Of(fit.Residual);
        return Value.Of(table);
    }

    /// <summary>
    /// TREND and GROWTH: the fitted line or curve at new x values. With one variable new_x may have any shape and the
    /// result has it; with several, new_x has as many columns as there are variables in columns (as many rows for
    /// variables in rows), one value for each of its rows (columns); anything else is #REF! (measured).
    /// </summary>
    static Value Extend(ref Args a, bool logarithmic)
    {
        if (!Observe(ref a, out var data, out var failure))
            return failure;
        ArrayValue points;
        if (a.Has(2))
        {
            if (!NumbersOnly(a.E, a[2], out points, out failure))
                return failure;
        }
        else if (data.KnownX != null)
            points = data.KnownX;
        else
        {
            points = new ArrayValue(data.Rows, data.Columns);
            for (var i = 0; i < data.Y.Length; i++)
                points[i / data.Columns, i % data.Columns] = Value.Of(i + 1);
        }
        var k = data.X.Length;
        if (k > 1 && (data.ByRows ? points.Rows : points.Columns) != k)
            return Value.BadReference;
        if (logarithmic && !Logarithms(data.Y, out failure))
            return failure;
        var constant = a.Count > 3 ? a[3] : Value.Missing;
        var state = (data, points, logarithmic);
        if (constant.IsArray)
        {
            return a.E.Broadcast([constant], ref state,
                static (Evaluator e, ref (Observed Data, ArrayValue Points, bool Logarithmic) s, ReadOnlySpan<Value> items) => Projected(e, s.Data, s.Points, s.Logarithmic, items[0]));
        }
        return Projected(a.E, data, points, logarithmic, constant);
    }

    static Value Projected(Evaluator e, Observed data, ArrayValue points, bool logarithmic, in Value constantGiven)
    {
        if (!Switch(e, constantGiven, true, out var constant, out var failure))
            return failure;
        var fit = LeastSquares.Fit(data.Y, data.X, constant, false);
        var k = data.X.Length;
        int rows = points.Rows, columns = points.Columns;
        if (k > 1)
            (rows, columns) = data.ByRows ? (1, points.Columns) : (points.Rows, 1);
        var result = new ArrayValue(rows, columns);
        var x = new double[k];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                if (k == 1)
                    x[0] = points[r, c].Number;
                else
                {
                    for (var j = 0; j < k; j++)
                        x[j] = data.ByRows ? points[j, c].Number : points[r, j].Number;
                }
                result[r, c] = Value.Of(logarithmic ? Grown(fit, x) : Trended(fit, x));
            }
        }
        return rows == 1 && columns == 1 ? result[0, 0] : Value.Of(result);
    }

    /// <summary>TREND's value: the constant plus the sum of each coefficient times its x, added in turn (measured to the last digit).</summary>
    static double Trended(LeastSquares fit, double[] x)
    {
        var sum = 0.0;
        for (var j = 0; j < x.Length; j++)
            sum += fit.Slopes[j] * x[j];
        return fit.Intercept + sum;
    }

    /// <summary>GROWTH's value: e to the constant times the product of e to each coefficient times its x (measured to the last digit).</summary>
    static double Grown(LeastSquares fit, double[] x)
    {
        var product = 1.0;
        for (var j = 0; j < x.Length; j++)
            product *= Math.Exp(fit.Slopes[j] * x[j]);
        return Math.Exp(fit.Intercept) * product;
    }
}
