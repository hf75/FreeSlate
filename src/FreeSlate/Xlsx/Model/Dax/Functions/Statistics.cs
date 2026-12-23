using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.Model.Dax;

// Statistics: spread, middle and shares of many numbers, distributions (measured, tests/corpus/xlsx/questions/dax/20 and 25).
static partial class DaxFunctions
{
    static void AddStatistics(Dictionary<string, DaxFunction> all)
    {
        Spread("STDEV", "S", true, true);
        Spread("STDEV", "P", false, true);
        Spread("VAR", "S", true, false);
        Spread("VAR", "P", false, false);
        void Spread(string name, string of, bool sample, bool root)
        {
            var aggregation = new SpreadAggregation(name, sample, root);
            all.Special($"{name}.{of}", "a column", (b, call) => new AggregateNode(aggregation, b.Column(call.Arguments[0], $"{name}.{of}")));
            all.Special($"{name}X.{of}", "a table, a expression", (b, call) => Iterate(b, call, aggregation));
        }

        // The middle: a column's blanks do not count, but where a formula gives the numbers they are zeros (measured).
        all.Special("MEDIAN", "a column", (b, call) => new AggregateNode(new ShareAggregation("MEDIAN", 0.5, false, false), b.Column(call.Arguments[0], "MEDIAN")));
        all.Special("MEDIANX", "a table, a expression", (b, call) => Iterate(b, call, new ShareAggregation("MEDIANX", 0.5, false, true)));
        Shares("INC", false);
        Shares("EXC", true);
        void Shares(string of, bool inside)
        {
            var (name, over) = ("PERCENTILE." + of, "PERCENTILEX." + of);
            all.Special(name, "a column, d k", (b, call) =>
            {
                var column = b.Column(call.Arguments[0], name);
                return new ShareNode(k => new AggregateNode(new ShareAggregation(name, k, inside, false), column), b.Scalar(call.Arguments[1]!, DaxType.Decimal));
            });
            all.Special(over, "a table, a expression, d k", (b, call) =>
            {
                var table = b.Each(call.Arguments[0]!);
                var value = b.Over(table, out var place, () => b.Scalar(call.Arguments[1]!));
                return new ShareNode(k => new IterateNode(new ShareAggregation(over, k, inside, true), table, place, value), b.Scalar(call.Arguments[2]!, DaxType.Decimal));
            });
        }

        var mean = new GeometricAggregation();
        all.Special("GEOMEAN", "a column", (b, call) => new AggregateNode(mean, b.Column(call.Arguments[0], "GEOMEAN")));
        all.Special("GEOMEANX", "a table, a expression", (b, call) => Iterate(b, call, mean));

        all.Special("RANK.EQ", "a value, a column, [a order]", (b, call) =>
        {
            var column = b.Column(call.Arguments[1], "RANK.EQ");
            var value = b.Scalar(call.Arguments[0]!);
            if (!Comparison.Fits(value.Type, column.Type))
                throw Binder.Wrong($"A {value.Type.Called()} has no place among values of the type {column.Type.Called()}.", call.Arguments[0]!);
            return new RankEqualNode(value, column, call.Arguments.Length < 3 || !Ascending(b, call.Arguments[2]!));
        });

        // Degrees of freedom and counts are rounded, not cut off (measured: CHISQ.DIST(2,10.7,TRUE) is that of 11).
        Sheet("BETA.DIST", "d x, d alpha, d beta, b cumulative, [d lowest], [d highest]");
        Sheet("BETA.INV", "d probability, d alpha, d beta, [d lowest], [d highest]");
        Sheet("CHISQ.DIST", "d x, i deg_freedom, b cumulative");
        Sheet("CHISQ.DIST.RT", "d x, i deg_freedom");
        Sheet("CHISQ.INV", "d probability, i deg_freedom");
        Sheet("CHISQ.INV.RT", "d probability, i deg_freedom");
        Sheet("CONFIDENCE.NORM", "d alpha, d standard_dev, i size");
        Sheet("CONFIDENCE.T", "d alpha, d standard_dev, i size");
        Sheet("EXPON.DIST", "d x, d lambda, b cumulative");
        Sheet("POISSON.DIST", "i x, d mean, b cumulative");

        // Written from the documentation of newer engines.
        Sheet("NORM.DIST", "d x, d mean, d standard_dev, b cumulative", true);
        Sheet("NORM.INV", "d probability, d mean, d standard_dev", true);
        Sheet("NORM.S.DIST", "d z, b cumulative", true);
        Sheet("NORM.S.INV", "d probability", true);
        Sheet("T.DIST", "d x, i deg_freedom, b cumulative", true);
        Sheet("T.DIST.2T", "d x, i deg_freedom", true);
        Sheet("T.DIST.RT", "d x, i deg_freedom", true);
        Sheet("T.INV", "d probability, i deg_freedom", true);
        Sheet("T.INV.2T", "d probability, i deg_freedom", true);
        void Sheet(string name, string arguments, bool newer = false) => OfSheet(all, name, arguments, newer);

        all.Table("LINEST", "a columnY, a columnX, ...", (b, call) =>
        {
            var (count, constant) = Lines(b, call, 0);
            var columns = new ColumnStore[count];
            for (var i = 0; i < count; i++)
                columns[i] = b.Column(call.Arguments[i], "LINEST");
            if (columns.Any(c => c.Table != columns[0].Table))
                throw new DaxException(DaxError.Meaning, "The columns of LINEST are of one table.");
            var table = new ModelTableNode(columns[0].Table);
            b.Over(table.Schema, out var place, () => 0);
            return new LineNode(table, place, Array.ConvertAll(columns, c => (ScalarNode)new ColumnNode(place, table.Schema.Find(c), ColumnInfo.Of(c))), constant);
        }, true);
        all.Table("LINESTX", "a table, a expressionY, a expressionX, ...", (b, call) =>
        {
            var (count, constant) = Lines(b, call, 1);
            var table = b.Each(call.Arguments[0]!);
            var values = b.Over(table, out var place, () => Enumerable.Range(1, count).Select(i => b.Scalar(call.Arguments[i]!)).ToArray());
            return new LineNode(table, place, values, constant);
        }, true);
        all.Table("SAMPLECARTESIANPOINTSBYCOVER", "i size, a table, a x_axis, a y_axis, [d radius], [d max_min_ratio], [d max_blank_ratio]", (_, _) =>
            throw new DaxException(DaxError.Missing, "SAMPLECARTESIANPOINTSBYCOVER chooses points for a visual by rules that are not documented."), true);
    }

    /// <summary>How many formulas for numbers LINEST and LINESTX have, and whether the line may cross the axis anywhere.</summary>
    static (int Count, bool Constant) Lines(Binder b, CallSyntax call, int from)
    {
        var count = call.Arguments.Length - from;
        if (call.Arguments[^1] is { } last && Literal(last) is { } constant)
            return count > 2 ? (count - 1, constant) : throw new DaxException(DaxError.Meaning, $"{call.Name} needs numbers for x.");
        return (count, true);

        static bool? Literal(Syntax syntax) => syntax switch
        {
            ConstantSyntax { Value.Kind: ModelValue.LogicalKind } constant => constant.Value.Logical,
            CallSyntax { Arguments.Length: 0 } word when word.Name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) => true,
            CallSyntax { Arguments.Length: 0 } word when word.Name.Equals("FALSE", StringComparison.OrdinalIgnoreCase) => false,
            _ => null,
        };
    }

    /// <summary>A function that worksheets have too and that gives the same there.</summary>
    static void OfSheet(Dictionary<string, DaxFunction> all, string name, string arguments, bool newer, DaxType type = DaxType.Decimal) =>
        all.Plain(name, arguments, type, (a, run) =>
        {
            Span<double> numbers = stackalloc double[a.Length];
            for (var i = 0; i < numbers.Length; i++)
                numbers[i] = a[i].Kind == ModelValue.DateKind ? Day(a[i].Number) : a[i].Number;
            var result = run.Sheet(name, numbers);
            return type switch { DaxType.Date => ModelValue.OfDate(result), DaxType.Whole => Conversion.Whole(result), _ => ModelValue.Of(result) };
        }, newer);

    /// <summary>A day as worksheets count it; they know none before 1900, and count one too many up to its February.</summary>
    static double Day(double day) => day >= 61 ? Math.Floor(day) : throw new DaxException(DaxError.Value, "The function needs days from March 1900 on.");
}

/// <summary>
/// Variances and standard deviations: with the sum s and the sum of squares q of n numbers q / n - (s / n)² for all there are, and
/// (q - s² / n) / (n - 1) for a sample (measured: that and no other order of the steps gives Excel's last digits).
/// </summary>
sealed class SpreadAggregation(string name, bool sample, bool root) : Aggregation
{
    // A standard deviation of money is money, a variance is a square of it and is not.
    public override DaxType Type(DaxType values) => values switch
    {
        DaxType.Text or DaxType.Logical or DaxType.Binary => throw Unfit(name, values),
        DaxType.Currency or DaxType.Variant when root => values,
        _ => DaxType.Decimal,
    };

    public override void Make(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        var sums = new (double Sum, double Squares, long Count)[results.Length];
        for (var i = 0; i < values.Length; i++)
        {
            var group = groups.IsEmpty ? 0 : groups[i];
            if (group < 0 || values[i].Kind is 0 or ModelValue.TextKind or ModelValue.LogicalKind)
                continue;
            var number = values[i].Number;
            ref var sum = ref sums[group];
            sum = (sum.Sum + number, sum.Squares + number * number, sum.Count + 1);
        }
        for (var group = 0; group < results.Length; group++)
        {
            var (sum, squares, count) = sums[group];
            if (count == 0)
                continue;
            var variance = sample ? (squares - sum * sum / count) / (count - 1) : squares / count - sum / count * (sum / count);
            var result = root ? Math.Sqrt(variance) : variance;
            results[group] = type == DaxType.Currency ? Conversion.Money(result) : ModelValue.Of(result);
        }
    }
}

/// <summary>GEOMEAN: from the mean of the logarithms of the numbers without their signs, and the sign their product has (measured: of 1, -2 and 4 it is -2).</summary>
sealed class GeometricAggregation : Aggregation
{
    public override DaxType Type(DaxType values) => values switch
    {
        DaxType.Whole or DaxType.Decimal or DaxType.Blank or DaxType.Variant => DaxType.Decimal,
        DaxType.Currency => values,
        _ => throw Unfit("GEOMEAN", values),
    };

    public override void Make(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        var sums = new (double Sum, bool Negative, long Count)[results.Length];
        for (var i = 0; i < values.Length; i++)
        {
            var group = groups.IsEmpty ? 0 : groups[i];
            if (group < 0 || values[i].Kind is 0 or ModelValue.TextKind or ModelValue.LogicalKind)
                continue;
            var number = values[i].Number;
            ref var sum = ref sums[group];
            sum = (sum.Sum + Math.Log(Math.Abs(number)), sum.Negative ^ number < 0, sum.Count + 1);
        }
        for (var group = 0; group < results.Length; group++)
        {
            var (sum, negative, count) = sums[group];
            if (count == 0)
                continue;
            var result = Math.Exp(sum / count);
            if (negative)
                result = count % 2 == 0 && result != 0 ? double.NaN : -result;
            results[group] = type == DaxType.Currency ? Conversion.Money(result) : ModelValue.Of(result);
        }
    }
}

/// <summary>
/// The number below which a share of others lies: MEDIAN, PERCENTILE. Between two of them it is in proportion. Of whole numbers one that is met
/// exactly stays whole, one in between is a decimal number (measured), so the type is only known with the value.
/// </summary>
/// <param name="inside">Whether the share runs from before the first to behind the last, and those outside have no number: PERCENTILE.EXC.</param>
/// <param name="blanks">Whether blanks count as zeros.</param>
sealed class ShareAggregation(string name, double share, bool inside, bool blanks) : Aggregation
{
    public override DaxType Type(DaxType values) => values switch
    {
        DaxType.Whole or DaxType.Blank or DaxType.Variant => DaxType.Variant,
        DaxType.Decimal or DaxType.Currency => values,
        _ => throw Unfit(name, values),
    };

    public override void Make(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        if (!(share is >= 0 and <= 1) || inside && share is 0 or 1)
            throw Beyond();
        var counts = new int[results.Length];
        var filled = new bool[results.Length];
        for (var i = 0; i < values.Length; i++)
        {
            var group = groups.IsEmpty ? 0 : groups[i];
            if (group < 0 || !Counts(values[i]))
                continue;
            counts[group]++;
            filled[group] |= !values[i].IsBlank;
        }
        var lists = new ModelValue[results.Length][];
        for (var group = 0; group < lists.Length; group++)
            lists[group] = new ModelValue[counts[group]];
        for (var i = 0; i < values.Length; i++)
        {
            var group = groups.IsEmpty ? 0 : groups[i];
            if (group < 0 || !Counts(values[i]))
                continue;
            lists[group][^counts[group]--] = values[i];
        }
        for (var group = 0; group < results.Length; group++)
        {
            // Of nothing but blanks it is one.
            if (filled[group])
                results[group] = Of(lists[group], type);
        }
    }

    bool Counts(in ModelValue value) => value.IsBlank ? blanks : value.Kind is not (ModelValue.TextKind or ModelValue.LogicalKind or ModelValue.BinaryKind);

    ModelValue Of(ModelValue[] list, DaxType type)
    {
        // Blanks stand among the zeros, in the order in which they came: of {0, BLANK(), BLANK(), 1} the middle is a blank, of {BLANK(), 0, 0, 1} the
        // whole number zero (measured).
        var order = new (double Number, int At)[list.Length];
        for (var i = 0; i < order.Length; i++)
            order[i] = (list[i].Number, i);
        Array.Sort(order, static (a, b) => a.Number.CompareTo(b.Number) is var way and not 0 ? way : a.At.CompareTo(b.At));
        list = Array.ConvertAll(order, o => list[o.At]);
        var at = inside ? share * (list.Length + 1) - 1 : share * (list.Length - 1);
        if (at < 0 || at > list.Length - 1)
            throw Beyond();
        var low = (int)Math.Floor(at);
        var part = at - low;
        // What lies between two that are the same is that one, a whole number or a blank too, but between a blank and zero it is a decimal (measured).
        if (part == 0 || low + 1 >= list.Length || list[low].Number == list[low + 1].Number && list[low].Kind == list[low + 1].Kind)
            return list[low];
        var result = list[low].Number + part * (list[low + 1].Number - list[low].Number);
        return type == DaxType.Currency ? Conversion.Money(result) : ModelValue.Of(result);
    }

    // Not an error that IFERROR would catch (measured).
    DaxException Beyond() => new(DaxError.Meaning, $"{name} has no number for a share of {share.ToString(System.Globalization.CultureInfo.InvariantCulture)}.");
}

/// <summary>An aggregation made for the share that is wanted, when it is known.</summary>
sealed class ShareNode : ScalarNode
{
    readonly Func<double, ScalarNode> make;
    readonly ScalarNode share;
    Made? last;

    /// <summary>The aggregation for a share.</summary>
    sealed record Made(double Share, ScalarNode Node);

    public ShareNode(Func<double, ScalarNode> make, ScalarNode share) : base(make(0.5).Type)
    {
        (this.make, this.share) = (make, Uses(share));
        Uses(make(0.5));
    }

    ScalarNode For(in ModelValue value)
    {
        var number = value.Number;
        if (last is { } known && known.Share == number)
            return known.Node;
        var node = make(number);
        (node.Start, node.End) = (Start, End);
        last = new Made(number, node);
        return node;
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters) => For(share.Evaluate(frame, filters)).Evaluate(frame, filters);

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || block.Varies(share))
            base.Fill(block, values);
        else
            For(share.Evaluate(block.Frame, block.Filters)).Fill(block, values);
    }
}

/// <summary>RANK.EQ: the place of a value among those left to see in a column; one that is not there has none, nor has a blank (measured).</summary>
sealed class RankEqualNode : ScalarNode
{
    readonly ScalarNode value;
    readonly ColumnStore column;
    readonly bool descending;

    public RankEqualNode(ScalarNode value, ColumnStore column, bool descending) : base(DaxType.Whole)
    {
        (this.value, this.column, this.descending) = (Uses(value), column, descending);
        Reads |= Bit(column.Table.Index);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var wanted = value.Evaluate(frame, filters);
        if (wanted.IsBlank)
            return default;
        var rows = filters.Visible(column.Table);
        var (before, there) = (0L, false);
        for (var i = 0; i < rows.Count; i++)
        {
            var other = column.Value(rows[i]);
            if (other.IsBlank)
                continue;
            var order = frame.Run.Collation.Compare(other, wanted);
            there |= order == 0;
            if (descending ? order > 0 : order < 0)
                before++;
        }
        return there ? ModelValue.Of(before + 1) : default;
    }
}

/// <summary>LINEST and LINESTX: the line that lies nearest to some points, and how near it is, as one row.</summary>
sealed class LineNode : TableNode
{
    readonly TableNode table;
    readonly int place;
    readonly ScalarNode[] values;
    readonly bool constant;

    public LineNode(TableNode table, int place, ScalarNode[] values, bool constant) : base(Columns(values.Length - 1))
    {
        (this.table, this.place, this.values, this.constant) = (Uses(table), place, values, constant);
        foreach (var value in values)
        {
            if (!value.Type.IsNumber() && value.Type is not (DaxType.Blank or DaxType.Variant))
                throw new DaxException(DaxError.Meaning, $"A line goes through numbers, not values of the type {value.Type.Called()}.");
            Uses(value);
        }
        this.WithoutRow(place, table);
    }

    static Schema Columns(int count)
    {
        var names = new List<string>();
        for (var i = 1; i <= count; i++)
            names.Add("Slope" + i);
        names.Add("Intercept");
        for (var i = 1; i <= count; i++)
            names.Add("StandardErrorSlope" + i);
        names.AddRange(["StandardErrorIntercept", "CoefficientOfDetermination", "StandardError", "FStatistic", "DegreesOfFreedom", "RegressionSumOfSquares", "ResidualSumOfSquares"]);
        return new Schema([.. names.Select(n => new ColumnInfo(null, n, n == "DegreesOfFreedom" ? DaxType.Whole : DaxType.Decimal))]);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        var block = RowBlock.Over(frame, filters, place, rows);
        var columns = Array.ConvertAll(values, v => v.Values(block));
        // Rows with a blank are left out.
        var whole = Enumerable.Range(0, rows.Count).Where(row => columns.All(c => !c[row].IsBlank)).ToArray();
        var count = columns.Length - 1;
        var (y, x) = (new Value[whole.Length], new Value[whole.Length * count]);
        for (var i = 0; i < whole.Length; i++)
        {
            y[i] = Value.Of(columns[0][whole[i]].Number);
            for (var k = 0; k < count; k++)
                x[i * count + k] = Value.Of(columns[k + 1][whole[i]].Number);
        }
        if (whole.Length == 0)
            throw Placed(new DaxException(DaxError.Value, "There is no line without points."));
        Value result;
        try
        {
            result = frame.Run.Sheet("LINEST", [Value.Of(ArrayValue.Column(y)), Value.Of(new ArrayValue(whole.Length, count, x)), Value.Of(constant), Value.Of(true)]);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
        var lines = result.Array;
        // Worksheets give the slope of the last x first.
        var made = new List<ModelValue>();
        for (var row = 0; row < 2; row++)
        {
            for (var k = count - 1; k >= 0; k--)
                made.Add(Of(lines, row, k));
            made.Add(Of(lines, row, count));
        }
        made.AddRange([Of(lines, 2, 0), Of(lines, 2, 1), Of(lines, 3, 0), Of(lines, 3, 1, true), Of(lines, 4, 0), Of(lines, 4, 1)]);
        return new TableValue(1, [.. made.Select(v => new ValueVector([v]))], []);

        static ModelValue Of(ArrayValue lines, int row, int column, bool whole = false)
        {
            var value = lines[row, column];
            return value.Kind != Kind.Number ? default : whole ? ModelValue.Of((long)value.Number) : ModelValue.Of(value.Number);
        }
    }
}
