namespace FreeSlate.Xlsx.Model.Dax;

// Aggregations of a column, and of what a formula gives for each row of a table.
static partial class DaxFunctions
{
    static void AddAggregations(Dictionary<string, DaxFunction> all)
    {
        Both("SUM", new SumAggregation(false));
        Both("AVERAGE", new SumAggregation(true));
        Column("PRODUCT", new ProductAggregation(true));
        all.Special("PRODUCTX", "a table, a expression", (b, call) => Iterate(b, call, (table, value) => new ProductAggregation(table.Schema.Parts.Length > 0 && value.Type != DaxType.Variant)));
        Column("MINA", new ExtremeAggregation(false, true));
        Column("MAXA", new ExtremeAggregation(true, true));
        Column("AVERAGEA", new AverageAAggregation());
        Extreme("MIN", false);
        Extreme("MAX", true);
        Column("COUNT", new CountAggregation(Counted.Numbers));
        all.Special("COUNTX", "a table, a expression", (b, call) => Iterate(b, call, (_, value) => new CountAggregation(Counted.Numbers, value.Type == DaxType.Variant)));
        Column("COUNTA", new CountAggregation(Counted.Values));
        Over("COUNTAX", new CountAggregation(Counted.Values));
        Column("COUNTBLANK", new CountAggregation(Counted.Blanks));
        Column("DISTINCTCOUNT", new CountAggregation(Counted.Different));
        Column("DISTINCTCOUNTNOBLANK", new CountAggregation(Counted.DifferentValues), true);
        Column("APPROXIMATEDISTINCTCOUNT", new CountAggregation(Counted.Different), true);
        all.Special("COUNTROWS", "[a table]", (b, call) =>
        {
            if (call.Arguments.Length > 0)
                return new CountRowsNode(b.Table(call.Arguments[0]!));
            b.Program.Newer = true;
            return new CountRowsNode(new ModelTableNode(b.Home ?? throw new DaxException(DaxError.Meaning, "COUNTROWS needs a table where the formula belongs to none.")));
        });

        void Column(string name, Aggregation aggregation, bool newer = false) =>
            all.Special(name, "a column", (b, call) => new AggregateNode(aggregation, b.Column(call.Arguments[0], name)), newer);
        void Over(string name, Aggregation aggregation) => all.Special(name, "a table, a expression", (b, call) => Iterate(b, call, aggregation));
        void Both(string name, Aggregation aggregation)
        {
            Column(name, aggregation);
            Over(name + "X", aggregation);
        }
        void Extreme(string name, bool highest)
        {
            var aggregation = new ExtremeAggregation(highest);
            all.Special(name, "a column, [a other]", (b, call) =>
            {
                if (call.Arguments.Length == 1)
                    return new AggregateNode(aggregation, b.Column(call.Arguments[0], name));
                return new ExtremeOfTwoNode(b.Scalar(call.Arguments[0]!), b.Scalar(call.Arguments[1]!), highest);
            });
            var loose = new ExtremeAggregation(highest, false, true);
            all.Special(name + "X", "a table, a expression, [b variant]", (b, call) =>
            {
                b.Program.Newer |= call.Arguments.Length > 2;
                return Iterate(b, call, (table, _) => table.Schema.Parts.Length > 0 ? aggregation : loose);
            });
        }
    }

    /// <summary>A function that takes a table and a formula for each of its rows.</summary>
    static IterateNode Iterate(Binder binder, CallSyntax call, Aggregation aggregation) => Iterate(binder, call, (_, _) => aggregation);

    static IterateNode Iterate(Binder binder, CallSyntax call, Func<TableNode, ScalarNode, Aggregation> aggregation)
    {
        var table = binder.Table(call.Arguments[0]!);
        var value = binder.Over(table.Schema, out var place, () => binder.Scalar(call.Arguments[1]!));
        var made = aggregation(table, value);
        if (table.Schema.Parts.Length > 0 && made is not ShareAggregation)
            ReckonNode.Cut(value);
        return new IterateNode(made, table, place, value);
    }
}

/// <summary>AVERAGEA: true counts as 1, false and texts as 0; blanks do not count. Of dates it is a number (measured).</summary>
sealed class AverageAAggregation : Aggregation
{
    public override DaxType Type(DaxType values) => values switch
    {
        DaxType.Currency => DaxType.Currency,
        DaxType.Binary => throw Unfit("AVERAGEA", values),
        _ => DaxType.Decimal,
    };

    readonly SumAggregation average = new(true);

    public override void Make(ReadOnlySpan<ModelValue> values, ReadOnlySpan<int> groups, ModelValue[] results, DaxType type, Run run)
    {
        var numbers = new ModelValue[values.Length];
        for (var i = 0; i < numbers.Length; i++)
            numbers[i] = values[i].Kind switch { ModelValue.TextKind => ModelValue.Of(0.0), ModelValue.LogicalKind => ModelValue.Of((double)values[i].Whole), _ => values[i] };
        average.Make(numbers, groups, results, type, run);
    }
}

/// <summary>MIN and MAX of two numbers or dates; texts and logical values are refused (measured).</summary>
sealed class ExtremeOfTwoNode : ScalarNode
{
    readonly ScalarNode left, right;
    readonly bool highest;

    public ExtremeOfTwoNode(ScalarNode left, ScalarNode right, bool highest) : base(DaxTypes.Common(Fit(left), Fit(right))) =>
        (this.left, this.right, this.highest, Format) = (Uses(left), Uses(right), highest, left.Format);

    static DaxType Fit(ScalarNode node) => node.Type is DaxType.Text or DaxType.Logical or DaxType.Binary
        ? throw new DaxException(DaxError.Meaning, $"MIN and MAX compare numbers, not values of the type {node.Type.Called()}.", node.Start, node.End - node.Start) : node.Type;

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var (a, b) = (left.Evaluate(frame, filters), right.Evaluate(frame, filters));
        // Beside what is no number the second counts, whichever it is, but no blank (measured: MAX(0/0,1) and MIN(0/0,1) are 1, MAX(1,0/0) and
        // MIN(0/0,BLANK()) are none).
        if (b.IsBlank && ExtremeAggregation.IsNone(a))
            return Conversion.To(a, Type, frame.Run);
        var first = Comparison.Holds(highest ? Operator.GreaterEqual : Operator.LessEqual, a, b, frame.Run.Collation);
        return Conversion.To(first ? a : b, Type, frame.Run);
    }
}
