namespace FreeSlate.Xlsx.Calc;

// Cash flows: what a row of payments is worth, and the rate at which it is worth nothing.
static partial class Functions
{
    static void RegisterCashFlows()
    {
        Set("NPV", static (ref Args a) =>
        {
            var rate = a.Number(0);
            if (a.Failed)
                return a.Failure;
            if (!FlowGroups(ref a, out var flows, out var starts, out var failure))
                return failure;
            return NetPresent(rate, flows, starts);
        });
        Set("IRR", static (ref Args a) =>
        {
            if (!FlowsOf(ref a, 0, out var flows, out var failure))
                return failure;
            var guess = a.Number(1, 0.1);
            if (a.Failed)
                return a.Failure;
            // A guess of -100% or less is no rate at all (measured: -1 and -1.5 are #VALUE!, -0.99 is tried).
            if (guess <= -1)
                return Value.Fail(CellError.Value);
            // Cash flows of nothing before the first are passed over (measured: IRR({0,-1,2}) is 1 exactly, as
            // IRR({-1,2}) is, where the steps through all three end at 0.99999999999667).
            flows.RemoveRange(0, Math.Max(0, flows.FindIndex(static flow => flow != 0)));
            if (flows.Count < 2)
                return Value.BadNumber;
            return InternalRate(flows, guess);
        });
    }

    /// <summary>
    /// The values NPV discounts, in the order of their periods, and where each group of them starts: the values
    /// written as arguments one after another make one group, each rectangle of a range and each array another. As
    /// SUM counts them: a number, a logical value or a text written as an argument counts (an empty argument as 0), in
    /// a range or an array only numbers do.
    /// </summary>
    static bool FlowGroups(ref Args a, out List<double> flows, out List<int> starts, out Value failure)
    {
        flows = [];
        starts = [];
        failure = default;
        var written = false;
        foreach (ref readonly var argument in a.From(1))
        {
            if (argument.IsReference)
            {
                written = false;
                for (var area = argument.Reference; area != null; area = area.Next)
                {
                    starts.Add(flows.Count);
                    var one = Value.Of(new Reference(area.Sheet, area.Range, area.LastSheet));
                    if (!a.E.EachNumber(new ReadOnlySpan<Value>(in one), ref flows, static (ref List<double> list, double n) => list.Add(n), Evaluator.Counting.Plain, out failure))
                        return false;
                }
                continue;
            }
            if (argument.IsArray || !written)
                starts.Add(flows.Count);
            written = !argument.IsArray;
            if (!a.E.EachNumber(new ReadOnlySpan<Value>(in argument), ref flows, static (ref List<double> list, double n) => list.Add(n), Evaluator.Counting.Plain, out failure))
                return false;
        }
        return true;
    }

    /// <summary>
    /// NPV: the values discounted at the rate, the first by one period. Measured, Excel's digits are those of the
    /// values taken from the last back to the first, each added and the sum divided by 1 + rate; a group of values
    /// from a range of its own is discounted so on its own and then by the periods before it. But Excel fails with
    /// #DIV/0! where the values grown forward at the rate, or that sum taken back period by period, pass the largest
    /// number: NPV(1E+200,A1:A6) is #DIV/0! where NPV(1E+200,3000,4200) is 3E-197, and so are NPV(-0.5,SEQUENCE(2000))
    /// and NPV(0.05,SEQUENCE(20000)), whose sums back from the end are ordinary numbers.
    /// </summary>
    static Value NetPresent(double rate, List<double> flows, List<int> starts)
    {
        var growth = 1 + rate;
        if (growth == 0)
            return Value.DivisionByZero;
        var forward = 0.0;
        foreach (var flow in flows)
            forward = forward * growth + flow;
        for (var i = 0; i < flows.Count && double.IsFinite(forward); i++)
            forward /= growth;
        if (!double.IsFinite(forward))
            return Value.DivisionByZero;
        var sum = 0.0;
        for (var g = starts.Count - 1; g >= 0; g--)
        {
            var end = g + 1 < starts.Count ? starts[g + 1] : flows.Count;
            var part = 0.0;
            for (var i = end - 1; i >= starts[g]; i--)
                part = Arithmetic.Divide(Arithmetic.Add(part, flows[i]), growth);
            sum = g == starts.Count - 1 ? part : Arithmetic.Add(part, Arithmetic.Divide(sum, FinanceMath.Power(growth, starts[g + 1] - starts[g])));
        }
        return Value.Of(sum);
    }

    /// <summary>
    /// The numbers of a range or an array of cash flows (IRR, MIRR): texts, logical values and empty cells are passed
    /// over; an error among them makes IRR's answer #VALUE! (measured: IRR(F1:F6) with #N/A in F3), a single value
    /// written in place of the range is one cash flow if it is a number and none otherwise (IRR("abc") is #NUM!).
    /// </summary>
    static bool FlowsOf(ref Args a, int index, out List<double> flows, out Value failure)
    {
        flows = [];
        failure = default;
        var argument = a[index];
        if (argument.IsError)
        {
            failure = argument;
            return false;
        }
        if (!argument.IsReference && !argument.IsArray)
        {
            if (argument.IsNumber)
                flows.Add(argument.Number);
            return true;
        }
        if (a.E.EachNumber(new ReadOnlySpan<Value>(in argument), ref flows, static (ref List<double> list, double n) => list.Add(n), Evaluator.Counting.Plain, out _))
            return true;
        failure = Value.BadValue;
        return false;
    }

    /// <summary>
    /// IRR: the rate at which the cash flows are worth nothing now. Measured, Excel finds it with the secant method on
    /// the discount factor 1 / (1 + rate) rather than on the rate: from the guess's factor and a second one 0.001 above
    /// it where the cash flows are worth more than nothing there, below it where they are not, each next factor is
    /// where the line through the last two worths crosses zero, and it stops at a factor that moved less than 1E-7 and
    /// at which the cash flows are worth less than 1E-7 either way; the rate is one over the factor less one, and a
    /// rate of -100% or less is #NUM!. Every rate Excel answers is such a difference (measured: 1 + rate - 1 is the
    /// rate again for all of them). The worth at a factor is the first value and each later one divided by one over
    /// the factor raised step by step, which fails with #DIV/0! where that power comes to zero (measured: -1000 and
    /// a thousand times 1, whose steps pass a factor of 9). Where the steps come to nothing, Excel answers what the
    /// guess 10% gives (measured: guesses 10, 100 and 1E+10 for -10000,0,0,0,0,30000); where 10% fails too, Excel
    /// finds a rate in a way not found, and the engine tries the guesses 0%, -10%, ... -80% and 20%, ... 90% in turn
    /// (seq30, -1000 with a hundred times 1 and -1 with a thousand zeros and 2: Excel's answers there are rates of the
    /// same cash flows the engine finds, a few units of the twelfth digit apart).
    /// </summary>
    static Value InternalRate(List<double> flows, double guess)
    {
        var rate = SecantRoot(flows, guess, out var divided);
        if (rate == null && !divided && guess != 0.1)
            rate = SecantRoot(flows, 0.1, out divided);
        for (var k = 1; rate == null && !divided && k <= 17; k++)
            rate = SecantRoot(flows, k <= 9 ? 0.1 - k * 0.1 : 0.1 + (k - 9) * 0.1, out divided);
        if (divided)
            return Value.DivisionByZero;
        return rate is { } found && found > -1 ? Value.Of(found) : Value.BadNumber;
    }

    /// <summary>One run of IRR's secant method from a guess (see <see cref="InternalRate"/>); null where it comes to nothing.</summary>
    static double? SecantRoot(List<double> flows, double guess, out bool divided)
    {
        var previous = Arithmetic.Divide(1, 1 + guess);
        divided = !Worth(flows, previous, out var before);
        if (divided)
            return null;
        var factor = before > 0 ? previous + 0.001 : previous - 0.001;
        divided = !Worth(flows, factor, out var now);
        if (divided)
            return null;
        for (var step = 1; step <= 200; step++)
        {
            var next = factor - now * (factor - previous) / (now - before);
            if (!double.IsFinite(next))
                return null;
            divided = !Worth(flows, next, out var after);
            if (divided)
                return null;
            if (Math.Abs(next - factor) < 1E-7 && Math.Abs(after) < 1E-7)
                return Arithmetic.Subtract(Arithmetic.Divide(1, next), 1);
            (previous, before, factor, now) = (factor, now, next, after);
        }
        return null;
    }

    /// <summary>What the cash flows are worth at a discount factor, as IRR finds it; false where a power of one over the factor comes to zero.</summary>
    static bool Worth(List<double> flows, double factor, out double worth)
    {
        var growth = Arithmetic.Divide(1, factor);
        var power = 1.0;
        worth = flows[0];
        for (var i = 1; i < flows.Count; i++)
        {
            power = Arithmetic.Multiply(power, growth);
            if (power == 0)
                return false;
            worth = Arithmetic.Add(worth, Arithmetic.Divide(flows[i], power));
        }
        return true;
    }
}
