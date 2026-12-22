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
            if (!FlowsOf(ref a, 0, asIs: false, out var flows, out var failure))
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
        Set("MIRR", static (ref Args a) =>
        {
            // An error among the cash flows is the answer as it is (measured: MIRR(F1:F6,0.1,0.12) with #N/A in F3 is #N/A).
            if (!FlowsOf(ref a, 0, asIs: true, out var flows, out var failure))
                return failure;
            var finance = a.Number(1);
            var reinvest = a.Number(2);
            if (a.Failed)
                return a.Failure;
            return ModifiedRate(flows, finance, reinvest);
        });
        Set("XNPV", static (ref Args a) =>
        {
            var rate = a.Number(0);
            if (a.Failed)
                return a.Failure;
            // measured: a rate of 0 or less is #NUM! before the cash flows are looked at (XNPV(0,{-100,#N/A},...)).
            if (rate <= 0)
                return Value.BadNumber;
            if (!DatedFlows(ref a, 1, strict: true, out var flows, out var days, out var failure))
                return failure;
            return DatedSum(flows, days, rate, out var worth) ? Value.Of(worth) : Value.BadNumber;
        });
        Set("XIRR", static (ref Args a) =>
        {
            if (!DatedFlows(ref a, 0, strict: false, out var flows, out var days, out var failure))
                return failure;
            // A guess left out between commas is the 10% of one not written, an empty cell 0 (measured: both answer
            // what the guess 0.1 does, and the guess 0 something else).
            var guess = a.Has(2) ? a.Number(2) : 0.1;
            if (a.Failed)
                return a.Failure;
            if (flows.Count < 2)
                return Value.NA;
            if (!flows.Exists(static flow => flow > 0) || !flows.Exists(static flow => flow < 0))
                return Value.BadNumber;
            return DatedRate(flows, days, guess);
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
    /// over; an error among them makes IRR's answer #VALUE! (measured: IRR(F1:F6) with #N/A in F3) and MIRR's that
    /// error (<paramref name="asIs"/>), a single value written in place of the range is one cash flow if it is a
    /// number and none otherwise (IRR("abc") is #NUM!, MIRR("abc",0.1,0.1) #DIV/0!).
    /// </summary>
    static bool FlowsOf(ref Args a, int index, bool asIs, out List<double> flows, out Value failure)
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
        if (a.E.EachNumber(new ReadOnlySpan<Value>(in argument), ref flows, static (ref List<double> list, double n) => list.Add(n), Evaluator.Counting.Plain, out var error))
            return true;
        failure = asIs ? error : Value.BadValue;
        return false;
    }

    /// <summary>
    /// MIRR. Measured, Excel's digits are those of the positive cash flows each divided by 1 + the reinvestment rate
    /// multiplied up to its period, summed and multiplied by that product of the last period, over the negative ones
    /// summed so at the finance rate; the result is that ratio to the power of one over the periods less one, less 1.
    /// Fewer than two cash flows and no negative one are #DIV/0!, and so is a rate of -100% that a cash flow after the
    /// first is divided by; no positive one is -100%.
    /// </summary>
    static Value ModifiedRate(List<double> flows, double finance, double reinvest)
    {
        var count = flows.Count;
        if (count < 2)
            return Value.DivisionByZero;
        var (financeGrowth, reinvestGrowth) = (1 + finance, 1 + reinvest);
        var (financeFactor, reinvestFactor) = (1.0, 1.0);
        var (gained, spent) = (0.0, 0.0);
        for (var i = 0; i < count; i++)
        {
            if (i > 0)
            {
                financeFactor = Arithmetic.Multiply(financeFactor, financeGrowth);
                reinvestFactor = Arithmetic.Multiply(reinvestFactor, reinvestGrowth);
            }
            if (flows[i] > 0)
                gained = Arithmetic.Add(gained, Arithmetic.Divide(flows[i], reinvestFactor));
            else if (flows[i] < 0)
                spent = Arithmetic.Add(spent, Arithmetic.Divide(flows[i], financeFactor));
        }
        if (spent == 0 || !double.IsFinite(gained) || !double.IsFinite(spent))
            return Value.DivisionByZero;
        var ratio = Arithmetic.Divide(Arithmetic.Multiply(gained, reinvestFactor), -spent);
        return Value.Of(Arithmetic.Subtract(FinanceMath.Power(ratio, Arithmetic.Divide(1, count - 1)), 1));
    }

    /// <summary>
    /// The cash flows and their days for XNPV and XIRR, taken pair by pair in the order of the cells, row by row, the
    /// date before the cash flow (measured: XIRR({-100,#N/A},{43831,"abc"}) is #VALUE!, XIRR({-100,"abc"},{43831,#N/A})
    /// #N/A); the two must be as many (measured: before anything in them is looked at, XIRR(C1:C2,{43831,44197,44562})
    /// with "abc" in C1 is #NUM!). A date is cut to its day. XIRR reads a text as a number or a date, an empty cell as 0
    /// and a logical value as #VALUE!; XNPV takes numbers only: anything else is #VALUE! in the first pair and #NUM!
    /// after it (measured: XNPV(0.1,A1:A2,F1:F2) with a date written as a text in F1 is #VALUE!, with it in F2 #NUM!).
    /// A single value written as an argument is read as a number, a text that reads as one too (XNPV(0.1,"100",43831)
    /// is 100). The days run from 1 (XNPV; 0 for XIRR) to 2958465, the last day of 9999, and XNPV's not before the
    /// first (measured: XIRR takes a day before the first, XIRR({-100,110},{-0.5,365}) is #NUM!).
    /// </summary>
    static bool DatedFlows(ref Args a, int index, bool strict, out List<double> flows, out List<double> days, out Value failure)
    {
        flows = [];
        days = [];
        List<Value> values = [], dates = [];
        if (!DatedItems(ref a, index, values, out failure) || !DatedItems(ref a, index + 1, dates, out failure))
            return false;
        if (values.Count != dates.Count)
        {
            failure = Value.BadNumber;
            return false;
        }
        for (var i = 0; i < values.Count; i++)
        {
            if (!DatedNumber(a.E, dates[i], strict, i == 0, out var day, out failure))
                return false;
            day = Math.Floor(day);
            if (day < (strict ? 1 : 0) || day > 2958465 || strict && i > 0 && day < days[0])
            {
                failure = Value.BadNumber;
                return false;
            }
            if (!DatedNumber(a.E, values[i], strict, i == 0, out var flow, out failure))
                return false;
            days.Add(day);
            flows.Add(flow);
        }
        return true;
    }

    /// <summary>The cash flows or dates of XNPV and XIRR as single values: the items of an array or the cells of one rectangle, row by row; several rectangles are #VALUE!, an argument left empty #N/A.</summary>
    static bool DatedItems(ref Args a, int index, List<Value> items, out Value failure)
    {
        failure = default;
        var argument = index < a.Count ? a[index] : Value.Missing;
        switch (argument.Kind)
        {
            case Kind.Missing:
                failure = Value.NA;
                return false;
            case Kind.Reference:
                argument = a.E.ToArray(argument.Reference);
                if (argument.IsError)
                {
                    failure = argument;
                    return false;
                }
                break;
            case Kind.Array:
                break;
            case Kind.Number or Kind.Error:
                items.Add(argument);
                return true;
            default:
                if (argument.IsText && a.E.Calc.TryNumber(argument.Text, out var number))
                {
                    items.Add(Value.Of(number));
                    return true;
                }
                failure = Value.BadValue;
                return false;
        }
        var array = argument.Array;
        for (var r = 0; r < array.Rows; r++)
        {
            for (var c = 0; c < array.Columns; c++)
                items.Add(array[r, c]);
        }
        return true;
    }

    /// <summary>One cash flow or date of XNPV or XIRR as a number (see <see cref="DatedFlows"/>).</summary>
    static bool DatedNumber(Evaluator e, in Value item, bool strict, bool first, out double number, out Value failure)
    {
        number = 0;
        failure = default;
        switch (item.Kind)
        {
            case Kind.Number:
                number = item.Number;
                return true;
            case Kind.Error:
                failure = item;
                return false;
            case Kind.Empty when !strict:
                return true;
            case Kind.Text when !strict && e.Calc.TryNumber(item.Text, out number):
                return true;
            default:
                failure = strict && !first ? Value.BadNumber : Value.BadValue;
                return false;
        }
    }

    /// <summary>
    /// What dated cash flows are worth at a rate (XNPV, and XIRR on its way): each divided by 1 + rate to the power of
    /// its days after the first over 365, summed from the first (measured, to the last digit). False where that is no
    /// number: a power too large to hold makes XNPV #NUM! (XNPV(1E+200,A1:A6,U1:U6)).
    /// </summary>
    static bool DatedSum(List<double> flows, List<double> days, double rate, out double worth)
    {
        var growth = 1 + rate;
        worth = 0;
        for (var i = 0; i < flows.Count; i++)
            worth = Arithmetic.Add(worth, Arithmetic.Divide(flows[i], FinanceMath.Power(growth, Arithmetic.Divide(days[i] - days[0], 365))));
        return double.IsFinite(worth);
    }

    /// <summary>
    /// XIRR. Measured, Excel halves intervals: where the guess is above 0 and the cash flows sum to the other side of
    /// zero than the first has, or to twice the first or more, it searches above 0, from the guess (1E-5 for a guess of
    /// 0), doubling it while the cash flows are worth something of the other sign than the first there, then halving
    /// the interval between the last two rates, or 0 and the guess, until it is narrower than 1E-8 times one plus both
    /// ends, and answers its middle. Otherwise it searches between -100% and 0 from minus the guess, halving, and
    /// answers the middle only where both ends were tried and the cash flows are worth less than 2.2E-8 times the first
    /// there (measured: between 2E-8 and 2.4E-8); a middle that is an end again is #NUM!, and so is a start at -100%
    /// or below. More than 100 tries are #NUM!, the switch from doubling to halving counting as one (measured: the
    /// guesses 3.31E+21, 100 tries, and 2.19E-22, 99, give a result, 6.61E+21 and 1.1E-22 #NUM!), and so are cash
    /// flows not worth a number at a rate tried. XIRR({-1,1},...) is 2.98E-9 so: a rate the halving comes down to.
    /// </summary>
    static Value DatedRate(List<double> flows, List<double> days, double guess)
    {
        var sign = Math.Sign(flows[0]);
        var sum = 0.0;
        foreach (var flow in flows)
            sum += flow;
        var start = guess == 0 ? 1E-5 : guess;
        var tries = 0;
        double worth;
        if (start > 0 && (sum * sign <= 0 || sum / flows[0] >= 2))
        {
            var (low, high, rate) = (0.0, double.PositiveInfinity, start);
            while (true)
            {
                if (tries >= 100 || double.IsInfinity(rate))
                    return Value.BadNumber;
                tries++;
                if (!DatedSum(flows, days, rate, out worth))
                    return Value.BadNumber;
                if (!double.IsInfinity(high) && high - low < 1E-8 * (1 + Math.Abs(low) + Math.Abs(high)))
                    return Value.Of(rate);
                if (worth * sign < 0)
                    low = rate;
                else
                {
                    if (low > 0 && double.IsInfinity(high))
                        tries++;
                    high = rate;
                }
                rate = double.IsInfinity(high) ? 2 * rate : (low + high) / 2;
            }
        }
        {
            var rate = -Math.Abs(start);
            if (rate <= -1)
                return Value.BadNumber;
            var (low, high, lowTried, highTried) = (-1.0, 0.0, false, false);
            var enough = 2.2E-8 * Math.Abs(flows[0]);
            while (true)
            {
                if (tries >= 100)
                    return Value.BadNumber;
                tries++;
                if (!DatedSum(flows, days, rate, out worth))
                    return Value.BadNumber;
                if (lowTried && highTried && high - low < 1E-8 * (1 + Math.Abs(low) + Math.Abs(high)) && Math.Abs(worth) < enough)
                    return Value.Of(rate);
                if (worth * sign < 0)
                    (low, lowTried) = (rate, true);
                else
                    (high, highTried) = (rate, true);
                var next = (low + high) / 2;
                if (next == rate)
                    return Value.BadNumber;
                rate = next;
            }
        }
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
