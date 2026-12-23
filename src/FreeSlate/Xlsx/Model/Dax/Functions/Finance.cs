using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.Model.Dax;

// Money over time. XIRR and XNPV are measured (tests/corpus/xlsx/questions/dax/25); all others came with newer engines, whose documentation names
// the same formulas and the same refusals as those of worksheets: they are calculated by these.
static partial class DaxFunctions
{
    static void AddFinance(Dictionary<string, DaxFunction> all)
    {
        all.Special("XIRR", "a table, a values, a dates, [d guess], [a alternate]", (b, call) =>
        {
            b.Program.Newer |= call.Arguments.Length > 4;
            return Flows(b, call, call.Arguments.Length > 3 ? b.Scalar(call.Arguments[3]!, DaxType.Decimal) : null, call.Arguments.Length > 4 ? b.Scalar(call.Arguments[4]!) : null, true);
        });
        all.Special("XNPV", "a table, a values, a dates, d rate", (b, call) => Flows(b, call, b.Scalar(call.Arguments[3]!, DaxType.Decimal), null, false));

        Money("ACCRINT", "t issue, t first_interest, t settlement, d rate, d par, i frequency, [i basis], [b calc_method]");
        Money("ACCRINTM", "t issue, t maturity, d rate, d par, [i basis]");
        Money("AMORDEGRC", "d cost, t date_purchased, t first_period, d salvage, i period, d rate, [i basis]");
        Money("AMORLINC", "d cost, t date_purchased, t first_period, d salvage, i period, d rate, [i basis]");
        Money("COUPDAYBS", "t settlement, t maturity, i frequency, [i basis]");
        Money("COUPDAYS", "t settlement, t maturity, i frequency, [i basis]");
        Money("COUPDAYSNC", "t settlement, t maturity, i frequency, [i basis]");
        Money("COUPNCD", "t settlement, t maturity, i frequency, [i basis]", DaxType.Date);
        Money("COUPNUM", "t settlement, t maturity, i frequency, [i basis]", DaxType.Whole);
        Money("COUPPCD", "t settlement, t maturity, i frequency, [i basis]", DaxType.Date);
        Money("CUMIPMT", "d rate, d nper, d pv, i start_period, i end_period, i type");
        Money("CUMPRINC", "d rate, d nper, d pv, i start_period, i end_period, i type");
        Money("DB", "d cost, d salvage, d life, i period, [i month]");
        Money("DDB", "d cost, d salvage, d life, i period, [d factor]");
        Money("DISC", "t settlement, t maturity, d price, d redemption, [i basis]");
        Money("DOLLARDE", "d fractional_dollar, i fraction");
        Money("DOLLARFR", "d decimal_dollar, i fraction");
        Money("DURATION", "t settlement, t maturity, d coupon, d yield, i frequency, [i basis]");
        Money("EFFECT", "d nominal_rate, i periods");
        Money("FV", "d rate, d nper, d pmt, [d pv], [i type]");
        Money("INTRATE", "t settlement, t maturity, d investment, d redemption, [i basis]");
        Money("IPMT", "d rate, d per, d nper, d pv, [d fv], [i type]");
        Money("ISPMT", "d rate, d per, d nper, d pv");
        Money("MDURATION", "t settlement, t maturity, d coupon, d yield, i frequency, [i basis]");
        Money("NOMINAL", "d effect_rate, i periods");
        Money("NPER", "d rate, d pmt, d pv, [d fv], [i type]");
        Money("ODDFPRICE", "t settlement, t maturity, t issue, t first_coupon, d rate, d yield, d redemption, i frequency, [i basis]");
        Money("ODDFYIELD", "t settlement, t maturity, t issue, t first_coupon, d rate, d price, d redemption, i frequency, [i basis]");
        Money("ODDLPRICE", "t settlement, t maturity, t last_interest, d rate, d yield, d redemption, i frequency, [i basis]");
        Money("ODDLYIELD", "t settlement, t maturity, t last_interest, d rate, d price, d redemption, i frequency, [i basis]");
        Money("PDURATION", "d rate, d pv, d fv");
        Money("PMT", "d rate, d nper, d pv, [d fv], [i type]");
        Money("PPMT", "d rate, d per, d nper, d pv, [d fv], [i type]");
        Money("PRICE", "t settlement, t maturity, d rate, d yield, d redemption, i frequency, [i basis]");
        Money("PRICEDISC", "t settlement, t maturity, d discount, d redemption, [i basis]");
        Money("PRICEMAT", "t settlement, t maturity, t issue, d rate, d yield, [i basis]");
        Money("PV", "d rate, d nper, d pmt, [d fv], [i type]");
        Money("RATE", "d nper, d pmt, d pv, [d fv], [i type], [d guess]");
        Money("RECEIVED", "t settlement, t maturity, d investment, d discount, [i basis]");
        Money("RRI", "d nper, d pv, d fv");
        Money("SLN", "d cost, d salvage, d life");
        Money("SYD", "d cost, d salvage, d life, d period");
        Money("TBILLEQ", "t settlement, t maturity, d discount");
        Money("TBILLPRICE", "t settlement, t maturity, d discount");
        Money("TBILLYIELD", "t settlement, t maturity, d price");
        Money("VDB", "d cost, d salvage, d life, d start_period, d end_period, [d factor], [b no_switch]");
        Money("YIELD", "t settlement, t maturity, d rate, d price, d redemption, i frequency, [i basis]");
        Money("YIELDDISC", "t settlement, t maturity, d price, d redemption, [i basis]");
        Money("YIELDMAT", "t settlement, t maturity, t issue, d rate, d price, [i basis]");
        void Money(string name, string arguments, DaxType type = DaxType.Decimal) => OfSheet(all, name, arguments, true, type);
    }

    static FlowsNode Flows(Binder b, CallSyntax call, ScalarNode? rate, ScalarNode? alternate, bool finds)
    {
        var table = b.Table(call.Arguments[0]!);
        var (value, date) = b.Over(table.Schema, out var place, () => (b.Scalar(call.Arguments[1]!, DaxType.Decimal), b.Scalar(call.Arguments[2]!, DaxType.Date)));
        return new FlowsNode(table, place, value, date, rate, alternate, finds);
    }
}

/// <summary>Payments on days, one for each row of a table: the rate at which they come to nothing (XIRR), or what they are worth at a rate (XNPV).</summary>
sealed class FlowsNode : ScalarNode
{
    readonly TableNode table;
    readonly int place;
    readonly ScalarNode value, date;
    readonly ScalarNode? rate, alternate;
    readonly bool finds;

    /// <param name="rate">The rate, or where the search for one starts.</param>
    /// <param name="alternate">What comes where there is no rate.</param>
    public FlowsNode(TableNode table, int place, ScalarNode value, ScalarNode date, ScalarNode? rate, ScalarNode? alternate, bool finds)
        : base(alternate == null ? DaxType.Decimal : DaxTypes.Common(DaxType.Decimal, alternate.Type))
    {
        (this.table, this.place, this.value, this.date) = (Uses(table), place, Uses(value), Uses(date));
        (this.rate, this.alternate, this.finds) = (Uses(rate), Uses(alternate), finds);
        this.WithoutRow(place, table);
        // The rate is calculated outside of the rows.
        Uses(rate);
        Uses(alternate);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        var block = RowBlock.Over(frame, filters, place, rows);
        var (values, dates) = (value.Values(block), date.Values(block));
        var given = rate?.Evaluate(frame, filters) ?? ModelValue.Of(0.1);
        try
        {
            return finds ? Rate(values, dates, given.Number, frame.Run) : Worth(values, dates, given.Number);
        }
        catch (DaxException) when (alternate != null)
        {
            return alternate.Evaluate(frame, filters);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    static ModelValue Rate(ModelValue[] values, ModelValue[] dates, double guess, Run run)
    {
        if (values.Length == 0)
            throw new DaxException(DaxError.Value, "XIRR needs payments.");
        var (flows, days) = (new Value[values.Length], new Value[values.Length]);
        for (var i = 0; i < flows.Length; i++)
            (flows[i], days[i]) = (Value.Of(values[i].Number), Value.Of(Math.Floor(dates[i].Number)));
        var result = run.Sheet("XIRR", [Value.Of(ArrayValue.Column(flows)), Value.Of(ArrayValue.Column(days)), Value.Of(guess)]);
        return ModelValue.Of(result.Number);
    }

    /// <summary>
    /// The sum of the payments, each brought back to the first day. Rates that worksheets refuse are taken: none, a negative one (measured: at a rate
    /// of 0 it is the plain sum).
    /// </summary>
    static ModelValue Worth(ModelValue[] values, ModelValue[] dates, double rate)
    {
        if (values.Length == 0)
            return default;
        if (!(rate > -1))
            throw new DaxException(DaxError.Value, "XNPV needs a rate above -1.");
        var (first, sum) = (Math.Floor(dates[0].Number), 0.0);
        for (var i = 0; i < values.Length; i++)
        {
            var days = Math.Floor(dates[i].Number) - first;
            if (days < 0)
                throw new DaxException(DaxError.Value, "The first payment of XNPV is the earliest.");
            sum += values[i].Number / Math.Pow(1 + rate, days / 365);
        }
        return ModelValue.Of(sum);
    }
}
