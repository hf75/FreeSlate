namespace FreeSlate.Xlsx.Calc;

// Rates: a yearly rate paid so many times a year and what it comes to, how long money takes to grow and at what rate,
// a principal grown by a row of rates, and prices written in fractions of a dollar.
static partial class Functions
{
    static void RegisterRates()
    {
        Set("EFFECT", static (ref Args a) =>
        {
            var nominal = a.Number(0);
            var periods = Math.Truncate(a.Number(1));
            if (a.Failed)
                return a.Failure;
            // measured: the periods are cut to a whole number (2.99999999999 is 2), fewer than one is #NUM!, and so is
            // a rate of 0 or less.
            if (nominal <= 0 || periods < 1)
                return Value.BadNumber;
            return Value.Of(Arithmetic.Subtract(FinanceMath.Power(Arithmetic.Add(1, Arithmetic.Divide(nominal, periods)), periods), 1));
        });
        Set("NOMINAL", static (ref Args a) =>
        {
            var effect = a.Number(0);
            var periods = Math.Truncate(a.Number(1));
            if (a.Failed)
                return a.Failure;
            if (effect <= 0 || periods < 1)
                return Value.BadNumber;
            var root = FinanceMath.Power(Arithmetic.Add(1, effect), Arithmetic.Divide(1, periods));
            return Value.Of(Arithmetic.Multiply(Arithmetic.Subtract(root, 1), periods));
        });
        Set("PDURATION", static (ref Args a) =>
        {
            var rate = a.Number(0);
            var present = a.Number(1);
            var future = a.Number(2);
            if (a.Failed)
                return a.Failure;
            if (rate <= 0 || present <= 0 || future <= 0)
                return Value.BadNumber;
            // measured: the logarithms of the two values apart (PDURATION(1,1000,2000) is 1.0000000000000002, where the
            // logarithm of their ratio over that of 2 is 1).
            var growth = Arithmetic.Subtract(FinanceMath.Ln(future), FinanceMath.Ln(present));
            // A rate too small to add to one grows nothing: #DIV/0! (measured: PDURATION(1E-16,1000,2000)).
            var step = FinanceMath.Ln(Arithmetic.Add(1, rate));
            return step == 0 ? Value.DivisionByZero : Value.Of(Arithmetic.Divide(growth, step));
        });
        Set("RRI", static (ref Args a) =>
        {
            var periods = a.Number(0);
            var present = a.Number(1);
            var future = a.Number(2);
            if (a.Failed)
                return a.Failure;
            // Nothing that becomes nothing grows by 0 (measured: RRI(96,0,0)).
            if (periods <= 0 || present == 0)
                return periods > 0 && future == 0 ? Value.Zero : Value.BadNumber;
            var ratio = Arithmetic.Divide(future, present);
            if (ratio < 0 || !double.IsFinite(ratio))
                return Value.BadNumber;
            // measured: the root through the logarithm even where it is a whole power (RRI(0.5,1,3) is 8.000000000000002,
            // RRI(2,1,9) 2.0000000000000004), but the ratio itself over one period (RRI(1,1,5) is 4).
            var power = Arithmetic.Divide(1, periods);
            var root = ratio == 0 ? 0 : power == 1 ? ratio : FinanceMath.Exp(power * FinanceMath.Ln(ratio));
            return Value.Of(Arithmetic.Subtract(root, 1));
        });
        Set("FVSCHEDULE", static (ref Args a) =>
        {
            var principal = a.Number(0);
            if (a.Failed)
                return a.Failure;
            var grown = principal;
            if (!Schedule(ref a, ref grown, out var failure))
                return failure;
            // measured: a value too large to hold is 0 (FVSCHEDULE(1000,{1E+300,1E+300})).
            return Value.Of(double.IsFinite(grown) ? grown : 0);
        });
        Set("DOLLARDE", static (ref Args a) => Dollar(ref a, decimals: true));
        Set("DOLLARFR", static (ref Args a) => Dollar(ref a, decimals: false));
    }

    /// <summary>
    /// The rates of FVSCHEDULE, each growing the principal by 1 + rate in their order, row by row. In a range or an
    /// array only numbers are rates: a text or a logical value there is #VALUE!, an empty cell is passed over; a single
    /// value, written or in a cell, is read as a number (measured: FVSCHEDULE(1000,B3) with "2" in B3 is 3000, with
    /// "0,11" in a range #VALUE!). Several rectangles are #VALUE!, a rate left out #N/A.
    /// </summary>
    static bool Schedule(ref Args a, ref double grown, out Value failure)
    {
        failure = default;
        var argument = a[1];
        if (argument.IsReference && argument.Reference.IsSingleCell)
        {
            var reference = argument.Reference;
            argument = a.E.Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column);
            if (argument.IsEmpty)
                return true;
        }
        switch (argument.Kind)
        {
            case Kind.Missing:
                failure = Value.NA;
                return false;
            case Kind.Empty:
                return true;
            case Kind.Error:
                failure = argument;
                return false;
            case Kind.Number:
                grown = Arithmetic.Multiply(grown, Arithmetic.Add(1, argument.Number));
                return true;
            case Kind.Text when a.E.Calc.TryNumber(argument.Text, out var number):
                grown = Arithmetic.Multiply(grown, Arithmetic.Add(1, number));
                return true;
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
            default:
                failure = Value.BadValue;
                return false;
        }
        var array = argument.Array;
        for (var r = 0; r < array.Rows; r++)
        {
            for (var c = 0; c < array.Columns; c++)
            {
                var item = array[r, c];
                switch (item.Kind)
                {
                    case Kind.Number:
                        grown = Arithmetic.Multiply(grown, Arithmetic.Add(1, item.Number));
                        break;
                    case Kind.Empty:
                        break;
                    case Kind.Error:
                        failure = item;
                        return false;
                    default:
                        failure = Value.BadValue;
                        return false;
                }
            }
        }
        return true;
    }

    /// <summary>
    /// DOLLARDE and DOLLARFR: the part of a price after the point read as so many parts of the fraction, or written
    /// so, in as many decimal places as the fraction has digits. Measured: the fraction is cut to a whole number, 0 is
    /// #DIV/0! and below it #NUM!; the price is taken to fifteen digits (DOLLARDE(1.000000000000001,16) is 1).
    /// </summary>
    static Value Dollar(ref Args a, bool decimals)
    {
        var dollar = a.Number(0);
        var fraction = Math.Truncate(a.Number(1));
        if (a.Failed)
            return a.Failure;
        if (fraction < 0)
            return Value.BadNumber;
        if (fraction == 0)
            return Value.DivisionByZero;
        dollar = Operators.Round15(dollar);
        var whole = Math.Truncate(dollar);
        var part = Arithmetic.Subtract(dollar, whole);
        var digits = 0;
        while (Operators.Ten(digits) < fraction)
            digits++;
        var scale = Operators.Ten(digits);
        var shifted = decimals
            ? Arithmetic.Divide(Arithmetic.Multiply(part, scale), fraction)
            : Arithmetic.Divide(Arithmetic.Multiply(part, fraction), scale);
        return Value.Of(Arithmetic.Add(whole, shifted));
    }
}
