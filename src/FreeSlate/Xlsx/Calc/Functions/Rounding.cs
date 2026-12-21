namespace FreeSlate.Xlsx.Calc;

// Rounding to multiples: CEILING and FLOOR in all their forms, MROUND, EVEN and ODD.
static partial class Functions
{
    static void RegisterRounding()
    {
        // CEILING and FLOOR keep the sign of the multiple: below zero it rounds away from zero, and a number above zero
        // with a multiple below zero is wrong. FLOOR cannot divide by a multiple of 0, CEILING gives 0 for it.
        Set("CEILING", static (ref Args a) =>
        {
            var (x, step) = (a.Number(0), a.Number(1));
            if (step == 0)
                return Value.Zero;
            return x > 0 && step < 0 ? Value.BadNumber : Multiple(x, step, up: true);
        });
        Alias("ECMA.CEILING", of: "CEILING");
        Set("FLOOR", static (ref Args a) =>
        {
            var (x, step) = (a.Number(0), a.Number(1));
            if (step == 0)
                return x == 0 ? Value.Zero : Value.DivisionByZero;
            return x > 0 && step < 0 ? Value.BadNumber : Multiple(x, step, up: false);
        });

        // The newer forms take the multiple without its sign and 1 where it is left out (but 0 for an empty cell);
        // with a mode other than 0 the .MATH forms round numbers below zero away from zero and toward it.
        Set("CEILING.MATH", static (ref Args a) =>
        {
            var (x, step, mode) = (a.Number(0), a.Has(1) ? Math.Abs(a.Number(1)) : 1, a.Number(2));
            return step == 0 ? Value.Zero : Multiple(x, step, up: x >= 0 || mode == 0);
        });
        Set("FLOOR.MATH", static (ref Args a) =>
        {
            var (x, step, mode) = (a.Number(0), a.Has(1) ? Math.Abs(a.Number(1)) : 1, a.Number(2));
            return step == 0 ? Value.Zero : Multiple(x, step, up: x < 0 && mode != 0);
        });
        // Excel takes CEILING.PRECISE and FLOOR.PRECISE with the number alone too (measured: CEILING.PRECISE(4.3) is 5).
        Set("CEILING.PRECISE", static (ref Args a) =>
        {
            var (x, step) = (a.Number(0), a.Has(1) ? Math.Abs(a.Number(1)) : 1);
            return step == 0 ? Value.Zero : Multiple(x, step, up: true);
        });
        Alias("ISO.CEILING", of: "CEILING.PRECISE");
        Set("FLOOR.PRECISE", static (ref Args a) =>
        {
            var (x, step) = (a.Number(0), a.Has(1) ? Math.Abs(a.Number(1)) : 1);
            return step == 0 ? Value.Zero : Multiple(x, step, up: false);
        });

        Set("MROUND", static (ref Args a) =>
        {
            var (x, step) = (a.Number(0), a.Number(1));
            if (step == 0)
                return Value.Zero;
            if (x > 0 && step < 0 || x < 0 && step > 0)
                return Value.BadNumber;
            // The count of multiples is rounded half up, with a little room below the half: a quotient that lacks less
            // than 5E-15 of it counts as the half (measured: MROUND(1.3,0.2) is 1.4000000000000001, MROUND(1.005,0.01)
            // is 1; MROUND(2.4999999999,5) is 0). Unlike CEILING, the quotient keeps all its digits (MROUND(1E300,7)
            // is 1E+300, where CEILING(1E300,7) is 1.0000000000000011E+300).
            var q = Math.Abs(x / step);
            if (!double.IsFinite(q))
                return Value.BadNumber;
            var whole = Math.Floor(q);
            if (q - whole + 5e-15 >= 0.5)
                whole++;
            var result = whole * Math.Abs(step);
            return result == 0 ? Value.Zero : x < 0 ? -result : result;
        });

        // EVEN and ODD round away from zero without any room: 2+2^-51 is 4 to EVEN (measured), and a number too small
        // to be a normal one is still more than zero (EVEN(EXP(-740)) is 2, ODD(0-EXP(-740)) is -1).
        Set("EVEN", static (ref Args a) =>
        {
            var x = a.Number(0);
            var whole = Math.Ceiling(Math.Abs(x));
            if (whole % 2 != 0)
                whole++;
            return x < 0 ? -whole : whole;
        });
        Set("ODD", static (ref Args a) =>
        {
            var x = a.Number(0);
            var whole = Math.Ceiling(Math.Abs(x));
            // Beyond 2^53 the next odd number is no number: the even one stays (measured: ODD(2^53) is 2^53).
            if (whole % 2 == 0)
                whole++;
            return x < 0 ? -whole : whole;
        });
    }

    /// <summary>
    /// A number rounded up or down to a multiple of a step, as CEILING and FLOOR in all their forms do it: the quotient
    /// is read to fifteen digits, as INT reads a number, before it is rounded, and the whole quotient times the step is
    /// the result (measured on thousands of quotients: FLOOR(0.3,0.1) is 0.30000000000000004, because 0.3/0.1 is
    /// 2.9999999999999996, which is 3 to fifteen digits; CEILING(1E300,7) is 1.0000000000000011E+300). A quotient too
    /// small to be a normal number is 0 (CEILING(EXP(-740),1) is 0), a step too small to be one cannot be divided by.
    /// </summary>
    static Value Multiple(double x, double step, bool up)
    {
        if (Arithmetic.TooSmall(step))
            return Value.DivisionByZero;
        var q = x / step;
        if (!double.IsFinite(q))
            return Value.BadNumber;
        if (Arithmetic.TooSmall(q))
            return Value.Zero;
        q = Operators.Round15(q);
        var result = (up ? Math.Ceiling(q) : Math.Floor(q)) * step;
        return result == 0 ? Value.Zero : result;
    }
}
