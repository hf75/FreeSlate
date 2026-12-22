namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// Logarithm, exponential and power as Excel's financial functions calculate with them: with the logarithm and the power
/// of e of the processor (<see cref="Extended"/>), which find their result in 64 binary digits and round it twice
/// (measured: LN(2.1144) is 0.7487710843079423, where the number nearest to the true value ends in 424).
/// </summary>
static class FinanceMath
{
    /// <summary>The natural logarithm of a positive number as Excel's LN gives it.</summary>
    public static double Ln(double x)
    {
        if (!(x > 0) || !double.IsFinite(x))
            return x == 0 ? double.NegativeInfinity : double.IsPositiveInfinity(x) ? x : double.NaN;
        return Extended.Log(x);
    }

    /// <summary>e to a power as Excel's EXP gives it; beyond what a number holds infinite.</summary>
    public static double Exp(double x)
    {
        if (double.IsNaN(x))
            return x;
        if (x > 709.79)
            return double.PositiveInfinity;
        if (x < -745.2)
            return 0;
        return Extended.Exp(x);
    }

    /// <summary>
    /// The logarithm of 1 + x for a small x, the way Kahan showed to keep its digits: the logarithm of the sum as it is
    /// stored, times x over what the sum really added to 1.
    /// </summary>
    public static double Log1p(double x)
    {
        var u = 1 + x;
        if (u == 1)
            return x;
        return Ln(u) * (x / (u - 1));
    }

    /// <summary>e to the power of x, less 1, by Kahan's way again: what the power gains over 1, times x over its logarithm.</summary>
    public static double Expm1(double x)
    {
        var u = Exp(x);
        if (u == 1)
            return x;
        var gain = u - 1;
        if (gain == -1)
            return -1;
        if (double.IsInfinity(u))
            return u;
        return gain * x / Ln(u);
    }

    /// <summary>
    /// A number to a power as Excel's ^ calculates it, NaN where the result is #NUM! and negative infinity where it is
    /// #DIV/0!: whole powers by squaring and multiplying, others through the logarithm (see <see cref="Operators.Power"/>,
    /// whose rules these are, with LN and EXP as Excel has them). Squared are only whole powers below 2^32 - 1 (measured,
    /// alike in ^, FV, PV and EFFECT: (1+1/4294967294)^4294967294 is 2.7182818069166754 as squaring has it,
    /// (1+1/4294967295)^4294967295 is 2.7182818275096965 as the logarithm has it).
    /// </summary>
    public static double Power(double x, double y)
    {
        if (x == 0)
            return y == 0 ? double.NaN : y < 0 ? double.NegativeInfinity : 0;
        if (double.IsNaN(x) || double.IsNaN(y))
            return double.NaN;
        var nothing = Arithmetic.IsNothing(x);
        if (nothing && y == 0)
            return double.NaN;
        var negative = y < 0;
        if (negative)
            y = -y;
        double result;
        if (x == 10 && y == Math.Floor(y))
            result = Operators.Ten(y < 400 ? (int)y : 400);
        else if (y == Math.Floor(y) && y < 4294967295.0)
        {
            result = 1;
            var factor = x;
            for (var n = (ulong)y; n != 0; n >>= 1)
            {
                if ((n & 1) != 0)
                    result = Arithmetic.Multiply(result, factor);
                if (n > 1)
                    factor = Arithmetic.Multiply(factor, factor);
            }
        }
        else if (x < 0)
        {
            var root = Operators.Round15(1 / y);
            if (root != Math.Floor(root) || Math.Abs(root % 2) != 1)
                return double.NaN;
            result = -Exp(y * Ln(-x));
        }
        else if (y == 0.5)
            result = Math.Sqrt(x);
        else
            result = nothing ? x : Exp(y * Ln(x));
        if (negative)
        {
            // One over a power too large to hold is zero (measured: PV(0.05,-20000,-100,500) is #DIV/0!, as the growth is zero).
            if (Arithmetic.TooSmall(result))
                return double.NegativeInfinity;
            result = double.IsInfinity(result) ? 0 : Arithmetic.Divide(1, result);
        }
        return double.IsFinite(result) ? result : double.NaN;
    }

    /// <summary>
    /// Three numbers multiplied and the product divided by a fourth as the processor does it in its registers: each
    /// step's exact result rounded into 64 binary digits, the last of them into a double. The exact products and
    /// quotients come from the fused multiply-add (Dekker's way), carried as two doubles.
    /// </summary>
    public static double InRegisters(double first, double second, double third, double divisor)
    {
        var product = first * second;
        var (hi, lo) = Round64(product, Math.FusedMultiplyAdd(first, second, -product));
        product = hi * third;
        (hi, lo) = Round64(product, Math.FusedMultiplyAdd(hi, third, -product) + lo * third);
        var quotient = hi / divisor;
        var rest = Math.FusedMultiplyAdd(-quotient, divisor, hi) + lo;
        (hi, _) = Round64(quotient, rest / divisor);
        return hi;
    }

    /// <summary>A number held as the sum of two doubles, rounded to 64 binary digits, the halfway case to the even one.</summary>
    static (double Hi, double Lo) Round64(double hi, double lo)
    {
        var sum = hi + lo;
        var part = sum - hi;
        (hi, lo) = (sum, hi - (sum - part) + (lo - part));
        if (lo == 0 || !double.IsFinite(hi))
            return (hi, lo);
        var exponent = Math.ILogB(hi);
        if (Math.Abs(hi) == Math.ScaleB(1.0, exponent) && Math.Sign(lo) != Math.Sign(hi))
            exponent--;
        var unit = Math.ScaleB(1.0, exponent - 63);
        var kept = Math.Round(lo / unit, MidpointRounding.ToEven) * unit;
        sum = hi + kept;
        return (sum, kept - (sum - hi));
    }
}
