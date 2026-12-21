namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// Logarithm, exponential and power as Excel's financial functions calculate with them. Excel's own LN and EXP find
/// their result in 64 binary digits and then store it in the 53 of a number, rounded twice like the four operations
/// (<see cref="Arithmetic"/>): measured, LN(2.1144) is 0.7487710843079423, where the number nearest to the true value
/// ends in 424 and the true value lies a hair's breadth below the middle between the two. Here the value is found to
/// about 106 digits as the sum of two numbers ("double-double": Dekker's and Knuth's exact sums and products) and
/// rounded that way. Only plain operations and the fused multiply-add are used, so the digits are the same on every
/// platform.
/// </summary>
static class FinanceMath
{
    /// <summary>The natural logarithm of a positive number as Excel's LN gives it.</summary>
    public static double Ln(double x)
    {
        if (!(x > 0) || !double.IsFinite(x))
            return x == 0 ? double.NegativeInfinity : double.IsPositiveInfinity(x) ? x : double.NaN;
        var (hi, lo) = LogPair(x);
        return Twice(hi, lo);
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
        var (hi, lo) = ExpPair(x);
        return Twice(hi, lo);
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
    /// whose rules these are, with LN and EXP as Excel has them).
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
        else if (y == Math.Floor(y) && y <= 9007199254740992.0)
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

    /// <summary>A value held as hi + lo, rounded as x87 stores it: to 64 binary digits, then to 53.</summary>
    static double Twice(double hi, double lo)
    {
        if (!double.IsFinite(hi) || lo == 0 || Math.Abs(hi) < 1E-290)
            return hi;
        var next = lo > 0 ? Math.BitIncrement(hi) : Math.BitDecrement(hi);
        var half = Math.Abs(next - hi) * 0.5;
        // Within the last of the 64 digits from the middle, the first rounding puts it in the middle and the second goes to the even neighbour.
        if (Math.Abs(lo) < half - half * (1.0 / 2048))
            return hi;
        return (BitConverter.DoubleToInt64Bits(hi) & 1) == 0 ? hi : next;
    }

    // ln 2 to 106 digits.
    const double Ln2Hi = 0.6931471805599453, Ln2Lo = 2.3190468138462996e-17;

    /// <summary>
    /// The logarithm of a positive finite number as a double-double: x = m * 2^e with m between the square roots of
    /// 1/2 and 2, ln m = 2 atanh((m - 1) / (m + 1)) by its series, which gains five digits a term.
    /// </summary>
    static (double Hi, double Lo) LogPair(double x)
    {
        var e = Math.ILogB(x);
        var m = Math.ScaleB(x, -e);
        if (m > 1.4142135623730951)
        {
            m *= 0.5;
            e++;
        }
        var s = Div((m - 1, 0), TwoSum(m, 1));
        var s2 = Mul(s, s);
        var term = s;
        var sum = s;
        for (var k = 3; k < 200; k += 2)
        {
            term = Mul(term, s2);
            var add = Div(term, (k, 0));
            sum = Add(sum, add);
            if (add.Hi == 0 || Math.Abs(add.Hi) < 1e-36 * Math.Abs(sum.Hi))
                break;
        }
        sum = (sum.Hi * 2, sum.Lo * 2);
        return Add(sum, Mul((Ln2Hi, Ln2Lo), (e, 0)));
    }

    /// <summary>
    /// e to a power as a double-double: x = k ln 2 + r, e^r from its Taylor series on r / 1024 and squared ten times,
    /// times 2^k.
    /// </summary>
    static (double Hi, double Lo) ExpPair(double x)
    {
        var k = Math.Round(x / Ln2Hi);
        var r = Add((x, 0), Mul((Ln2Hi, Ln2Lo), (-k, 0)));
        r = (Math.ScaleB(r.Hi, -10), Math.ScaleB(r.Lo, -10));
        var sum = (Hi: 1.0, Lo: 0.0);
        var term = (Hi: 1.0, Lo: 0.0);
        for (var i = 1; i < 30; i++)
        {
            term = Div(Mul(term, r), (i, 0));
            sum = Add(sum, term);
            if (Math.Abs(term.Hi) < 1e-36)
                break;
        }
        for (var i = 0; i < 10; i++)
            sum = Mul(sum, sum);
        // Scaled in two steps, so that a power near the largest number does not overflow on the way.
        var half = (int)k / 2;
        var scale = Math.ScaleB(1.0, half);
        var rest = Math.ScaleB(1.0, (int)k - half);
        return (sum.Hi * scale * rest, sum.Lo * scale * rest);
    }

    static (double Hi, double Lo) TwoSum(double a, double b)
    {
        var s = a + b;
        var bb = s - a;
        return (s, (a - (s - bb)) + (b - bb));
    }

    static (double Hi, double Lo) Quick(double a, double b)
    {
        var s = a + b;
        return (s, b - (s - a));
    }

    static (double Hi, double Lo) Add((double Hi, double Lo) a, (double Hi, double Lo) b)
    {
        var s = TwoSum(a.Hi, b.Hi);
        var t = TwoSum(a.Lo, b.Lo);
        var u = Quick(s.Hi, s.Lo + t.Hi);
        return Quick(u.Hi, u.Lo + t.Lo);
    }

    static (double Hi, double Lo) Mul((double Hi, double Lo) a, (double Hi, double Lo) b)
    {
        var p = a.Hi * b.Hi;
        var e = Math.FusedMultiplyAdd(a.Hi, b.Hi, -p);
        e += a.Hi * b.Lo + a.Lo * b.Hi;
        return Quick(p, e);
    }

    static (double Hi, double Lo) Div((double Hi, double Lo) a, (double Hi, double Lo) b)
    {
        var q1 = a.Hi / b.Hi;
        var r = Add(a, Mul(b, (-q1, 0)));
        var q2 = r.Hi / b.Hi;
        r = Add(r, Mul(b, (-q2, 0)));
        var q3 = r.Hi / b.Hi;
        return Add(Quick(q1, q2), (q3, 0));
    }
}
