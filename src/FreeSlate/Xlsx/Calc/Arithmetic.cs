namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// The four operations as Excel calculates them. Excel forms each result in 64 binary digits and then stores it in the
/// 53 a number has, and the two roundings together are not always the one rounding a processor does today: a result
/// that the first rounding puts exactly in the middle between two numbers goes to the even one of them, whichever side
/// of the middle it really lay on. That happens to one result in two thousand, and it shows:
/// 1/1.99999999999999 is 0.5000000000000024 in Excel, where the plain division gives 0.5000000000000026. Measured
/// with sums, differences, products and quotients made for it; all of them came out this way.
/// </summary>
static class Arithmetic
{
    public static double Add(double a, double b)
    {
        var sum = a + b;
        // What the sum lacks of the true value, exactly.
        var part = sum - a;
        var rest = a - (sum - part) + (b - part);
        return rest == 0 ? sum : Twice(sum, rest);
    }

    public static double Subtract(double a, double b) => Add(a, -b);

    /// <summary>The smallest normal number: a product, a quotient or a power nearer to zero is zero to Excel.</summary>
    public const double Smallest = 2.2250738585072014E-308;

    /// <summary>Whether a number is too near to zero to divide by: one over it is no number to Excel.</summary>
    public static bool TooSmall(double number) => number is > -Smallest and < Smallest;

    /// <summary>
    /// Whether a number counts as nothing where Excel asks if there is one at all: zero, and the positive numbers below
    /// two to the power of -1026, whose upper sixteen binary digits are all zero. Such a number is FALSE as a
    /// condition, has no sign and stays as it is under a minus sign (measured: IF(EXP(-711),1,2) is 1 and
    /// IF(EXP(-715),1,2) is 2). The negative numbers that small are numbers like any other.
    /// </summary>
    public static bool IsNothing(double number) => number == 0 || BitConverter.DoubleToUInt64Bits(number) >> 48 == 0;

    /// <summary>
    /// How far below a whole number a number may lie and still be that number to the functions that have taken whole
    /// numbers since Excel's early days (measured with DATE's day: 1.99999976148 is 2 and 1.99999976146 is 1, and the
    /// same distance holds at 1, 4, 31, 1025 and 20000).
    /// </summary>
    const double Slack = 2.3853E-7;

    /// <summary>
    /// A number as the whole number those functions read: the next lower one, but a number just below a whole number
    /// is that number. Below zero the distance is half as large (-0.000000119 is 0, -0.00000012 is -1).
    /// </summary>
    public static double Near(double number) => number >= 0 ? Math.Floor(number + Slack) : -Math.Ceiling(-number - Slack / 2);

    /// <summary>The same toward zero, as ROUND reads its count of places: -0.9999998 is -1, -0.9999997 is 0.</summary>
    public static double NearCut(double number) => number >= 0 ? Math.Floor(number + Slack) : -Math.Floor(-number + Slack);

    public static double Multiply(double a, double b)
    {
        var product = a * b;
        if (product is > -Smallest and < Smallest)
            return 0;
        var rest = Math.FusedMultiplyAdd(a, b, -product);
        return rest == 0 ? product : Twice(product, rest);
    }

    public static double Divide(double a, double b)
    {
        var quotient = a / b;
        if (quotient is > -Smallest and < Smallest)
            return 0;
        if (!double.IsFinite(quotient))
            return quotient;
        // What is left of the dividend is exact; over the divisor it is what the quotient lacks, near enough.
        var rest = Math.FusedMultiplyAdd(-quotient, b, a) / b;
        return rest == 0 ? quotient : Twice(quotient, rest);
    }

    /// <summary>
    /// A result rounded twice: <paramref name="result"/> is the nearest number to the true value, and
    /// <paramref name="rest"/> what the true value has more than it. Where the true value lies within a 2048th of a
    /// half step from the middle between the result and its neighbour, 64 digits hold the middle itself, and the middle
    /// goes to the one of the two numbers whose last digit is zero.
    /// </summary>
    static double Twice(double result, double rest)
    {
        // Numbers too small to have all their digits have none Excel shows, and none to round twice.
        if (!double.IsFinite(result) || !double.IsFinite(rest) || Math.Abs(result) < 1E-290)
            return result;
        var next = rest > 0 ? Math.BitIncrement(result) : Math.BitDecrement(result);
        if (!double.IsFinite(next))
            return result;
        var half = Math.Abs(next - result) * 0.5;
        if (Math.Abs(rest) < half - half * (1.0 / 2048))
            return result;
        return (BitConverter.DoubleToInt64Bits(result) & 1) == 0 ? result : next;
    }
}
