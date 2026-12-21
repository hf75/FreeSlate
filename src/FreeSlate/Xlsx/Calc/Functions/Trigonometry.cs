namespace FreeSlate.Xlsx.Calc;

// Angles: sines, cosines and their kin, the hyperbolic ones, degrees and radians.
static partial class Functions
{
    static void RegisterTrigonometry()
    {
        // The processor's sine, cosine and tangent (see Extended.Circular), none from 2^27 on (measured: SIN(2^27-2^-26)
        // is a number, SIN(2^27) #NUM!). The others are one over them, as Excel divides.
        Set("SIN", static (ref Args a) => Circular(a.Number(0), 0));
        Set("COS", static (ref Args a) => Circular(a.Number(0), 1));
        Set("TAN", static (ref Args a) => Circular(a.Number(0), 2));
        Set("COT", static (ref Args a) => OneOver(Circular(a.Number(0), 2)));
        Set("CSC", static (ref Args a) => OneOver(Circular(a.Number(0), 0)));
        Set("SEC", static (ref Args a) => OneOver(Circular(a.Number(0), 1)));

        Set("ATAN", static (ref Args a) => Extended.Atan(a.Number(0)));
        Set("ASIN", static (ref Args a) => ArcSine(a.Number(0)));
        // π/2 less the arc sine, as Excel subtracts (measured: ACOS(-1+2^-53) is π).
        Set("ACOS", static (ref Args a) => Arithmetic.Subtract(Math.PI / 2, ArcSine(a.Number(0))));
        // The arc tangent of one over the number, below zero π more (measured: ACOT(-1E300) is π); 0 has π/2, but a
        // number too small to divide by none (ACOT(EXP(-740)) is #DIV/0!).
        Set("ACOT", static (ref Args a) =>
        {
            var x = a.Number(0);
            if (x == 0)
                return Math.PI / 2;
            if (Arithmetic.TooSmall(x))
                return Value.DivisionByZero;
            var angle = Extended.Atan(Arithmetic.Divide(1, x));
            return x < 0 ? Arithmetic.Add(Math.PI, angle) : angle;
        });
        Set("ATAN2", static (ref Args a) => ArcTangent(a.Number(0), a.Number(1)));

        Set("SINH", static (ref Args a) => HyperbolicSine(a.Number(0)));
        Set("COSH", static (ref Args a) => HyperbolicCosine(a.Number(0)));
        Set("TANH", static (ref Args a) => HyperbolicTangent(a.Number(0)));
        Set("COTH", static (ref Args a) => OneOver(HyperbolicTangent(a.Number(0))));
        // Where the sine or cosine is too large for a number, one over it is 0 (measured: CSCH(710) and SECH(-710) are 0).
        Set("CSCH", static (ref Args a) => OneOver(HyperbolicSine(a.Number(0))));
        Set("SECH", static (ref Args a) => OneOver(HyperbolicCosine(a.Number(0))));
        Set("ASINH", static (ref Args a) => HyperbolicArcSine(a.Number(0)));
        Set("ACOSH", static (ref Args a) => HyperbolicArcCosine(a.Number(0)));
        Set("ATANH", static (ref Args a) => HyperbolicArcTangent(a.Number(0)));
        Set("ACOTH", static (ref Args a) => HyperbolicArcCotangent(a.Number(0)));

        // A product with 180/π and π/180 as doubles (measured: DEGREES(1E307) is #NUM!, RADIANS(2^-1022) is 0).
        Set("DEGREES", static (ref Args a) => Arithmetic.Multiply(a.Number(0), 57.29577951308232));
        Set("RADIANS", static (ref Args a) => Arithmetic.Multiply(a.Number(0), 0.017453292519943295));
        Set("SQRTPI", static (ref Args a) =>
        {
            var x = a.Number(0);
            return x < 0 ? Value.BadNumber : Math.Sqrt(Arithmetic.Multiply(x, Math.PI));
        });
    }

    /// <summary>The sine (0), cosine (1) or tangent (2); not a number from 2^27 in size on.</summary>
    static double Circular(double x, int which) => Math.Abs(x) < 134217728 ? Extended.Circular(x, which) : double.NaN;

    /// <summary>One over a number, as Excel divides: #DIV/0! for numbers too small to divide by, 0 for an infinite one.</summary>
    static Value OneOver(double number) =>
        double.IsNaN(number) ? Value.BadNumber : Arithmetic.TooSmall(number) ? Value.DivisionByZero : Arithmetic.Divide(1, number);

    /// <summary>
    /// The arc sine as the arc tangent of x / √((1 - x)(1 + x)), the factors formed as 1 - x and 2 - (1 - x), and each
    /// step as Excel calculates (measured with 2,263 arguments, 60 of them from 1 - 2^-53 down by steps of 2^-53).
    /// </summary>
    static double ArcSine(double x)
    {
        if (!(Math.Abs(x) <= 1))
            return double.NaN;
        var y = Arithmetic.Subtract(1, x);
        var product = Arithmetic.Multiply(y, Arithmetic.Subtract(2, y));
        return product == 0 ? Math.CopySign(Math.PI / 2, x) : Extended.Atan(Arithmetic.Divide(x, Extended.Sqrt(product)));
    }

    /// <summary>
    /// ATAN2: the arc tangent of y / x, π more or less to the left of the vertical axis (measured with 3,362 pairs).
    /// Where x is nothing the angle is a quarter turn by the sign of y, where both are nothing there is none, and where
    /// the quotient is too large for a number neither (ATAN2(1E-300,1E300) is #NUM!).
    /// </summary>
    static Value ArcTangent(double x, double y)
    {
        if (Arithmetic.IsNothing(x))
            return Arithmetic.IsNothing(y) ? Value.DivisionByZero : Math.CopySign(Math.PI / 2, y);
        var quotient = Arithmetic.Divide(y, x);
        if (!double.IsFinite(quotient))
            return Value.BadNumber;
        var angle = Extended.Atan(quotient);
        return x > 0 ? angle : y >= 0 ? Arithmetic.Add(angle, Math.PI) : Arithmetic.Subtract(angle, Math.PI);
    }

    /// <summary>
    /// The hyperbolic sine: half the difference of the processor's powers of e (measured with 2,320 arguments from 1 in
    /// size on), below 1 in size half the difference of e^x - 1 and e^-x - 1, each rounded twice, which is Excel's in
    /// most of the last digits but not all; infinite where it is too large for a number.
    /// </summary>
    static double HyperbolicSine(double x) => Math.Abs(x) >= 1
        ? Arithmetic.Divide(Arithmetic.Subtract(Extended.Exp(x), Extended.Exp(-x)), 2)
        : Arithmetic.Divide(Arithmetic.Subtract(Extended.ExpMinusOne(x), Extended.ExpMinusOne(-x)), 2);

    /// <summary>The hyperbolic cosine: half the sum of the processor's powers of e (measured with 2,500 arguments).</summary>
    static double HyperbolicCosine(double x) => Arithmetic.Divide(Arithmetic.Add(Extended.Exp(x), Extended.Exp(-x)), 2);

    /// <summary>
    /// The hyperbolic tangent: sine over cosine, 1 in size where they are too large for numbers (measured: TANH(19) is 1
    /// as the quotient is from there on, TANH(1000) is 1).
    /// </summary>
    static double HyperbolicTangent(double x) =>
        Math.Abs(x) >= 20 ? Math.CopySign(1, x) : Arithmetic.Divide(HyperbolicSine(x), HyperbolicCosine(x));

    /// <summary>
    /// The arc sines and cosines are the logarithm of x + √(x² ± 1), each step as Excel calculates (measured: ASINH(1E154)
    /// is a number, ASINH(1E155) #NUM! as the square is too large; ASINH(1E-300) is 0).
    /// </summary>
    static double HyperbolicArcSine(double x)
    {
        var size = Math.Abs(x);
        var value = Logarithm(Arithmetic.Add(size, Extended.Sqrt(Arithmetic.Add(Arithmetic.Multiply(size, size), 1))));
        return x < 0 ? -value : value;
    }

    static double HyperbolicArcCosine(double x) => x < 1
        ? double.NaN
        : Logarithm(Arithmetic.Add(x, Extended.Sqrt(Arithmetic.Subtract(Arithmetic.Multiply(x, x), 1))));

    /// <summary>
    /// The hyperbolic arc tangent: half the logarithm of (1 + x) / (1 - x), and below 1.0288015E-4 in size the series
    /// x + x³/3 + x⁵/5 + … until a term no longer changes the sum (measured: ATANH(EXP(-740)) is the number itself; the
    /// series holds up to 1.028801E-4 and the logarithm from 1.028802E-4).
    /// </summary>
    static double HyperbolicArcTangent(double x)
    {
        if (!(Math.Abs(x) < 1))
            return double.NaN;
        if (Math.Abs(x) >= 1.0288015E-4)
            return Arithmetic.Divide(Logarithm(Arithmetic.Divide(Arithmetic.Add(1, x), Arithmetic.Subtract(1, x))), 2);
        var (sum, power, square) = (x, x, Arithmetic.Multiply(x, x));
        for (var n = 3; ; n += 2)
        {
            power = Arithmetic.Multiply(power, square);
            var next = Arithmetic.Add(sum, Arithmetic.Divide(power, n));
            if (next == sum)
                return sum;
            sum = next;
        }
    }

    /// <summary>
    /// The hyperbolic arc cotangent: half the logarithm of (x + 1) / (x - 1), and from 3.69662725 on the series 1/x +
    /// 1/(3x³) + 1/(5x⁵) + … until a term no longer changes the sum; below zero that of the number's size, negated
    /// (measured: ACOTH(1E300) is 1E-300, ACOTH(2^1023) is 0; the logarithm holds up to 3.69662724 and the series from
    /// 3.69662726).
    /// </summary>
    static double HyperbolicArcCotangent(double x)
    {
        var size = Math.Abs(x);
        if (!(size > 1))
            return double.NaN;
        var value = size < 3.69662725 ? Arithmetic.Divide(Logarithm(Arithmetic.Divide(Arithmetic.Add(size, 1), Arithmetic.Subtract(size, 1))), 2) : 0;
        if (size >= 3.69662725)
        {
            var (power, square) = (size, Arithmetic.Multiply(size, size));
            for (var n = 1; ; n += 2)
            {
                var next = Arithmetic.Add(value, double.IsFinite(power) ? Arithmetic.Divide(1, Arithmetic.Multiply(n, power)) : 0);
                if (next == value)
                    break;
                value = next;
                // The powers grow until they are too large for a number; the terms are 0 from there on.
                var raised = power * square;
                power = double.IsFinite(raised) ? Arithmetic.Multiply(power, square) : raised;
            }
        }
        return x < 0 ? -value : value;
    }

    /// <summary>The natural logarithm inside the hyperbolic arc functions (see Extended.Log); none of an infinite number.</summary>
    static double Logarithm(double v) => double.IsFinite(v) ? Extended.Log(v) : double.NaN;
}
