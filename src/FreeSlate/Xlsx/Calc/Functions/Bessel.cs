namespace FreeSlate.Xlsx.Calc;

// The Bessel functions. Excel's answers are not the true values but approximations good to about eight digits
// (measured: BESSELJ(0,0) is 1.00000000283141), and the last digits tell which: for I and K the polynomials of
// Abramowitz and Stegun, Handbook of Mathematical Functions, 9.8.1 to 9.8.8; for J and Y quotients of polynomials in x²
// below 8, and Hankel's asymptotic form with polynomials in (8/x)² from there on. They are tables of coefficients here,
// each from the highest power down to the constant. The orders from 2 on follow from the orders 0 and 1 by recurrence.
static partial class Functions
{
    static void RegisterBessel()
    {
        Set("BESSELI", static (ref Args a) => BesselOf(ref a, 'I'));
        Set("BESSELJ", static (ref Args a) => BesselOf(ref a, 'J'));
        Set("BESSELK", static (ref Args a) => BesselOf(ref a, 'K'));
        Set("BESSELY", static (ref Args a) => BesselOf(ref a, 'Y'));
    }

    /// <summary>
    /// The order is cut toward zero; a negative one is #NUM! even where it cuts to 0, and so is one beyond ten million
    /// (measured: BESSELJ(1.5,1.9999999) is BESSELJ(1.5,1), BESSELJ(1.5,-1E-300) and BESSELJ(1.5,10000001) #NUM!,
    /// BESSELJ(1.5,10000000.5) 0, for all four functions). J and Y give #NUM! from |x| = 2^27 on (measured:
    /// BESSELJ(134217727,0) is a number, BESSELJ(134217728,0) #NUM!), Y and K for x ≤ 0. A result too large is #NUM!,
    /// one too small 0.
    /// </summary>
    static Value BesselOf(ref Args a, char kind)
    {
        const double mostOrder = 10000000;
        var (x, order) = (a.Number(0), a.Number(1));
        if (a.Failed)
            return a.Failure;
        if (order < 0 || order >= mostOrder + 1)
            return Value.BadNumber;
        if (kind is 'J' or 'Y' && Math.Abs(x) >= 134217728 || kind is 'Y' or 'K' && x <= 0)
            return Value.BadNumber;
        var result = Bessel.Of(kind, (int)order, x);
        if (!double.IsFinite(result))
            return Value.BadNumber;
        return Arithmetic.TooSmall(result) ? 0 : result;
    }
}

/// <summary>J, Y, I and K of whole orders, to the digits Excel has.</summary>
static class Bessel
{
    /// <summary>A function of the kind J, Y, I or K at x; Y and K have none at zero and below.</summary>
    public static double Of(char kind, int order, double x)
    {
        // J and I are even in x for an even order and odd for an odd one.
        var size = Math.Abs(x);
        var result = kind switch
        {
            'J' when order < 2 || size > order => Upward(order, size, First(J0, J1, order, size, false), -1),
            'J' => size == 0 ? 0 : JFromAbove(order, size),
            'Y' => Upward(order, x, First(Y0, Y1, order, x, true), -1),
            'I' when order < 2 => Growing(order, size),
            'I' => size == 0 ? 0 : IFromAbove(order, size),
            _ => Upward(order, x, (Decaying(0, x), order == 0 ? 0 : Decaying(1, x)), 1),
        };
        return x < 0 && int.IsOddInteger(order) ? -result : result;
    }

    /// <summary>A polynomial of the coefficients from the highest power down to the constant.</summary>
    static double Polynomial(double[] coefficients, double x)
    {
        var sum = coefficients[0];
        for (var i = 1; i < coefficients.Length; i++)
            sum = sum * x + coefficients[i];
        return sum;
    }

    // ---------------------------------------------------------------------------------------------------------
    // The orders 0 and 1 of J and Y

    /// <summary>
    /// What an order of J or Y is worked out from: the quotient below 8, and P and Q of Hankel's form beyond, whose wave
    /// is behind x by <paramref name="Phase"/>.
    /// </summary>
    sealed record Wave(int Order, double Phase, double[] Over, double[] Under, double[] P, double[] Q);

    // 2/π, π/4 and 3π/4 to the nine or ten digits Excel has of them (measured: BESSELY(1E-300,1) is
    // -6.366197719999999E+299, which is -0.636619772/x).
    const double TwoOverPi = 0.636619772;
    const double QuarterPi = 0.785398164;
    const double ThreeQuarterPi = 2.356194491;

    // P and Q belong to the order and should be the same for J and Y. Excel's J0 has two digits of one coefficient of P
    // the other way round than its Y0, 8267 for 8627 (measured: BESSELJ(8,0) is 0.17165080731769355), and one digit of Q
    // otherwise.
    static readonly Wave J0 = new(0, QuarterPi,
        Over: [-184.9052456, 77392.33017, -11214424.18, 651619640.7, -13362590354, 57568490574],
        Under: [1, 267.8532712, 59272.64853, 9494680.718, 1029532985, 57568490411],
        P: [2.093887211e-7, -2.073370639e-6, 2.734510407e-5, -1.098628267e-3, 1],
        Q: [-9.34935152e-8, 7.621095161e-7, -6.911147651e-6, 1.430488765e-4, -1.562499995e-2]);

    // Excel's P of J1 has the coefficient of the square a second time and the ones after it a power too high (measured:
    // BESSELJ(8,1) is 0.2346283865070744, where the true value is 0.23463634685391462); that of Y1 is right.
    static readonly Wave J1 = new(1, ThreeQuarterPi,
        Over: [-30.16036606, 15704.4826, -2972611.439, 242396853.1, -7895059235, 72362614232],
        Under: [1, 376.9991397, 99447.43394, 18583304.74, 2300535178, 144725228442],
        P: [-2.40337019e-7, 2.457520174e-6, -3.516396496e-5, -3.516396496e-5, 1.83105e-3, 1],
        Q: [1.05787412e-7, -8.8228987e-7, 8.449199096e-6, -2.002690873e-4, 0.04687499995]);

    static readonly Wave Y0 = new(0, QuarterPi,
        Over: [228.4622733, -86327.92757, 10879881.29, -512359803.6, 7062834065, -2957821389],
        Under: [1, 226.1030244, 47447.2647, 7189466.438, 745249964.8, 40076544269],
        P: [2.093887211e-7, -2.073370639e-6, 2.734510407e-5, -1.098628627e-3, 1],
        Q: [-9.34945152e-8, 7.621095161e-7, -6.911147651e-6, 1.430488765e-4, -1.562499995e-2]);

    static readonly Wave Y1 = new(1, ThreeQuarterPi,
        Over: [8511.937935, -4237922.726, 734926455.1, -51534381390, 1275274390000, -4900604943000],
        Under: [1, 354.9632885, 102042.605, 22459040.02, 3733650367, 424441966400, 24995805700000],
        P: [-2.40337019e-7, 2.457520174e-6, -3.516396496e-5, 1.83105e-3, 1],
        Q: J1.Q);

    /// <summary>The orders 0 and 1 of J (or of Y, <paramref name="second"/>) at x; the order 1 only where it is asked for.</summary>
    static (double Zeroth, double First) First(Wave zeroth, Wave first, int order, double x, bool second) =>
        (At(zeroth, x, second), order == 0 ? 0 : At(first, x, second));

    static double At(Wave wave, double x, bool second)
    {
        if (x >= 8)
            return Far(wave, x, second);
        var square = x * x;
        var power = wave.Order == 0 ? 1 : x;
        var near = power * Polynomial(wave.Over, square) / Polynomial(wave.Under, square);
        if (!second)
            return near;
        // Y has 2/π·ln x times J of the order besides, and that of order 1 less 2/(πx); the logarithm goes with J first
        // (measured: BESSELY(1.5,0) is 0.382448924765029).
        var logarithm = At(wave.Order == 0 ? J0 : J1, x, false) * ComplexMath.Log(x);
        return near + TwoOverPi * (wave.Order == 0 ? logarithm : logarithm - 1 / x);
    }

    /// <summary>
    /// Hankel's form: √(2/(πx))·(P·cos χ − 8/x·Q·sin χ) for J and √(2/(πx))·(P·sin χ + 8/x·Q·cos χ) for Y, with χ the x
    /// less the phase, P and Q polynomials in (8/x)². Sine and cosine take the argument less multiples of the
    /// processor's π, as in the complex functions (measured: BESSELJ(100000000,0) is 3.206029583939846E-05; with the
    /// true π the last five digits differ).
    /// </summary>
    static double Far(Wave wave, double x, bool second)
    {
        var eighth = 8 / x;
        var square = eighth * eighth;
        var (sine, cosine) = (ComplexMath.Sin(x - wave.Phase), ComplexMath.Cos(x - wave.Phase));
        var (along, across) = second ? (sine, -cosine) : (cosine, sine);
        return Math.Sqrt(TwoOverPi / x) * (along * Polynomial(wave.P, square) - eighth * across * Polynomial(wave.Q, square));
    }

    // ---------------------------------------------------------------------------------------------------------
    // The orders 0 and 1 of I and K: Abramowitz and Stegun 9.8.1 to 9.8.4 and 9.8.5 to 9.8.8, two for each order, the
    // first near zero

    static readonly double[][] INear =
    [
        [0.0045813, 0.0360768, 0.2659732, 1.2067492, 3.0899424, 3.5156229, 1],
        [0.00032411, 0.00301532, 0.02658733, 0.15084934, 0.51498869, 0.87890594, 0.5],
    ];

    static readonly double[][] IFar =
    [
        [0.00392377, -0.01647633, 0.02635537, -0.02057706, 0.00916281, -0.00157565, 0.00225319, 0.01328592, 0.39894228],
        [-0.00420059, 0.01787654, -0.02895312, 0.02282967, -0.01031555, 0.00163801, -0.00362018, -0.03988024, 0.39894228],
    ];

    static readonly double[][] KNear =
    [
        [0.0000074, 0.0001075, 0.00262698, 0.0348859, 0.23069756, 0.4227842, -0.57721566],
        [-0.00004686, -0.00110404, -0.01919402, -0.18156897, -0.67278579, 0.15443144, 1],
    ];

    static readonly double[][] KFar =
    [
        [0.00053208, -0.0025154, 0.00587872, -0.01062446, 0.02189568, -0.07832358, 1.25331414],
        [-0.00068245, 0.00325614, -0.00780353, 0.01504268, -0.0365562, 0.23498619, 1.25331414],
    ];

    /// <summary>I of order 0 or 1 for x ≥ 0: x^order times a polynomial in (x/3.75)² below 3.75, e^x/√x times one in 3.75/x beyond.</summary>
    static double Growing(int order, double x)
    {
        const double seam = 3.75;
        if (x >= seam)
            return ComplexMath.Exp(x) / Math.Sqrt(x) * Polynomial(IFar[order], seam / x);
        var part = x / seam;
        var series = Polynomial(INear[order], part * part);
        return order == 0 ? series : x * series;
    }

    /// <summary>
    /// K of order 0 or 1 for x > 0: up to 2 the logarithm of x/2 times I, taken away for order 0 and added for order 1,
    /// and x^−order times a polynomial in (x/2)²; e^−x/√x times one in 2/x beyond.
    /// </summary>
    static double Decaying(int order, double x)
    {
        if (x > 2)
            return ComplexMath.Exp(-x) / Math.Sqrt(x) * Polynomial(KFar[order], 2 / x);
        var logarithm = ComplexMath.Log(x / 2) * Growing(order, x);
        var series = Polynomial(KNear[order], x * x / 4);
        return order == 0 ? series - logarithm : logarithm + 1 / x * series;
    }

    // ---------------------------------------------------------------------------------------------------------
    // The higher orders, by what three neighbours have to do with each other: the outer two of J or Y add up to 2k/x
    // times the middle one, those of I and of K are that far apart.

    /// <summary>
    /// From the orders 0 and 1 up to the one asked for, f(k + 1) = 2k/x·f(k) ∓ f(k − 1), the sign −1 for J and Y, 1 for K.
    /// Y and K grow with the order, and J does not fall yet as long as the order is below x, so that no digits are lost.
    /// </summary>
    static double Upward(int order, double x, (double Zeroth, double First) start, int sign)
    {
        var (before, here) = start;
        if (order == 0)
            return before;
        var slope = 2 / x;
        for (var k = 1; k < order && double.IsFinite(here); k++)
            (before, here) = (here, k * slope * here + sign * before);
        return here;
    }

    /// <summary>
    /// From an order far above down to 0, f(k − 1) = 2k/x·f(k) ∓ f(k + 1), the sign −1 for J, 1 for I: J. C. P. Miller's way
    /// for functions that fall with the order. It begins with a 0 and a 1 where both are next to nothing, and every
    /// order comes out too large by one and the same factor, which follows from the order 0 or from the sum of the even
    /// orders. The numbers are kept below 1E10, all of them made smaller together (measured, like the order it starts
    /// from: one of n + √(160n) misses 133 of 468 answers of BESSELJ).
    /// </summary>
    static (double Asked, double Zeroth, double Evens) Downward(int order, int start, double x, int sign)
    {
        const double large = 1e10, smaller = 1e-10;
        var slope = 2 / x;
        var (above, here, asked, evens) = (0.0, 1.0, 0.0, 0.0);
        for (var k = start - 1; k >= 0; k--)
        {
            (above, here) = (here, (k + 1) * slope * here + sign * above);
            if (Math.Abs(here) > large)
                (above, here, asked, evens) = (above * smaller, here * smaller, asked * smaller, evens * smaller);
            if (k == order)
                asked = here;
            if (int.IsEvenInteger(k))
                evens += here;
        }
        return (asked, here, evens);
    }

    /// <summary>How far above the order the way down starts for it to have come right by there.</summary>
    static int Margin(int order) => (int)Math.Sqrt(40.0 * order);

    /// <summary>J of an order from 2 on that x does not exceed: J(0) + 2·(J(2) + J(4) + …) is 1.</summary>
    static double JFromAbove(int order, double x)
    {
        var (asked, zeroth, evens) = Downward(order, (order + Margin(order)) / 2 * 2, x, -1);
        return asked / (2 * evens - zeroth);
    }

    /// <summary>I of an order from 2 on, by the order 0, which is known.</summary>
    static double IFromAbove(int order, double x)
    {
        var (asked, zeroth, _) = Downward(order, 2 * (order + Margin(order)), x, 1);
        return asked * (Growing(0, x) / zeroth);
    }
}
