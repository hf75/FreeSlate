namespace FreeSlate.Xlsx.Calc;

/// <summary>The special functions the distributions are built on: the gamma function and its logarithm, the error
/// functions, the normal distribution and its inverse, the regularized incomplete gamma and beta functions. Pure
/// numerics on doubles; what Excel does around them (arguments, limits, errors) lives with the functions.</summary>
static class SpecialMath
{
    /// <summary>ln √(2π).</summary>
    public const double LnSqrt2Pi = 0.9189385332046727417803297;
    /// <summary>1/√(2π).</summary>
    public const double InvSqrt2Pi = 0.398942280401432677939946;
    /// <summary>√(2π).</summary>
    public const double Sqrt2Pi = 2.5066282746310005024157652;
    const double Epsilon = 2.220446049250313E-16;

    /// <summary>A result nearer to zero than the smallest number is zero to Excel; NaN and the infinities stay, the
    /// caller makes them #NUM!.</summary>
    public static double Flush(double x) => x is > -Arithmetic.Smallest and < Arithmetic.Smallest ? 0 : x;

    // ---------------------------------------------------------------------------------------------------------
    // Polynomials and continued fractions

    /// <summary>A polynomial of the coefficients from the highest power down to the constant.</summary>
    public static double Polynomial(double[] coefficients, double x)
    {
        var sum = coefficients[0];
        for (var i = 1; i < coefficients.Length; i++)
            sum = sum * x + coefficients[i];
        return sum;
    }

    /// <summary>One such polynomial over another.</summary>
    static double Quotient(double[] over, double[] under, double x) => Polynomial(over, x) / Polynomial(under, x);

    /// <summary>
    /// The continued fraction 1/(b₀ + a₁/(b₁ + a₂/(b₂ + …))) from b₀ and the pairs aₙ, bₙ by their number. It is worked
    /// out from the front (W. J. Lentz, Applied Optics 15, 1976): of the numerators and denominators of its convergents,
    /// which run out of range, only the quotients of neighbours are kept, each of which follows from the one before; the
    /// two together are what a step changes the value by. Done once two steps in a row change nothing.
    /// </summary>
    static Twin Fraction(Twin first, Func<int, (Twin Over, Twin Under)> pair)
    {
        const double tiny = 1e-300;
        static Twin NotZero(Twin x) => Math.Abs(x.Hi) < tiny ? tiny : x;

        // numerator over the one before, and the denominator before over the denominator
        Twin up = 1, down = 1 / NotZero(first);
        var value = down;
        var still = 0;
        for (var n = 1; n < MostSteps && still < 2; n++)
        {
            var (over, under) = pair(n);
            // the numerator before the first is 0
            up = NotZero(n == 1 ? under : under + over / up);
            down = 1 / NotZero(under + over * down);
            var change = up * down;
            value *= change;
            still = Math.Abs(change.Hi - 1) <= Negligible ? still + 1 : 0;
        }
        return value;
    }

    /// <summary>The steps after which a series or a continued fraction is given up, and the part of its value a step may
    /// add without being heard: less than the last digit.</summary>
    const int MostSteps = 100000000;
    const double Negligible = 1e-17;

    // ---------------------------------------------------------------------------------------------------------
    // The logarithm of the gamma function

    /// <summary>ln Γ(x) for x &gt; 0. Up to 12 by the quotients W. J. Cody and K. E. Hillstrom found for it around 1, 2 and 4
    /// (Mathematics of Computation 21, 1967; with the coefficients of netlib's specfun); above, Stirling's series with
    /// Cody's coefficients, summed as (x − ½)·ln x − x + ln √(2π) + series, the arrangement Excel's GAMMALN shows to the
    /// last digit (measured: 1880 of 1881 values above 12, the other one ulp away). Below 12 Excel's own rational
    /// functions are not Cody's: results there are a few ulps apart.</summary>
    public static double LogGamma(double x) => x switch
    {
        > 12 => (x - 0.5) * Math.Log(x) - x + LnSqrt2Pi + StirlingTail(x),
        > 4 => LogOfSix + (x - 4) * Quotient(OverNearFour, UnderNearFour, x - 4),
        1 or 2 => 0,
        > 1.5 => LogGammaPastTwo(x - 2),
        >= 0.6796875 => LogGammaPastOne(x - 1),
        // further down by Γ(x) = Γ(x + 1)/x
        > 0.5 => LogGammaPastTwo(x - 1) - Math.Log(x),
        > Epsilon => LogGammaPastOne(x) - Math.Log(x),
        _ => -Math.Log(x),
    };

    /// <summary>ln Γ(1 + z) and ln Γ(2 + z), zero where z is: z times the slope there and what a quotient adds to it.</summary>
    static double LogGammaPastOne(double z) => z * (SlopeAtOne + z * Quotient(OverNearOne, UnderNearOne, z));

    static double LogGammaPastTwo(double z) => z * (SlopeAtTwo + z * Quotient(OverNearTwo, UnderNearTwo, z));

    /// <summary>The tail of Stirling's series, ln Γ(x) − ((x − ½)·ln x − x + ln √(2π)), for x &gt; 12 (Cody's
    /// minimax coefficients).</summary>
    static double StirlingTail(double x)
    {
        var square = x * x;
        var sum = 0.0;
        foreach (var coefficient in StirlingTerms)
            sum = sum / square + coefficient;
        return sum / x;
    }

    /// <summary>Binet's function μ(x) = ln Γ(x) − ((x − ½)·ln x − x + ln √(2π)) for x ≥ 1 without the cancellation of
    /// that difference: Stirling's series from 10 on, below it ln Γ(x + n) shifted down by the recurrence; the first whole
    /// numbers from a table, which spares them the roundings of the shifting.</summary>
    public static double Binet(double x)
    {
        if (x <= BinetOfWhole.Length && x == Math.Floor(x))
            return BinetOfWhole[(int)x - 1];
        if (x >= 10)
        {
            // the asymptotic series 1/(12x) − 1/(360x³) + 1/(1260x⁵) − …, Bernoulli numbers B₂ₖ/(2k(2k−1))
            var r = 1 / x;
            var r2 = r * r;
            return r * (1.0 / 12 - r2 * (1.0 / 360 - r2 * (1.0 / 1260 - r2 * (1.0 / 1680 - r2 * (1.0 / 1188 - r2 * (691.0 / 360360 - r2 * (1.0 / 156 - r2 * (3617.0 / 122400))))))));
        }
        // μ(x) = μ(x + n) + Σ ((x + k + ½)·ln(1 + 1/(x + k)) − 1)
        var shift = 0.0;
        var y = x;
        while (y < 10)
        {
            shift += (y + 0.5) * LogOnePlus(1 / y) - 1;
            y += 1;
        }
        return Binet(y) + shift;
    }

    // ---------------------------------------------------------------------------------------------------------
    // The gamma function

    /// <summary>Γ(x), NaN at the poles and where it overflows. Between 1 and 2 by a quotient of W. J. Cody's (netlib's
    /// specfun), below 12 from there by Γ(x + 1) = x·Γ(x), then by Stirling's formula, below zero by the reflection; so the
    /// result keeps within a few ulps of the truth as Excel's GAMMA does (measured: ~5e-15 at 142.5, where exp(ln Γ) is
    /// off by 2e-13).</summary>
    public static double Gamma(double x)
    {
        if (!(x <= 0))
            return GammaAboveZero(x);
        // Γ(x)·Γ(1 − x) = π/sin(πx), whose sine is zero at the whole numbers
        var whole = Math.Floor(-x);
        var part = -x - whole;
        if (part == 0)
            return double.NaN;
        // sin(π·part) from the nearer end, where the product with π loses nothing (measured: GAMMA(-0.99999999999999)
        // is -100079991719344.8)
        var sine = Math.Sin(Math.PI * (part > 0.5 ? 1 - part : part));
        var reflected = GammaAboveZero(1 - x);
        return double.IsNaN(reflected) ? 0 : (whole % 2 == 0 ? -Math.PI : Math.PI) / sine / reflected;
    }

    static double GammaAboveZero(double x)
    {
        if (x < Epsilon)
            return x < 2.23e-308 ? double.NaN : 1 / x;
        if (x > 171.624)
            return double.NaN;
        double result;
        if (x >= 12)
        {
            var falling = Math.Exp(StirlingTail(x) - x + LnSqrt2Pi);
            result = falling * Math.Pow(x, x - 0.5);
            if (double.IsInfinity(result))
            {
                // the power overflows before the product does
                var half = Math.Pow(x, (x - 0.5) / 2);
                result = falling * half * half;
            }
            return result;
        }
        if (x < 1)
            return GammaPastOne(x) / x;
        var start = x - ((int)x - 1);
        result = GammaPastOne(start - 1);
        for (var factor = start; factor < x; factor++)
            result *= factor;
        return result;
    }

    /// <summary>Γ(1 + z) for z between 0 and 1.</summary>
    static double GammaPastOne(double z) => z * Polynomial(GammaOver, z) / Polynomial(GammaUnder, z) + 1;

    // ---------------------------------------------------------------------------------------------------------
    // The error functions

    /// <summary>erf x by the quotients of W. J. Cody's "Rational Chebyshev approximations for the error function"
    /// (Mathematics of Computation 23, 1969; with the coefficients of netlib's specfun), as 1 − erfc beyond 0.46875
    /// (measured: 2216 of 3000 values to the last digit, where Cody's (0.5 − erfc) + 0.5 has 1854).</summary>
    public static double Erf(double x)
    {
        var y = Math.Abs(x);
        if (y <= 0.46875)
            return Small(x);
        var result = 1 - Complement(y);
        return x < 0 ? -result : result;
    }

    /// <summary>erfc x, the same approximations; beyond 0.46875 exp(−x²) times Cody's erfcx with x² rounded once,
    /// as Excel's ERFC has it (measured: within a few ulps where Cody's split exponent is up to 3e-14 away).</summary>
    public static double Erfc(double x)
    {
        var y = Math.Abs(x);
        if (y <= 0.46875)
            return 1 - Small(x);
        var result = Complement(y);
        return x < 0 ? 2 - result : result;
    }

    /// <summary>erf x for |x| ≤ 0.46875.</summary>
    static double Small(double x) => x * Polynomial(ErfOver, x * x) / Polynomial(ErfUnder, x * x);

    /// <summary>erfc y for y &gt; 0.46875, with the processor's exponential.</summary>
    static double Complement(double y)
    {
        if (y >= 26.6)
            return 0;
        return Extended.Exp(-y * y) * ScaledComplement(y);
    }

    /// <summary>erfcx y = exp(y²)·erfc y for y &gt; 0.46875: a quotient up to 4, beyond 1/(y·√π) and what it falls short of
    /// that.</summary>
    public static double ScaledComplement(double y)
    {
        const double invSqrtPi = 0.564189583547756286948;
        if (y <= 4)
            return Quotient(ErfcOver, ErfcUnder, y);
        var inverse = 1 / (y * y);
        return (invSqrtPi - inverse * Polynomial(ErfcOverFar, inverse) / Polynomial(ErfcUnderFar, inverse)) / y;
    }

    // ---------------------------------------------------------------------------------------------------------
    // The normal distribution

    /// <summary>Φ(z) = ½·erfc(−z/√2), z times 1/√2 rather than over √2 as Excel has it (measured: 2444 of 4000 values to
    /// the last digit and the far tail within 6e-14, where the quotient is up to 2.3e-13 away).</summary>
    public static double NormalCdf(double z) => 0.5 * Erfc(-z * 0.70710678118654752440);

    /// <summary>φ(z) = e^(−z²/2)/√(2π), with the processor's exponential (measured: all of 3,000 densities to the last
    /// digit).</summary>
    public static double NormalPdf(double z) => Extended.Exp(-0.5 * z * z) * InvSqrt2Pi;

    /// <summary>Φ⁻¹(p) for 0 &lt; p &lt; 1 by M. J. Wichura's quotients (algorithm AS 241, Applied Statistics 37, 1988),
    /// good to about 1e-16: one around the middle in the square of the distance from it, two for the tails in the root
    /// of the tail's logarithm.</summary>
    public static double NormalQuantile(double p)
    {
        var offset = p - 0.5;
        if (Math.Abs(offset) <= 0.425)
        {
            var within = 0.180625 - offset * offset;
            return offset * Polynomial(MiddleOver, within) / Polynomial(MiddleUnder, within);
        }
        var root = Math.Sqrt(-Math.Log(offset < 0 ? p : 1 - p));
        var distance = root <= 5 ? Quotient(TailOver, TailUnder, root - 1.6) : Quotient(FarTailOver, FarTailUnder, root - 5);
        return offset < 0 ? -distance : distance;
    }

    // ---------------------------------------------------------------------------------------------------------
    // Logarithms near one

    /// <summary>ln(1 + x) without losing the digits of a small x.</summary>
    public static double LogOnePlus(double x)
    {
        if (Math.Abs(x) < 0.375)
        {
            // 2·atanh(r) with r = x/(2 + x)
            var r = x / (2 + x);
            var r2 = r * r;
            var sum = 0.0;
            for (var k = 39; k >= 3; k -= 2)
                sum = (sum + 1.0 / k) * r2;
            return 2 * r * (1 + sum);
        }
        var u = 1 + x;
        if (u == 0)
            return double.NegativeInfinity;
        return Math.Log(u) - ((u - 1) - x) / u;
    }

    /// <summary>ln(1 + x) − x without cancellation for small x.</summary>
    public static double LogOnePlusMinus(double x)
    {
        if (Math.Abs(x) < 0.375)
        {
            // ln(1 + x) − x = −r·x + 2r³(1/3 + r²/5 + r⁴/7 + …) with r = x/(2 + x)
            var r = x / (2 + x);
            var r2 = r * r;
            var sum = 0.0;
            for (var k = 41; k >= 5; k -= 2)
                sum = (sum + 1.0 / k) * r2;
            sum += 1.0 / 3;
            return 2 * r * r2 * sum - r * x;
        }
        return LogOnePlus(x) - x;
    }

    // ---------------------------------------------------------------------------------------------------------
    // The regularized incomplete gamma function

    /// <summary>x^a·e^(−x)/Γ(a), the factor in front of the series and the continued fraction of the incomplete gamma
    /// function; for large a through Binet's function, so that the large logarithms never cancel. Away from the mode
    /// the power and the exponential are taken apart, each to its last digit, where they stay in range: a logarithm
    /// of hundreds would cost the last digits of the result (CHISQ.DIST(3,255,TRUE) is within 2E-14 of its exact
    /// value that way, 5E-13 through the logarithm of (x − a)/a + 1).</summary>
    public static double GammaFactor(double a, double x)
    {
        if (x == 0)
            return a < 1 ? double.PositiveInfinity : a == 1 ? 1 : 0;
        double power, exponential;
        if (a >= 10)
        {
            var scale = Math.Sqrt(a) * InvSqrt2Pi * Math.Exp(-Binet(a));
            if (x > 0.4 * a && x < 2.3 * a)
                return scale * Math.Exp(a * LogOnePlusMinus((x - a) / a));
            (power, exponential) = (Math.Pow(x / a, a), Math.Exp(a - x));
            if (InRange(power) && InRange(exponential) && InRange(power * exponential))
                return scale * (power * exponential);
            return scale * Math.Exp(a * Math.Log(x / a) + (a - x));
        }
        (power, exponential) = (Math.Pow(x, a), Math.Exp(-x));
        if (InRange(power) && InRange(exponential) && InRange(power * exponential))
            return power * exponential / Gamma(a);
        return Math.Exp(a * Math.Log(x) - x - LogGamma(a));
    }

    /// <summary>Whether a factor of a product is a normal number: neither overflowed nor gone below the smallest one.</summary>
    static bool InRange(double x) => x >= Arithmetic.Smallest && x <= double.MaxValue;

    /// <summary>The regularized lower incomplete gamma function P(a, x) and its complement Q(a, x) = 1 − P(a, x), each
    /// computed so that it keeps its relative accuracy when it is small: P by its power series for x below a + 1, Q by
    /// Legendre's continued fraction above it, both summed in double-double so that the hundred thousand steps of a
    /// large a do not add up their roundings.</summary>
    public static (double Lower, double Upper) IncompleteGamma(double a, double x)
    {
        if (x <= 0)
            return (0, 1);
        if (double.IsPositiveInfinity(x))
            return (1, 0);
        var factor = GammaFactor(a, x);
        if (factor == 0)
            return x < a ? (0, 1) : (1, 0);
        if (x < a + 1)
        {
            // P = x^a·e^(−x)/Γ(a)·1/a·(1 + x/(a + 1) + x²/((a + 1)(a + 2)) + …)
            Twin power = 1, sum = 1;
            for (var n = 1; n < MostSteps && power.Hi > sum.Hi * Negligible; n++)
            {
                power = power * x / ((Twin)a + n);
                sum += power;
            }
            var lower = Math.Min(factor * (sum / a).Value, 1);
            return (lower, 1 - lower);
        }
        // Q = x^a·e^(−x)/Γ(a)·1/(x + 1 − a + 1·(a − 1)/(x + 3 − a + 2·(a − 2)/(x + 5 − a + …)))
        var fraction = Fraction((Twin)x + 1 - a, n => (n * ((Twin)a - n), (Twin)x + (2.0 * n + 1) - a));
        var upper = Math.Min(factor * fraction.Value, 1);
        return (1 - upper, upper);
    }

    // ---------------------------------------------------------------------------------------------------------
    // The regularized incomplete beta function

    /// <summary>x^a·(1 − x)^b/B(a, b) with y = 1 − x given separately (it may carry more digits than 1 − x would);
    /// for large a and b through Binet's function, so that the large logarithms never cancel, and the logarithms of
    /// x and y near 1 from the other one.</summary>
    public static double BetaFactor(double a, double b, double x, double y, BetaForm form = BetaForm.Mixed)
    {
        if (x == 0 || y == 0)
            return 0;
        if (a >= 10 && b >= 10)
        {
            var sum = a + b;
            // a·ln(x/x0) + b·ln(y/y0) around the mode x0 = a/(a + b), y0 = b/(a + b), with u = (x − x0)/x0 and
            // v = (y − y0)/y0; the distance from the mode in double-double from the smaller of x and y, whose
            // complement is exact there (measured: NEGBINOM.DIST(100000,100,0.001,FALSE) is exact to the last digit,
            // as it is with 1 − p exact and not with 1 − p rounded)
            var whole = (Twin)a + b;
            var x0 = a / whole;
            var y0 = b / whole;
            var distance = x <= y ? x - x0 : y0 - y;
            var u = (distance / x0).Value;
            var v = (-distance / y0).Value;
            var exponent = a * LogOnePlusMinus(u) + b * LogOnePlusMinus(v);
            if (Math.Abs(u) > 0.5 || Math.Abs(v) > 0.5)
                exponent = a * LogOf(x, y) - a * Math.Log(x0.Value) + b * LogOf(y, x) - b * Math.Log(y0.Value);
            return InvSqrt2Pi * Math.Sqrt(a * b / sum) * Math.Exp(exponent + Binet(sum) - Binet(a) - Binet(b));
        }
        // the powers apart where they stay in range, as the form asks; through the logarithms otherwise, where that
        // costs the last digits only when they run into hundreds (F.DIST(1E-300,2,100,TRUE) is 1E-300 to the last
        // digit through the powers, 2E-14 off through the logarithms)
        var (logX, logY, logBeta) = (a * LogOf(x, y), b * LogOf(y, x), LogBeta(a, b));
        if (form != BetaForm.Logarithms || Math.Abs(logX) + Math.Abs(logY) + Math.Abs(logBeta) > 500)
        {
            var px = form == BetaForm.Powers || x < 0.5 ? Math.Pow(x, a) : Math.Exp(logX);
            var py = form == BetaForm.Powers || y < 0.5 ? Math.Pow(y, b) : Math.Exp(logY);
            if (InRange(px) && InRange(py) && InRange(px * py))
            {
                // B(a, b) from the gamma function where that is exact and the logarithm large (B(1E-300, 1) is 1E300)
                var beta = a + b < 10 ? Gamma(a) * (Gamma(b) / Gamma(a + b)) : Math.Exp(logBeta);
                var factor = px * py / beta;
                if (InRange(factor))
                    return factor;
            }
        }
        return Math.Exp(logX + logY - logBeta);
    }

    /// <summary>How x^a·y^b/B(a, b) is formed. Excel's functions differ in the last digits as if each formed it its
    /// own way (measured over the questions of each: BETA.DIST matches 119 of 129 through the powers as they are, 79
    /// through the logarithms; T.TEST 73 of 97 through the logarithms, 61 mixed; T.DIST 161 of 260 mixed, 139 through
    /// the logarithms).</summary>
    public enum BetaForm
    {
        /// <summary>exp(a·ln x + b·ln y − ln B(a, b)) (T.TEST, NEGBINOM.DIST).</summary>
        Logarithms,

        /// <summary>The power of the smaller of x and y, the other one through the logarithm of 1 minus the smaller
        /// (T.DIST, F.DIST, BINOM.DIST and the rest).</summary>
        Mixed,

        /// <summary>The two powers as they are (BETA.DIST, BETA.INV).</summary>
        Powers,
    }

    /// <summary>ln x where 1 − x is <paramref name="rest"/>: near 1 from the rest, which keeps the digits there.</summary>
    static double LogOf(double x, double rest) => x < 0.5 ? Math.Log(x) : LogOnePlus(-rest);

    /// <summary>ln B(a, b).</summary>
    public static double LogBeta(double a, double b)
    {
        var small = Math.Min(a, b);
        var large = Math.Max(a, b);
        if (small >= 10)
        {
            // through Stirling's formula, which keeps the digits of the large terms
            var sum = small + large;
            return -0.5 * Math.Log(large) + LnSqrt2Pi + Binet(small) + Binet(large) - Binet(sum)
                + (small - 0.5) * Math.Log(small / sum) + large * LogOnePlus(-small / sum);
        }
        if (large >= 10)
        {
            // ln Γ(small) + ln Γ(large) − ln Γ(small + large), the last two through Binet's function
            var sum = small + large;
            var correction = Binet(large) - Binet(sum);
            return LogGamma(small) + correction + small - small * Math.Log(sum) + (large - 0.5) * LogOnePlus(-small / sum);
        }
        return Math.Log(Gamma(small) * (Gamma(large) / Gamma(small + large)));
    }

    /// <summary>The regularized incomplete beta function I_x(a, b) and its complement 1 − I_x(a, b), each with its
    /// relative accuracy: the continued fraction on the side where it converges fast, the symmetry
    /// I_x(a, b) = 1 − I_(1−x)(b, a) on the other.</summary>
    public static (double Lower, double Upper) IncompleteBeta(double a, double b, double x, double y, BetaForm form = BetaForm.Mixed)
    {
        if (x <= 0)
            return (0, 1);
        if (y <= 0)
            return (1, 0);
        var factor = BetaFactor(a, b, x, y, form);
        if (x * (a + b + 2) < a + 1)
        {
            if (factor == 0)
                return (0, 1);
            var lower = Math.Min(factor * BetaFraction(a, b, Exact(x, y)) / a, 1);
            return (lower, 1 - lower);
        }
        if (factor == 0)
            return (1, 0);
        var upper = Math.Min(factor * BetaFraction(b, a, Exact(y, x)) / b, 1);
        return (1 - upper, upper);
    }

    /// <summary>x where 1 − x is <paramref name="rest"/>, from the rest where that is the smaller: in a beta
    /// distribution crowded near 1 (Student's t with ten billion degrees of freedom puts all of it within 1E-9 of 1)
    /// the last bit of x is worth a millionth of the tail, the rest keeps it.</summary>
    static Twin Exact(double x, double rest) => x < 0.5 ? x : 1 - (Twin)rest;

    /// <summary>The continued fraction of I_x(a, b)·a·B(a, b)/(x^a·(1 − x)^b), 1/(1 + d₁/(1 + d₂/(1 + …))) with
    /// d₂ₘ = m(b − m)x/((a + 2m − 1)(a + 2m)) and d₂ₘ₊₁ = −(a + m)(a + b + m)x/((a + 2m)(a + 2m + 1)) (Abramowitz and
    /// Stegun 26.5.8), in double-double: near the mean of very large a and b it takes a hundred thousand steps.</summary>
    static double BetaFraction(double a, double b, Twin x) => Fraction(1, n =>
    {
        double m = n / 2;
        var over = int.IsEvenInteger(n) ? m * ((Twin)b - m) : -(((Twin)a + m) * ((Twin)a + b + m));
        return (over * x / (((Twin)a + (n - 1)) * ((Twin)a + n)), 1);
    }).Value;

    /// <summary>A number in two doubles, the second what the first lacks (T. J. Dekker's double-double arithmetic,
    /// products through the fused multiply-add).</summary>
    readonly struct Twin(double hi, double lo)
    {
        public readonly double Hi = hi, Lo = lo;

        public double Value => Hi + Lo;

        public static implicit operator Twin(double x) => new(x, 0);

        public static Twin operator +(Twin a, Twin b)
        {
            var s = a.Hi + b.Hi;
            var v = s - a.Hi;
            var e = a.Hi - (s - v) + (b.Hi - v) + a.Lo + b.Lo;
            var hi = s + e;
            return new(hi, e - (hi - s));
        }

        public static Twin operator -(Twin a) => new(-a.Hi, -a.Lo);

        public static Twin operator -(Twin a, Twin b) => a + -b;

        public static Twin operator *(Twin a, Twin b)
        {
            var p = a.Hi * b.Hi;
            var e = Math.FusedMultiplyAdd(a.Hi, b.Hi, -p) + (a.Hi * b.Lo + a.Lo * b.Hi);
            var hi = p + e;
            return new(hi, e - (hi - p));
        }

        public static Twin operator /(Twin a, Twin b)
        {
            var q = a.Hi / b.Hi;
            var r = a - b * q;
            var e = r.Hi / b.Hi;
            var hi = q + e;
            return new(hi, e - (hi - q));
        }
    }

    // ---------------------------------------------------------------------------------------------------------
    // Densities

    /// <summary>The density of the gamma distribution with shape a and scale 1, x^(a−1)·e^(−x)/Γ(a).</summary>
    public static double GammaDensity(double a, double x) => x == 0 ? (a < 1 ? double.PositiveInfinity : a == 1 ? 1 : 0) : GammaFactor(a, x) / x;

    /// <summary>The density of the beta distribution, x^(a−1)·y^(b−1)/B(a, b) with y = 1 − x given separately.</summary>
    public static double BetaDensity(double a, double b, double x, double y, BetaForm form = BetaForm.Mixed)
    {
        if (x == 0)
            return a < 1 ? double.PositiveInfinity : a == 1 ? b : 0;
        if (y == 0)
            return b < 1 ? double.PositiveInfinity : b == 1 ? a : 0;
        return BetaFactor(a, b, x, y, form) / x / y;
    }

    // ---------------------------------------------------------------------------------------------------------
    // Binomial and Poisson probabilities around the saddle point (after C. Loader, "Fast and Accurate Computation of
    // Binomial Probabilities", 2000): with Stirling's formula for every factorial the large powers cancel on paper, and
    // what is left is how far the counts lie from the expected ones and Binet's function, which stays accurate for
    // counts where the factors of the plain formula overflow or cancel.

    /// <summary>How far a count lies from the expected one: k·ln(k/m) + m − k, zero where they are equal and above it
    /// elsewhere; without the cancellation of its terms where they are near each other.</summary>
    static double Deviance(double k, double m)
    {
        var off = (m - k) / k;
        return Math.Abs(off) < 0.375 ? -k * LogOnePlusMinus(off) : k * Math.Log(k / m) + m - k;
    }

    /// <summary>The probability of k successes in n trials of probability p (q = 1 − p).</summary>
    public static double BinomialMass(double k, double n, double p, double q)
    {
        if (k < 0 || k > n)
            return 0;
        // one power alone: q^n, from p itself, and p^n through the logarithms (measured: BINOM.DIST(0,10,0.3,FALSE) is
        // 0.028247524899999994 and BINOM.DIST(10,10,0.3,FALSE) 5.904899999999995E-06)
        if (k == 0)
            return n == 0 ? 1 : Math.Exp(n * LogOnePlus(-p));
        if (k == n)
            return Math.Exp(n * Math.Log(p));
        if (p == 0 || q == 0)
            return 0;
        var failures = n - k;
        var exponent = Binet(n) - Binet(k) - Binet(failures) - Deviance(k, n * p) - Deviance(failures, n * q);
        // all in one exponential, as Excel's answers have it (measured: 687 of 873 questions on the discrete
        // distributions to the last digit, 643 with the root as a factor)
        return Math.Exp(exponent - LnSqrt2Pi - 0.5 * Math.Log(k * (failures / n)));
    }

    /// <summary>The probability of k events where m are expected.</summary>
    public static double PoissonMass(double k, double m)
    {
        if (k < 0)
            return 0;
        if (k == 0 || m == 0)
            return k == 0 ? Math.Exp(-m) : 0;
        return Math.Exp(-Binet(k) - Deviance(k, m)) / Math.Sqrt(2 * Math.PI * k);
    }

    // ---------------------------------------------------------------------------------------------------------
    // Student's t distribution

    /// <summary>The lower and the upper tail of Student's t distribution at t, each with its relative accuracy:
    /// ½·I_(n/(n+t²))(n/2, ½) is the tail beyond |t|.</summary>
    public static (double Lower, double Upper) StudentTails(double t, double n, BetaForm form = BetaForm.Mixed)
    {
        var square = t * t;
        double x, y;
        if (square > n)
        {
            var r = n / square;
            x = r / (1 + r);
            y = 1 / (1 + r);
        }
        else
        {
            x = n / (n + square);
            y = square / (n + square);
        }
        var (lower, upper) = IncompleteBeta(n / 2, 0.5, x, y, form);
        var tail = 0.5 * lower;
        var rest = 0.5 + 0.5 * upper;
        return t < 0 ? (tail, rest) : (rest, tail);
    }

    /// <summary>The density of Student's t distribution, Γ((n+1)/2)/(√(nπ)·Γ(n/2))·(1 + t²/n)^(−(n+1)/2).</summary>
    public static double StudentDensity(double t, double n)
    {
        var z = n / 2;
        // the ratio of the gamma functions through Binet's function, which keeps it for large n
        double ratio;
        if (z >= 10)
            ratio = Math.Sqrt(z) * Math.Exp(z * LogOnePlusMinus(0.5 / z) + Binet(z + 0.5) - Binet(z));
        else
            ratio = Gamma(z + 0.5) / Gamma(z);
        var power = Math.Exp(-(n + 1) / 2 * LogOnePlus(t * t / n));
        return ratio / Math.Sqrt(n * Math.PI) * power;
    }

    // ---------------------------------------------------------------------------------------------------------
    // Inverses: Newton's method from a starting value, on the logarithm of the tail where that is small (a step on the
    // tail itself would crawl there), kept inside a bracket that shrinks with every step, halved (on a logarithmic
    // scale where it spans magnitudes) wherever a step would leave it.

    /// <summary>The x where the lower tail of the gamma distribution (shape a, scale 1) is p, or its upper tail q; the
    /// smaller of the two is the one solved for, the other is 1 minus it.</summary>
    public static double InverseGamma(double a, double p, double q)
    {
        if (p == 0)
            return 0;
        if (q == 0)
            return double.PositiveInfinity;
        var lower = p <= q;
        var target = lower ? p : q;
        var logTarget = Math.Log(target);
        var x = GammaStart(a, p, q, lower);
        double low = 0, high = double.PositiveInfinity;
        for (var i = 0; i < 1000; i++)
        {
            var (below, above) = IncompleteGamma(a, x);
            var tail = lower ? below : above;
            if (tail == target)
                return x;
            // the lower tail grows with x, the upper one shrinks
            if (lower ? tail > target : tail < target)
                high = x;
            else
                low = x;
            var next = x - Step(tail, target, logTarget, GammaDensity(a, x), lower);
            if (!(next > low && next < high))
                next = double.IsPositiveInfinity(high) ? Math.Max(2 * x, 1) : low == 0 ? high / 16 : high / low > 4 ? Math.Sqrt(low) * Math.Sqrt(high) : (low + high) / 2;
            if (Math.Abs(next - x) <= x * 1e-16 || next == low || next == high)
                return next;
            x = next;
        }
        return x;
    }

    /// <summary>
    /// The quantile of the chi-squared distribution for very many degrees of freedom, from that of the normal one:
    /// Cornish and Fisher's expansion, whose next term is beyond the digits of a double from 10^10 on.
    /// </summary>
    public static double WideChiSquared(double z, double freedom)
    {
        var spread = Math.Sqrt(2 * freedom);
        return freedom + (z * spread + (2 * (z * z - 1) / 3 + (z * z - 7) * z / (9 * spread)));
    }

    /// <summary>Newton's step for a tail as a function of x with the given density (the derivative of the lower tail,
    /// minus that of the upper one).</summary>
    static double Step(double tail, double target, double logTarget, double density, bool lower)
    {
        var step = target < 1e-3 && tail > 0 ? (Math.Log(tail) - logTarget) * tail / density : (tail - target) / density;
        return lower ? step : -step;
    }

    static double GammaStart(double a, double p, double q, bool lower)
    {
        // the first term of the series for a small lower tail, P(a, x) ≈ x^a/Γ(a + 1)
        if (lower)
        {
            var start = Math.Exp((Math.Log(p) + LogGamma(a + 1)) / a);
            if (start < 0.5 * (a + 1))
                return start;
        }
        // Wilson and Hilferty's cube
        var z = lower ? NormalQuantile(p) : -NormalQuantile(q);
        var c = 1 / (9 * a);
        var cube = 1 - c + z * Math.Sqrt(c);
        var x = cube > 0 ? a * cube * cube * cube : a * 0.5;
        return x > 0 && double.IsFinite(x) ? x : a;
    }

    /// <summary>The x where the regularized incomplete beta function I_x(a, b) is p, or its complement q, with y = 1 − x
    /// alongside; solved on the side where the result is small, so that both keep their digits.</summary>
    public static (double X, double Y) InverseBeta(double a, double b, double p, double q, BetaForm form = BetaForm.Mixed)
    {
        if (p == 0)
            return (0, 1);
        if (q == 0)
            return (1, 0);
        // the start from the normal approximation of the mean and spread, or the tails' power laws
        var (start, rest) = BetaStart(a, b, p, q);
        if (start > 0.5)
        {
            var (y, x) = SolveBeta(b, a, q, p, rest, form);
            return (x, y);
        }
        return SolveBeta(a, b, p, q, start, form);
    }

    /// <summary>Where to begin to look for the x of <see cref="InverseBeta"/>, with 1 − x, which keeps its digits near the upper end.</summary>
    static (double X, double Y) BetaStart(double a, double b, double p, double q)
    {
        // the power laws near the ends: I_x(a, b) ≈ x^a/(a·B(a, b)) and 1 − I_x(a, b) ≈ (1 − x)^b/(b·B(a, b))
        var logBeta = LogBeta(a, b);
        var nearZero = Math.Exp((Math.Log(p) + Math.Log(a) + logBeta) / a);
        var belowOne = Math.Exp((Math.Log(q) + Math.Log(b) + logBeta) / b);
        var nearOne = 1 - belowOne;
        var mean = a / (a + b);
        if (nearZero < mean && p < 0.05)
            return (nearZero, 1 - nearZero);
        if (nearOne > mean && q < 0.05)
            return (nearOne, belowOne);
        var spread = Math.Sqrt(a * b / ((a + b) * (a + b) * (a + b + 1)));
        var z = p <= q ? NormalQuantile(p) : -NormalQuantile(q);
        var guess = mean + z * spread;
        if (guess <= 0)
            guess = Math.Min(nearZero, mean / 2);
        if (guess >= 1)
            guess = Math.Max(nearOne, (1 + mean) / 2);
        return (guess, 1 - guess);
    }

    /// <summary>Newton's method for I_x(a, b) = p (1 − I_x(a, b) = q) in x, with y = 1 − x carried along.</summary>
    static (double X, double Y) SolveBeta(double a, double b, double p, double q, double x, BetaForm form)
    {
        var lower = p <= q;
        var target = lower ? p : q;
        var logTarget = Math.Log(target);
        double low = 0, high = 1;
        if (!(x > 0 && x < 1))
            x = 0.5;
        var y = 1 - x;
        for (var i = 0; i < 1000; i++)
        {
            var (below, above) = IncompleteBeta(a, b, x, y, form);
            var tail = lower ? below : above;
            if (tail == target)
                return (x, y);
            if (lower ? tail > target : tail < target)
                high = x;
            else
                low = x;
            var next = x - Step(tail, target, logTarget, BetaDensity(a, b, x, y, form), lower);
            if (!(next > low && next < high))
                next = low == 0 ? high / 16 : high / low > 4 ? Math.Sqrt(low) * Math.Sqrt(high) : (low + high) / 2;
            if (Math.Abs(next - x) <= x * 1e-16 || next == low || next == high)
                return (next, 1 - next);
            x = next;
            y = 1 - x;
        }
        return (x, y);
    }

    // ---------------------------------------------------------------------------------------------------------
    // Coefficients, each table from the highest power down to the constant

    // ln Γ: its slope at 1 (minus Euler's constant) and at 2, its value at 4 and the quotients around each
    const double SlopeAtOne = -5.772156649015328605195174e-1;
    const double SlopeAtTwo = 4.227843350984671393993777e-1;
    const double LogOfSix = 1.791759469228055000094023e0;
    static readonly double[] OverNearOne =
    [
        4.945235359296727046734888e0, 2.018112620856775083915565e2, 2.290838373831346393026739e3,
        1.131967205903380828685045e4, 2.855724635671635335736389e4, 3.848496228443793359990269e4,
        2.637748787624195437963534e4, 7.225813979700288197698961e3,
    ];
    static readonly double[] UnderNearOne =
    [
        1, 6.748212550303777196073036e1, 1.113332393857199323513008e3, 7.738757056935398733233834e3,
        2.763987074403340708898585e4, 5.499310206226157329794414e4, 6.161122180066002127833352e4,
        3.635127591501940507276287e4, 8.785536302431013170870835e3,
    ];
    static readonly double[] OverNearTwo =
    [
        4.974607845568932035012064e0, 5.424138599891070494101986e2, 1.550693864978364947665077e4,
        1.847932904445632425417223e5, 1.088204769468828767498470e6, 3.338152967987029735917223e6,
        5.106661678927352456275255e6, 3.074109054850539556250927e6,
    ];
    static readonly double[] UnderNearTwo =
    [
        1, 1.830328399370592604055942e2, 7.765049321445005871323047e3, 1.331903827966074194402448e5,
        1.136705821321969608938755e6, 5.267964117437946917577538e6, 1.346701454311101692290052e7,
        1.782736530353274213975932e7, 9.533095591844353613395747e6,
    ];
    static readonly double[] OverNearFour =
    [
        1.474502166059939948905062e4, 2.426813369486704502836312e6, 1.214755574045093227939592e8,
        2.663432449630976949898078e9, 2.940378956634553899906876e10, 1.702665737765398868392998e11,
        4.926125793377430887588120e11, 5.606251856223951465078242e11,
    ];
    static readonly double[] UnderNearFour =
    [
        -1, 2.690530175870899333379843e3, 6.393885654300092398984238e5, 4.135599930241388052042842e7,
        1.120872109616147941376570e9, 1.488613728678813811542398e10, 1.016803586272438228077304e11,
        3.417476345507377132798597e11, 4.463158187419713286462081e11,
    ];

    // Binet's function ln n! − (n + ½)·ln n + n − ln √(2π) at n = 1, 2, … 15
    static readonly double[] BinetOfWhole =
    [
        0.08106146679532726, 0.0413406959554093, 0.02767792568499834, 0.020790672103765093, 0.016644691189821193,
        0.013876128823070748, 0.01189670994589177, 0.010411265261972096, 0.009255462182712733, 0.00833056343336287,
        0.007573675487951841, 0.00694284010720953, 0.006408994188004207, 0.0059513701127588475, 0.005554733551962801,
    ];

    // Stirling's series in 1/x²
    static readonly double[] StirlingTerms =
    [
        5.7083835261e-03, -1.910444077728e-03, 8.4171387781295e-04, -5.952379913043012e-04, 7.93650793500350248e-04,
        -2.777777777777681622553e-03, 8.333333333333333331554247e-02,
    ];

    // Γ between 1 and 2
    static readonly double[] GammaOver =
    [
        -1.71618513886549492533811e+0, 2.47656508055759199108314e+1, -3.79804256470945635097577e+2,
        6.29331155312818442661052e+2, 8.66966202790413211295064e+2, -3.14512729688483675254357e+4,
        -3.61444134186911729807069e+4, 6.64561438202405440627855e+4,
    ];
    static readonly double[] GammaUnder =
    [
        1, -3.08402300119738975254353e+1, 3.15350626979604161529144e+2, -1.01515636749021914166146e+3,
        -3.10777167157231109440444e+3, 2.25381184209801510330112e+4, 4.75584627752788110767815e+3,
        -1.34659959864969306392456e+5, -1.15132259675553483497211e+5,
    ];

    // erf up to 0.46875, erfcx up to 4 and beyond
    static readonly double[] ErfOver =
    [
        1.85777706184603153e-1, 3.16112374387056560e00, 1.13864154151050156e02, 3.77485237685302021e02,
        3.20937758913846947e03,
    ];
    static readonly double[] ErfUnder =
    [
        1, 2.36012909523441209e01, 2.44024637934444173e02, 1.28261652607737228e03, 2.84423683343917062e03,
    ];
    static readonly double[] ErfcOver =
    [
        2.15311535474403846e-8, 5.64188496988670089e-1, 8.88314979438837594e0, 6.61191906371416295e01,
        2.98635138197400131e02, 8.81952221241769090e02, 1.71204761263407058e03, 2.05107837782607147e03,
        1.23033935479799725e03,
    ];
    static readonly double[] ErfcUnder =
    [
        1, 1.57449261107098347e01, 1.17693950891312499e02, 5.37181101862009858e02, 1.62138957456669019e03,
        3.29079923573345963e03, 4.36261909014324716e03, 3.43936767414372164e03, 1.23033935480374942e03,
    ];
    static readonly double[] ErfcOverFar =
    [
        1.63153871373020978e-2, 3.05326634961232344e-1, 3.60344899949804439e-1, 1.25781726111229246e-1,
        1.60837851487422766e-2, 6.58749161529837803e-4,
    ];
    static readonly double[] ErfcUnderFar =
    [
        1, 2.56852019228982242e00, 1.87295284992346047e00, 5.27905102951428412e-1, 6.05183413124413191e-2,
        2.33520497626869185e-3,
    ];

    // the normal quantile in the middle, in the tails and far out in them
    static readonly double[] MiddleOver =
    [
        2509.0809287301226727, 33430.575583588128105, 67265.770927008700853, 45921.953931549871457,
        13731.693765509461125, 1971.5909503065514427, 133.14166789178437745, 3.387132872796366608,
    ];
    static readonly double[] MiddleUnder =
    [
        5226.495278852545925, 28729.085735721942674, 39307.89580009271061, 21213.794301586595867,
        5394.1960214247511077, 687.1870074920579083, 42.313330701600911252, 1,
    ];
    static readonly double[] TailOver =
    [
        7.7454501427834140764e-4, 0.0227238449892691845833, 0.24178072517745061177, 1.27045825245236838258,
        3.64784832476320460504, 5.7694972214606914055, 4.6303378461565452959, 1.42343711074968357734,
    ];
    static readonly double[] TailUnder =
    [
        1.05075007164441684324e-9, 5.475938084995344946e-4, 0.0151986665636164571966, 0.14810397642748007459,
        0.68976733498510000455, 1.6763848301838038494, 2.05319162663775882187, 1,
    ];
    static readonly double[] FarTailOver =
    [
        2.01033439929228813265e-7, 2.71155556874348757815e-5, 0.0012426609473880784386, 0.026532189526576123093,
        0.29656057182850489123, 1.7848265399172913358, 5.4637849111641143699, 6.6579046435011037772,
    ];
    static readonly double[] FarTailUnder =
    [
        2.04426310338993978564e-15, 1.4215117583164458887e-7, 1.8463183175100546818e-5, 7.868691311456132591e-4,
        0.0148753612908506148525, 0.13692988092273580531, 0.59983220655588793769, 1,
    ];
}
