namespace FreeSlate.Xlsx.Calc;

// The probability distributions and their inverses.
static partial class Functions
{
    static void RegisterDistributions()
    {
        RegisterNormal();
        RegisterContinuous();
        RegisterTailed();
        RegisterDiscrete();
    }

    // ---------------------------------------------------------------------------------------------------------
    // The normal distribution and the lognormal one

    static void RegisterNormal()
    {
        // All arguments are read before any is checked (measured: NORM.DIST(1.5,1,-1,"a") is #VALUE!). The density
        // of a number so far out that its square overflows is #NUM! (measured: NORM.DIST(1E300,-1E300,1,FALSE)).
        Set("NORM.DIST", static (ref Args a) =>
        {
            var (x, mean, deviation, cumulative) = (a.Number(0), a.Number(1), a.Number(2), a.Bool(3));
            if (a.Failed)
                return a.Failure;
            if (deviation <= 0)
                return Value.BadNumber;
            return NormalOf((x - mean) / deviation, deviation, cumulative);
        });
        Alias("NORMDIST", of: "NORM.DIST");
        Set("NORM.S.DIST", static (ref Args a) =>
        {
            var (z, cumulative) = (a.Number(0), a.Bool(1));
            return a.Failed ? a.Failure : NormalOf(z, 1, cumulative);
        });
        Set("NORMSDIST", static (ref Args a) => NormalOf(a.Number(0), 1, cumulative: true));
        Set("PHI", static (ref Args a) => NormalOf(a.Number(0), 1, cumulative: false));
        // The area between the mean and z: what NORM.S.DIST leaves above one half, digits lost and all (measured:
        // GAUSS(1E-7) is 3.9894228032189005E-08, GAUSS(1.0000000001E-15) 4.440892098500626E-16), and from erf up to
        // 1E-15 (measured: GAUSS(1E-15) is 3.989422804014328E-16, GAUSS(1E-300) 3.989422804014327E-301).
        Set("GAUSS", static (ref Args a) =>
        {
            var z = a.Number(0);
            if (Math.Abs(z) <= 1e-15)
                return SpecialMath.Flush(0.5 * SpecialMath.Erf(z / 1.4142135623730950488));
            return SpecialMath.Flush(SpecialMath.NormalCdf(z) - 0.5);
        });
        // The inverse is the mean plus the deviation times the standard one, as Excel's operators form it (measured:
        // NORM.INV(p,m,s) and m+s*NORM.S.INV(p) agree to the last digit).
        Set("NORM.INV", static (ref Args a) =>
        {
            var (p, mean, deviation) = (a.Number(0), a.Number(1), a.Number(2));
            if (a.Failed)
                return a.Failure;
            if (!IsProbability(p) || deviation <= 0)
                return Value.BadNumber;
            return Arithmetic.Add(mean, Arithmetic.Multiply(deviation, SpecialMath.NormalQuantile(p)));
        });
        Alias("NORMINV", of: "NORM.INV");
        Set("NORM.S.INV", static (ref Args a) => a.Number(0) is var p && IsProbability(p) ? SpecialMath.NormalQuantile(p) : Value.BadNumber);
        Alias("NORMSINV", of: "NORM.S.INV");
        // The lognormal distribution is the normal one at (LN(x) − mean)/deviation (measured: to the last digit with
        // Excel's LN).
        Set("LOGNORM.DIST", static (ref Args a) =>
        {
            var (x, mean, deviation, cumulative) = (a.Number(0), a.Number(1), a.Number(2), a.Bool(3));
            if (a.Failed)
                return a.Failure;
            return LogNormalOf(x, mean, deviation, cumulative);
        });
        Set("LOGNORMDIST", static (ref Args a) =>
        {
            var (x, mean, deviation) = (a.Number(0), a.Number(1), a.Number(2));
            if (a.Failed)
                return a.Failure;
            return LogNormalOf(x, mean, deviation, cumulative: true);
        });
        // EXP of the normal inverse, as Excel's EXP and operators form it (measured: LOGNORM.INV(p,m,s) and
        // EXP(m+s*NORM.S.INV(p)) agree to the last digit).
        Set("LOGNORM.INV", static (ref Args a) =>
        {
            var (p, mean, deviation) = (a.Number(0), a.Number(1), a.Number(2));
            if (a.Failed)
                return a.Failure;
            if (!IsProbability(p) || deviation <= 0)
                return Value.BadNumber;
            return SpecialMath.Flush(Extended.Exp(Arithmetic.Add(mean, Arithmetic.Multiply(deviation, SpecialMath.NormalQuantile(p)))));
        });
        Alias("LOGINV", of: "LOGNORM.INV");
    }

    /// <summary>A probability strictly between 0 and 1, and not too near 0 to be one (measured: NORM.S.INV(EXP(-740)) is #NUM!).</summary>
    static bool IsProbability(double p) => p >= Arithmetic.Smallest && p < 1;

    /// <summary>The normal distribution at z = (x − mean)/deviation; the density as e^(−z²/2) over the deviation,
    /// then times 1/√(2π) (measured: 498 of 500 densities to the last digit, where dividing by the deviation last
    /// gets 331).</summary>
    static Value NormalOf(double z, double deviation, bool cumulative)
    {
        if (cumulative)
            return SpecialMath.Flush(SpecialMath.NormalCdf(z));
        var square = z * z;
        if (double.IsInfinity(square))
            return Value.BadNumber;
        return SpecialMath.Flush(Extended.Exp(-0.5 * square) / deviation * SpecialMath.InvSqrt2Pi);
    }

    /// <summary>The lognormal distribution; the density as e^(−(ln x − mean)²/(2·deviation²))/(√(2π)·deviation·x),
    /// so that a deviation whose square is nothing is #DIV/0! (measured: LOGNORM.DIST(2.718281828459045,1,1E-300,FALSE))
    /// and the density at 1 of the standard one is 1/√(2π) rounded down (measured: 0.39894228040143265).</summary>
    static Value LogNormalOf(double x, double mean, double deviation, bool cumulative)
    {
        if (x <= 0 || deviation <= 0)
            return Value.BadNumber;
        var log = Extended.Log(x);
        if (cumulative)
            return SpecialMath.Flush(SpecialMath.NormalCdf((log - mean) / deviation));
        var twice = 2 * deviation * deviation;
        if (twice == 0)
            return Value.DivisionByZero;
        var distance = log - mean;
        return SpecialMath.Flush(Extended.Exp(-(distance * distance) / twice) / (SpecialMath.Sqrt2Pi * deviation * x));
    }

    // ---------------------------------------------------------------------------------------------------------
    // Exponential, Weibull, gamma, chi-squared, beta

    static void RegisterContinuous()
    {
        // The density as λ·EXP(−λx) (measured: all of 2,000 to the last digit with Excel's EXP and operators).
        Set("EXPON.DIST", static (ref Args a) =>
        {
            var (x, rate, cumulative) = (a.Number(0), a.Number(1), a.Bool(2));
            if (a.Failed)
                return a.Failure;
            if (x < 0 || rate <= 0)
                return Value.BadNumber;
            var power = Arithmetic.Multiply(rate, x);
            if (cumulative)
                return SpecialMath.Flush(OneMinusExp(power));
            return SpecialMath.Flush(Arithmetic.Multiply(rate, Extended.Exp(-power)));
        });
        Alias("EXPONDIST", of: "EXPON.DIST");
        // (x/β)^α as EXP(α·LN(x/β)) even for a whole α (measured: WEIBULL.DIST(2,1,1E300,TRUE) is 1.9999999999999374E-300),
        // so that it overflows into #NUM! (measured: WEIBULL.DIST(1E300,2,1,TRUE)); the density as α/β^α·x^(α−1)·e^(−(x/β)^α)
        // the same way (measured: 1,992 of 2,000 to the last digit), and 0 at 0 whatever the shape (measured:
        // WEIBULL.DIST(0,0.5,1.7,FALSE) and WEIBULL.DIST(0,1,1.7,FALSE)).
        Set("WEIBULL.DIST", static (ref Args a) =>
        {
            var (x, shape, scale, cumulative) = (a.Number(0), a.Number(1), a.Number(2), a.Bool(3));
            if (a.Failed)
                return a.Failure;
            if (x < 0 || shape <= 0 || scale <= 0)
                return Value.BadNumber;
            var ratio = x / scale;
            if (ratio == 0)
                return 0;
            var power = PowerOf(ratio, shape);
            if (double.IsInfinity(power))
                return Value.BadNumber;
            if (cumulative)
                return SpecialMath.Flush(OneMinusExp(power));
            var density = shape / PowerOf(scale, shape) * PowerOf(x, shape - 1) * Extended.Exp(-power);
            return double.IsFinite(density) ? SpecialMath.Flush(density) : Value.BadNumber;
        });
        Alias("WEIBULL", of: "WEIBULL.DIST");
        // At zero the density is #NUM! where it is not finite and also for the exponential case of shape 1 (measured:
        // GAMMA.DIST(0,1,1.5,FALSE)).
        Set("GAMMA.DIST", static (ref Args a) =>
        {
            var (x, shape, scale, cumulative) = (a.Number(0), a.Number(1), a.Number(2), a.Bool(3));
            if (a.Failed)
                return a.Failure;
            if (x < 0 || shape <= 0 || scale <= 0)
                return Value.BadNumber;
            return GammaOf(x / scale, shape, scale, cumulative);
        });
        Alias("GAMMADIST", of: "GAMMA.DIST");
        Set("GAMMA.INV", static (ref Args a) =>
        {
            var (p, shape, scale) = (a.Number(0), a.Number(1), a.Number(2));
            if (a.Failed)
                return a.Failure;
            if (p < 0 || p >= 1 || shape <= 0 || scale <= 0)
                return Value.BadNumber;
            return SpecialMath.Flush(SpecialMath.InverseGamma(shape, p, 1 - p) * scale);
        });
        Alias("GAMMAINV", of: "GAMMA.INV");
        // The chi-squared distribution is the gamma distribution of half the degrees of freedom and scale 2 (measured:
        // to the last digit). The degrees of freedom are cut to a whole number and run from 1 to 10^10. Unlike
        // GAMMA.DIST its density at 0 takes 0^0 as 1 (measured: CHISQ.DIST(0,2,FALSE) is 0.5, GAMMA.DIST(0,1,2,FALSE)
        // is #NUM!).
        Set("CHISQ.DIST", static (ref Args a) =>
        {
            var (x, freedom, cumulative) = (a.Number(0), a.Number(1), a.Bool(2));
            if (a.Failed)
                return a.Failure;
            freedom = Math.Truncate(freedom);
            if (x < 0 || freedom < 1 || freedom > 1e10)
                return Value.BadNumber;
            if (x == 0 && !cumulative)
                return freedom == 1 ? Value.BadNumber : freedom == 2 ? 0.5 : 0;
            return GammaOf(x / 2, freedom / 2, 2, cumulative);
        });
        Set("CHISQ.DIST.RT", static (ref Args a) =>
        {
            var (x, freedom) = (a.Number(0), a.Number(1));
            if (a.Failed)
                return a.Failure;
            freedom = Math.Truncate(freedom);
            if (x < 0 || freedom < 1 || freedom > 1e10)
                return Value.BadNumber;
            return SpecialMath.Flush(SpecialMath.IncompleteGamma(freedom / 2, x / 2).Upper);
        });
        Alias("CHIDIST", of: "CHISQ.DIST.RT");
        Set("CHISQ.INV", static (ref Args a) =>
        {
            var (p, freedom) = (a.Number(0), a.Number(1));
            if (a.Failed)
                return a.Failure;
            freedom = Math.Truncate(freedom);
            if (p < 0 || p >= 1 || freedom < 1 || freedom > 1e10)
                return Value.BadNumber;
            return SpecialMath.Flush(2 * SpecialMath.InverseGamma(freedom / 2, p, 1 - p));
        });
        Set("CHISQ.INV.RT", static (ref Args a) =>
        {
            var (q, freedom) = (a.Number(0), a.Number(1));
            if (a.Failed)
                return a.Failure;
            freedom = Math.Truncate(freedom);
            // Unlike the functions beside it, this one takes more than 10^10 degrees of freedom (measured: for 0.5 and
            // 10^10 + 1 it is 10^10 + 1/3; from 10^11 on Excel's own results are off by some hundredths of a per cent).
            if (q <= 0 || q > 1 || freedom < 1)
                return Value.BadNumber;
            if (freedom > 1e10)
                return q == 1 ? 0 : Value.Of(SpecialMath.WideChiSquared(-SpecialMath.NormalQuantile(q), freedom));
            var p = 1 - q;
            if (freedom == 1)
            {
                // One degree of freedom goes by the lower tail, taken as ½ + (½ − q), which keeps the upper one only to
                // multiples of 2^-53, rounded twice (measured with 110 chances of 0.25 to 900722 times 2^-53: 0.51 times
                // is #NUM!, 0.75 to 1.25 times one quantile, 1.4 to 2.6 times the next).
                p = 0.5 + (0.5 - q);
                if (p == 1)
                    return Value.BadNumber;
                q = 1 - p;
            }
            return SpecialMath.Flush(2 * SpecialMath.InverseGamma(freedom / 2, p, q));
        });
        Alias("CHIINV", of: "CHISQ.INV.RT");
        // The beta distribution between A and B is the one between 0 and 1 at (x − A)/(B − A) (measured: to the last
        // digit, the density over B − A).
        Set("BETA.DIST", static (ref Args a) =>
        {
            var (x, alpha, beta, cumulative) = (a.Number(0), a.Number(1), a.Number(2), a.Bool(3));
            var (from, to) = (a.Has(4) ? a.Number(4) : 0, a.Has(5) ? a.Number(5) : 1);
            if (a.Failed)
                return a.Failure;
            return BetaOf(x, alpha, beta, from, to, cumulative);
        });
        Set("BETADIST", static (ref Args a) =>
        {
            var (x, alpha, beta) = (a.Number(0), a.Number(1), a.Number(2));
            var (from, to) = (a.Has(3) ? a.Number(3) : 0, a.Has(4) ? a.Number(4) : 1);
            if (a.Failed)
                return a.Failure;
            return BetaOf(x, alpha, beta, from, to, cumulative: true);
        });
        // The probability lies strictly between 0 and 1 (measured: BETA.INV(1,2,3) is #NUM!), and a quantile that
        // underflows is #NUM! (measured: BETA.INV(1E-300,0.1,5) and BETA.INV(0.3,1E-300,3)).
        Set("BETA.INV", static (ref Args a) =>
        {
            var (p, alpha, beta) = (a.Number(0), a.Number(1), a.Number(2));
            var (from, to) = (a.Has(3) ? a.Number(3) : 0, a.Has(4) ? a.Number(4) : 1);
            if (a.Failed)
                return a.Failure;
            if (p <= 0 || p >= 1 || alpha <= 0 || beta <= 0 || from >= to)
                return Value.BadNumber;
            var (y, _) = SpecialMath.InverseBeta(alpha, beta, p, 1 - p, SpecialMath.BetaForm.Powers);
            if (y < Arithmetic.Smallest)
                return Value.BadNumber;
            return Arithmetic.Add(from, Arithmetic.Multiply(Arithmetic.Subtract(to, from), y));
        });
        Alias("BETAINV", of: "BETA.INV");
    }

    /// <summary>1 − e^(−x): below ln 2 from e^x − 1, which keeps the digits of a small x (measured: EXPON.DIST(1E-20,1.37,TRUE)
    /// is 1.37E-20), above it as the difference (measured: 1,830 of 2,000 values of EXPON.DIST to the last digit, the
    /// rest one unit in the last place away).</summary>
    static double OneMinusExp(double x) => x < 0.6931471805599453 ? -Extended.ExpMinusOne(-x) : 1 - Extended.Exp(-x);

    /// <summary>x^y as EXP(y·LN(x)) with the processor's functions.</summary>
    static double PowerOf(double x, double y) => Extended.Exp(y * Extended.Log(x));

    /// <summary>The gamma distribution at x/scale (given as <paramref name="x"/>).</summary>
    static Value GammaOf(double x, double shape, double scale, bool cumulative)
    {
        if (cumulative)
            return SpecialMath.Flush(SpecialMath.IncompleteGamma(shape, x).Lower);
        if (x == 0)
            return shape <= 1 ? Value.BadNumber : 0;
        return SpecialMath.Flush(SpecialMath.GammaDensity(shape, x) / scale);
    }

    static Value BetaOf(double x, double alpha, double beta, double from, double to, bool cumulative)
    {
        if (alpha <= 0 || beta <= 0 || x < from || x > to || from >= to)
            return Value.BadNumber;
        var width = to - from;
        var u = (x - from) / width;
        var v = (to - x) / width;
        if (cumulative)
            return SpecialMath.Flush(SpecialMath.IncompleteBeta(alpha, beta, u, v, SpecialMath.BetaForm.Powers).Lower);
        // At an end the density is (α − 1)·ln 0 in the exponent: #NUM! for α ≤ 1, where that is not −∞ (measured:
        // BETA.DIST(0,1,3,FALSE) and BETA.DIST(1,3,1,FALSE)). But Excel looks for 0 and 1 in x as it is given, whatever
        // the bounds are, and takes the density at the ends of other bounds for 0 (measured: BETA.DIST(3,0.5,0.5,FALSE,1,3)
        // is 0, BETA.DIST(1,2,0.5,FALSE,1,3) #NUM!).
        if (x == 0 && alpha <= 1 || x == 1 && beta <= 1)
            return Value.BadNumber;
        if (u == 0 || v == 0)
            return 0;
        var density = SpecialMath.BetaDensity(alpha, beta, u, v, SpecialMath.BetaForm.Powers);
        if (double.IsInfinity(density))
            return Value.BadNumber;
        return SpecialMath.Flush(density / width);
    }

    // ---------------------------------------------------------------------------------------------------------
    // Student's t and the F distribution

    static void RegisterTailed()
    {
        // The degrees of freedom are cut to a whole number (measured: 7.9999998 is 7). The distribution needs at least
        // one and is #NUM! from 10^15 on; the density is #DIV/0! for none and #NUM! below (measured: T.DIST(1.5,-0.5,FALSE)
        // and T.DIST(1.5,-2.5,FALSE)). A t whose square overflows is #NUM! for both (measured: T.DIST(1E300,7,TRUE)
        // and T.DIST(1E300,7,FALSE)).
        Set("T.DIST", static (ref Args a) =>
        {
            var (t, freedom, cumulative) = (a.Number(0), a.Number(1), a.Bool(2));
            if (a.Failed)
                return a.Failure;
            freedom = Math.Truncate(freedom);
            if (!cumulative)
            {
                if (freedom < 0 || double.IsInfinity(t * t))
                    return Value.BadNumber;
                if (freedom == 0)
                    return Value.DivisionByZero;
                return SpecialMath.Flush(SpecialMath.StudentDensity(t, freedom));
            }
            if (!IsFreedom(freedom) || double.IsInfinity(t * t))
                return Value.BadNumber;
            return SpecialMath.Flush(SpecialMath.StudentTails(t, freedom).Lower);
        });
        Set("T.DIST.RT", static (ref Args a) =>
        {
            var (t, freedom) = (a.Number(0), Math.Truncate(a.Number(1)));
            if (a.Failed)
                return a.Failure;
            if (!IsFreedom(freedom) || double.IsInfinity(t * t))
                return Value.BadNumber;
            return SpecialMath.Flush(SpecialMath.StudentTails(t, freedom).Upper);
        });
        Set("T.DIST.2T", static (ref Args a) =>
        {
            var (t, freedom) = (a.Number(0), Math.Truncate(a.Number(1)));
            if (a.Failed)
                return a.Failure;
            if (t < 0 || !IsFreedom(freedom) || double.IsInfinity(t * t))
                return Value.BadNumber;
            return SpecialMath.Flush(2 * SpecialMath.StudentTails(t, freedom).Upper);
        });
        // TDIST reads its tails the old way, a number just below a whole one being that one (measured: 2.9999998 is
        // #NUM!, 2.9999997 is 2).
        Set("TDIST", static (ref Args a) =>
        {
            var (t, freedom, tails) = (a.Number(0), Math.Truncate(a.Number(1)), Arithmetic.Near(a.Number(2)));
            if (a.Failed)
                return a.Failure;
            if (t < 0 || !IsFreedom(freedom) || tails is not (1 or 2) || double.IsInfinity(t * t))
                return Value.BadNumber;
            return SpecialMath.Flush(tails * SpecialMath.StudentTails(t, freedom).Upper);
        });
        // A probability of 0 is #DIV/0! for one degree of freedom, where the quantile is 1/tan(0), and #NUM! for more
        // (measured: T.INV(0,1) and T.INV(0,2)).
        Set("T.INV", static (ref Args a) =>
        {
            var (p, freedom) = (a.Number(0), Math.Truncate(a.Number(1)));
            if (a.Failed)
                return a.Failure;
            if (p < 0 || p >= 1 || !IsFreedom(freedom))
                return Value.BadNumber;
            if (p == 0)
                return freedom == 1 ? Value.DivisionByZero : Value.BadNumber;
            // one degree of freedom: the Cauchy distribution's quantile from the nearer tail (measured: all of 1,500)
            if (freedom == 1 && p != 0.5)
                return p < 0.5 ? -1 / Tangent(Math.PI * p) : 1 / Tangent(Math.PI * (1 - p));
            return SpecialMath.Flush(StudentInverse(p, 1 - p, freedom));
        });
        // Both tails together, up to 2: a probability above 1 gives the quantile below the mean (measured:
        // T.INV.2T(1.1,1) is -0.15838444032453658).
        Set("T.INV.2T", static (ref Args a) =>
        {
            var (p, freedom) = (a.Number(0), Math.Truncate(a.Number(1)));
            if (a.Failed)
                return a.Failure;
            if (p < 0 || p >= 2 || !IsFreedom(freedom))
                return Value.BadNumber;
            if (p == 0)
                return freedom == 1 ? Value.DivisionByZero : Value.BadNumber;
            if (freedom == 1 && p != 1)
                return 1 / Tangent(Math.PI * p / 2);
            return SpecialMath.Flush(StudentInverse(1 - p / 2, p / 2, freedom));
        });
        Alias("TINV", of: "T.INV.2T");
        // Where d1·x overflows the distribution is #DIV/0! and the density #NUM! (measured: F.DIST(1E300,1E10,5,TRUE)
        // and FALSE); where d1·x/(d1·x + d2) falls below the smallest number the distribution is #NUM! and the density
        // 0 (measured: F.DIST(1E-300,5,1E10,TRUE) and FALSE).
        Set("F.DIST", static (ref Args a) =>
        {
            var (x, first, second, cumulative) = (a.Number(0), Math.Truncate(a.Number(1)), Math.Truncate(a.Number(2)), a.Bool(3));
            if (a.Failed)
                return a.Failure;
            if (x < 0 || !IsFreedom(first) || !IsFreedom(second))
                return Value.BadNumber;
            if (double.IsInfinity(first * x))
                return cumulative ? Value.DivisionByZero : Value.BadNumber;
            if (cumulative)
                return FisherTails(x, first, second, upper: false);
            return FisherDensity(x, first, second);
        });
        Set("F.DIST.RT", static (ref Args a) =>
        {
            var (x, first, second) = (a.Number(0), Math.Truncate(a.Number(1)), Math.Truncate(a.Number(2)));
            if (a.Failed)
                return a.Failure;
            if (x < 0 || !IsFreedom(first) || !IsFreedom(second))
                return Value.BadNumber;
            if (double.IsInfinity(first * x))
                return Value.DivisionByZero;
            return FisherTails(x, first, second, upper: true);
        });
        Alias("FDIST", of: "F.DIST.RT");
        Set("F.INV", static (ref Args a) =>
        {
            var (p, first, second) = (a.Number(0), Math.Truncate(a.Number(1)), Math.Truncate(a.Number(2)));
            if (a.Failed)
                return a.Failure;
            if (p < 0 || p >= 1 || !IsFreedom(first) || !IsFreedom(second))
                return Value.BadNumber;
            return SpecialMath.Flush(FisherInverse(p, 1 - p, first, second));
        });
        Set("F.INV.RT", static (ref Args a) =>
        {
            var (q, first, second) = (a.Number(0), Math.Truncate(a.Number(1)), Math.Truncate(a.Number(2)));
            if (a.Failed)
                return a.Failure;
            if (q <= 0 || q > 1 || !IsFreedom(first) || !IsFreedom(second))
                return Value.BadNumber;
            return SpecialMath.Flush(FisherInverse(1 - q, q, first, second));
        });
        Alias("FINV", of: "F.INV.RT");
    }

    /// <summary>Degrees of freedom from 1 to 10^10.</summary>
    static bool IsFreedom(double freedom) => freedom >= 1 && freedom <= 1e10;

    /// <summary>The tangent as the processor finds it.</summary>
    static double Tangent(double x) => Extended.Circular(x, 2);

    /// <summary>The t where the lower tail of Student's t distribution is p (its upper one q), through the inverse of
    /// the incomplete beta function: the tail beyond |t| is ½·I_x(n/2, ½) with x = n/(n + t²). Excel takes t² as
    /// (1/x − 1)·n from the double x, which loses digits where x is near 1, for many degrees of freedom (measured:
    /// 4,263 of 6,000 quantiles to the last digit that way, T.INV(0.1,1E10) is -1.2815518424115688 where the true
    /// quantile is -1.28155156546); only for tails beyond 0.45 does it keep them.</summary>
    static double StudentInverse(double p, double q, double freedom)
    {
        if (p == q)
            return 0;
        var tail = Math.Min(p, q);
        var (x, y) = SpecialMath.InverseBeta(freedom / 2, 0.5, 2 * tail, 1 - 2 * tail);
        var t = Math.Sqrt(tail > 0.45 ? freedom * (y / x) : (1 / x - 1) * freedom);
        return p < q ? -t : t;
    }

    /// <summary>A tail of the F distribution, or #NUM! where u underflows.</summary>
    static Value FisherTails(double x, double first, double second, bool upper)
    {
        var product = first * x;
        var u = product / (product + second);
        if (u > 0 && u < Arithmetic.Smallest)
            return Value.BadNumber;
        var (lower, rest) = FisherTailPair(x, first, second);
        return SpecialMath.Flush(upper ? rest : lower);
    }

    /// <summary>The two tails of the F distribution: I_u(d1/2, d2/2) with u = d1·x/(d1·x + d2), and its complement.</summary>
    static (double Lower, double Upper) FisherTailPair(double x, double first, double second)
    {
        var product = first * x;
        var u = product / (product + second);
        var v = second / (product + second);
        if (double.IsInfinity(product))
            (u, v) = (1, 0);
        return SpecialMath.IncompleteBeta(first / 2, second / 2, u, v);
    }

    static Value FisherDensity(double x, double first, double second)
    {
        if (x == 0)
            return first < 2 ? Value.BadNumber : first == 2 ? 1 : 0;
        var product = first * x;
        var u = product / (product + second);
        var v = second / (product + second);
        if (u < Arithmetic.Smallest)
            return 0;
        // the beta density at u times du/dx = d1·d2/(d1·x + d2)²
        var density = SpecialMath.BetaDensity(first / 2, second / 2, u, v) * first / (product + second) * v;
        return SpecialMath.Flush(density);
    }

    static double FisherInverse(double p, double q, double first, double second)
    {
        if (p == 0)
            return 0;
        var (u, v) = SpecialMath.InverseBeta(first / 2, second / 2, p, q);
        return second * u / (first * v);
    }

    // ---------------------------------------------------------------------------------------------------------
    // Binomial, negative binomial, hypergeometric, Poisson

    static void RegisterDiscrete()
    {
        // Counts are cut to whole numbers, but a count below zero is #NUM! before it is cut (measured:
        // BINOM.DIST(-0.5,10,0.3,TRUE)).
        Set("BINOM.DIST", static (ref Args a) =>
        {
            var (k, n, p, cumulative) = (a.Number(0), a.Number(1), a.Number(2), a.Bool(3));
            if (a.Failed)
                return a.Failure;
            return BinomialOf(k, n, p, cumulative);
        });
        Alias("BINOMDIST", of: "BINOM.DIST");
        Set("BINOM.DIST.RANGE", static (ref Args a) =>
        {
            var (n, p, from) = (a.Number(0), a.Number(1), a.Number(2));
            var to = a.Has(3) ? a.Number(3) : from;
            if (a.Failed)
                return a.Failure;
            if (n < 0 || p < 0 || p > 1 || from < 0 || to < 0)
                return Value.BadNumber;
            (n, from, to) = (Math.Truncate(n), Math.Truncate(from), Math.Truncate(to));
            if (from > n || to > n || from > to || n >= int.MaxValue)
                return Value.BadNumber;
            if (from == to)
                return SpecialMath.Flush(SpecialMath.BinomialMass(from, n, p, 1 - p));
            var sum = 0.0;
            for (var k = from; k <= to; k++)
                sum += SpecialMath.BinomialMass(k, n, p, 1 - p);
            return SpecialMath.Flush(sum);
        });
        // The smallest number of successes whose cumulative probability reaches alpha.
        Set("BINOM.INV", static (ref Args a) =>
        {
            var (n, p, alpha) = (a.Number(0), a.Number(1), a.Number(2));
            if (a.Failed)
                return a.Failure;
            if (n < 0 || p <= 0 || p >= 1 || alpha <= 0 || alpha >= 1)
                return Value.BadNumber;
            n = Math.Truncate(n);
            if (n >= int.MaxValue)
                return Value.BadNumber;
            var q = 1 - p;
            // from the normal approximation, then step by step to the first count that reaches alpha
            var guess = Math.Floor(n * p + SpecialMath.NormalQuantile(alpha) * Math.Sqrt(n * p * q));
            var k = Math.Clamp(guess, 0, n);
            if (BinomialLower(k, n, p) >= alpha)
            {
                while (k > 0 && BinomialLower(k - 1, n, p) >= alpha)
                    k--;
            }
            else
            {
                while (k < n && BinomialLower(k, n, p) < alpha)
                    k++;
            }
            return k;
        });
        Alias("CRITBINOM", of: "BINOM.INV");
        // The distribution is I_p(s, k + 1), the mass p/(k + s) times the beta density at p (measured: both to the
        // last digit with BETA.DIST).
        Set("NEGBINOM.DIST", static (ref Args a) =>
        {
            var (k, s, p, cumulative) = (a.Number(0), a.Number(1), a.Number(2), a.Bool(3));
            if (a.Failed)
                return a.Failure;
            return NegativeBinomialOf(k, s, p, cumulative);
        });
        Set("NEGBINOMDIST", static (ref Args a) =>
        {
            var (k, s, p) = (a.Number(0), a.Number(1), a.Number(2));
            if (a.Failed)
                return a.Failure;
            return NegativeBinomialOf(k, s, p, cumulative: false);
        });
        Set("HYPGEOM.DIST", static (ref Args a) =>
        {
            var (k, n, successes, population, cumulative) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3), a.Bool(4));
            if (a.Failed)
                return a.Failure;
            return HypergeometricOf(k, n, successes, population, cumulative);
        });
        Set("HYPGEOMDIST", static (ref Args a) =>
        {
            var (k, n, successes, population) = (a.Number(0), a.Number(1), a.Number(2), a.Number(3));
            if (a.Failed)
                return a.Failure;
            return HypergeometricOf(k, n, successes, population, cumulative: false);
        });
        // The distribution is the upper incomplete gamma function Q(k + 1, mean).
        Set("POISSON.DIST", static (ref Args a) =>
        {
            var (k, mean, cumulative) = (a.Number(0), a.Number(1), a.Bool(2));
            if (a.Failed)
                return a.Failure;
            if (k < 0)
                return Value.BadNumber;
            k = Math.Truncate(k);
            // For no event it is e^-mean before the mean is looked at (measured: POISSON.DIST(0,-2,TRUE) is e^2).
            if (k == 0 && mean < 0)
                return Value.Of(FinanceMath.Exp(-mean));
            if (mean < 0)
                return Value.BadNumber;
            if (cumulative)
                return mean == 0 ? 1 : SpecialMath.Flush(SpecialMath.IncompleteGamma(k + 1, mean).Upper);
            return SpecialMath.Flush(SpecialMath.PoissonMass(k, mean));
        });
        Alias("POISSON", of: "POISSON.DIST");
    }

    /// <summary>The binomial distribution; the trials are a count below 2^31 − 1 (measured: BINOM.DIST(3,2147483646,1E-9,FALSE)
    /// is 0.19275162494363351, BINOM.DIST(3,2147483647,1E-9,FALSE) is #NUM!).</summary>
    static Value BinomialOf(double k, double n, double p, bool cumulative)
    {
        if (k < 0 || n < 0 || p < 0 || p > 1)
            return Value.BadNumber;
        (k, n) = (Math.Truncate(k), Math.Truncate(n));
        if (k > n || n >= int.MaxValue)
            return Value.BadNumber;
        if (cumulative)
            return SpecialMath.Flush(BinomialLower(k, n, p));
        // No success is (1 − p)^n through the logarithm: #NUM! where that is 0 to a power, and not taken for 0 where it is
        // too small for a cell to hold (measured: BINOM.DIST(0,5,1,FALSE), BINOM.DIST(0,1030,0.5,FALSE) is 8.69E-311).
        if (k == 0 && n > 0)
            return p == 1 ? Value.BadNumber : Value.Raw(SpecialMath.BinomialMass(k, n, p, 1 - p));
        return SpecialMath.Flush(SpecialMath.BinomialMass(k, n, p, 1 - p));
    }

    /// <summary>The probability of at most k successes, I_(1−p)(n − k, k + 1) (measured: to the last digit with
    /// BETA.DIST); for none it is the probability of none (measured: BINOM.DIST(0,10,0.3,TRUE) is
    /// BINOM.DIST(0,10,0.3,FALSE), BINOM.INV(10,0.3,0.0282475249) is 1).</summary>
    static double BinomialLower(double k, double n, double p)
    {
        if (k >= n || p == 0)
            return 1;
        if (p == 1)
            return 0;
        if (k == 0)
            return SpecialMath.BinomialMass(0, n, p, 1 - p);
        return SpecialMath.IncompleteBeta(n - k, k + 1, 1 - p, p).Lower;
    }

    static Value NegativeBinomialOf(double k, double s, double p, bool cumulative)
    {
        if (k < 0 || s < 1 || p <= 0 || p >= 1)
            return Value.BadNumber;
        (k, s) = (Math.Truncate(k), Math.Truncate(s));
        if (cumulative)
            return SpecialMath.Flush(SpecialMath.IncompleteBeta(s, k + 1, p, 1 - p, SpecialMath.BetaForm.Logarithms).Lower);
        return SpecialMath.Flush(p / (k + s) * SpecialMath.BetaDensity(s, k + 1, p, 1 - p, SpecialMath.BetaForm.Logarithms));
    }

    /// <summary>The probability of k successes in a sample of n drawn from a population with the given number of
    /// successes, the product and quotient of three binomial probabilities at the sampling fraction (Loader's
    /// method). A k outside what the sample can hold has the probability 0.</summary>
    static Value HypergeometricOf(double k, double n, double successes, double population, bool cumulative)
    {
        if (k < 0 || n < 0 || successes < 0 || population <= 0)
            return Value.BadNumber;
        (k, n, successes, population) = (Math.Truncate(k), Math.Truncate(n), Math.Truncate(successes), Math.Truncate(population));
        // the population is a count below 2^31 − 1, as BINOM.DIST's trials (measured: HYPGEOM.DIST(3,10,20,2147483647,FALSE))
        if (n > population || successes > population || population >= int.MaxValue)
            return Value.BadNumber;
        var lowest = Math.Max(0, n + successes - population);
        var highest = Math.Min(n, successes);
        if (!cumulative)
            return k < lowest || k > highest ? 0 : SpecialMath.Flush(HypergeometricMass(k, n, successes, population));
        if (k < lowest)
            return 0;
        if (k >= highest)
            return 1;
        var sum = 0.0;
        for (var i = lowest; i <= k; i++)
            sum += HypergeometricMass(i, n, successes, population);
        return SpecialMath.Flush(Math.Min(sum, 1));
    }

    static double HypergeometricMass(double k, double n, double successes, double population)
    {
        var p = n / population;
        var q = (population - n) / population;
        var first = SpecialMath.BinomialMass(k, successes, p, q);
        var second = SpecialMath.BinomialMass(n - k, population - successes, p, q);
        var all = SpecialMath.BinomialMass(n, population, p, q);
        return first * second / all;
    }
}
