namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// The elementary functions behind the complex functions, each result the double nearest to the true value: that is
/// what Excel's complex functions come to nearly everywhere (measured: IMEXP, IMSIN and IMCOS agree with it to the
/// last digit in all 946 values asked). The sine and cosine take the remainder of the angle by the π of the
/// processor's FLDPI, 64 binary digits, not by the true π (measured: IMPOWER("1E300i",1) is
/// "6,1257422745431E+283+1E+300i"; the true π gives 6,12323399573677E+283). Calculated with pairs of doubles, about 106
/// binary digits (Dekker's exact products, Knuth's exact sums): Taylor's series for exp, sin and cos, the series of
/// atanh for the logarithm, one step of Newton for the arc tangent. The same in every runtime, as no library function
/// decides a digit.
/// </summary>
static class ComplexMath
{
    /// <summary>A number as the sum of two doubles, the second less than half a step of the first.</summary>
    readonly struct Pair(double high, double low)
    {
        public readonly double High = high, Low = low;
    }

    static Pair Sum(double a, double b)
    {
        var s = a + b;
        var v = s - a;
        return new(s, a - (s - v) + (b - v));
    }

    /// <summary>The sum where the first is the larger: what the rounded sum lacks is exact.</summary>
    static Pair Normal(double a, double b)
    {
        var s = a + b;
        return new(s, b - (s - a));
    }

    static Pair Product(double a, double b)
    {
        var p = a * b;
        return new(p, Math.FusedMultiplyAdd(a, b, -p));
    }

    static Pair Add(Pair a, Pair b)
    {
        var s = Sum(a.High, b.High);
        var t = Sum(a.Low, b.Low);
        var u = Normal(s.High, s.Low + t.High);
        return Normal(u.High, u.Low + t.Low);
    }

    static Pair Negate(Pair a) => new(-a.High, -a.Low);

    static Pair Subtract(Pair a, Pair b) => Add(a, Negate(b));

    static Pair Multiply(Pair a, Pair b)
    {
        var p = Product(a.High, b.High);
        return Normal(p.High, p.Low + (a.High * b.Low + a.Low * b.High));
    }

    static Pair Multiply(Pair a, double b)
    {
        var p = Product(a.High, b);
        return Normal(p.High, p.Low + a.Low * b);
    }

    static Pair Divide(Pair a, double b)
    {
        var q = a.High / b;
        var p = Product(q, b);
        // What is left of the dividend; its high part less the product is exact, the two lying so near.
        return Normal(q, (a.High - p.High - p.Low + a.Low) / b);
    }

    static Pair Divide(Pair a, Pair b)
    {
        var q1 = a.High / b.High;
        var r = Subtract(a, Multiply(b, q1));
        var q2 = r.High / b.High;
        r = Subtract(r, Multiply(b, q2));
        return Add(Normal(q1, q2), new Pair(r.High / b.High, 0));
    }

    static Pair Scale(Pair a, int power) => new(Math.ScaleB(a.High, power), Math.ScaleB(a.Low, power));

    // ln 2 in three parts.
    const double Ln2A = 0.6931471805599453, Ln2B = 2.3190468138462996e-17, Ln2C = 5.707708438416212e-34;

    /// <summary>e^x as m·2^k, m a pair between √½ and √2.</summary>
    static Pair Exp(double x, out int k)
    {
        k = (int)Math.Round(x * 1.4426950408889634);
        // x − k·ln 2 to some 106 binary digits: x less the high part of the first product is exact, the two lying near.
        var p = Product(k, Ln2A);
        var r = Sum(x - p.High, -p.Low);
        r = Subtract(r, Product(k, Ln2B));
        r = Add(r, new Pair(-(k * Ln2C), 0));
        var term = new Pair(1, 0);
        var sum = term;
        for (var n = 1; n < 40; n++)
        {
            term = Divide(Multiply(term, r), n);
            sum = Add(sum, term);
            if (Math.Abs(term.High) < 1e-34)
                break;
        }
        return sum;
    }

    /// <summary>e^x.</summary>
    public static double Exp(double x)
    {
        if (double.IsNaN(x))
            return x;
        if (x > 709.782712893384)
            return double.PositiveInfinity;
        if (x < -745.2)
            return 0;
        var m = Exp(x, out var k);
        return Math.ScaleB(m.High, k);
    }

    /// <summary>e^x − 1, also where x is near zero.</summary>
    public static double ExpMinusOne(double x)
    {
        if (double.IsNaN(x) || x == 0)
            return x;
        if (x > 709.782712893384)
            return double.PositiveInfinity;
        if (x < -40)
            return -1;
        if (Math.Abs(x) < 0.25)
        {
            var p = new Pair(x, 0);
            var term = p;
            var sum = p;
            for (var n = 2; n < 40; n++)
            {
                term = Divide(Multiply(term, p), n);
                sum = Add(sum, term);
                if (Math.Abs(term.High) <= 1e-34 * Math.Abs(sum.High))
                    break;
            }
            return sum.High;
        }
        var m = Exp(x, out var k);
        return Add(Scale(m, k), new Pair(-1, 0)).High;
    }

    /// <summary>y·e^a/2, without the overflow of e^a on the way.</summary>
    public static double HalfExpTimes(double a, double y)
    {
        if (double.IsNaN(a) || double.IsNaN(y))
            return double.NaN;
        if (a > 1500)
            return y == 0 ? 0 : y * double.PositiveInfinity;
        var m = Exp(a, out var k);
        return Math.ScaleB(Multiply(m, y).High, k - 1);
    }

    /// <summary>The natural logarithm of a positive number.</summary>
    public static double Log(double x)
    {
        if (!(x > 0))
            return x == 0 ? double.NegativeInfinity : double.NaN;
        if (double.IsPositiveInfinity(x))
            return x;
        var e = Math.ILogB(x);
        var m = Math.ScaleB(x, -e);
        if (m > 1.4142135623730951)
        {
            m *= 0.5;
            e++;
        }
        // ln m = 2 atanh s, s = (m − 1)/(m + 1), below 0.172; m − 1 is exact.
        var s = Divide(new Pair(m - 1, 0), Sum(m, 1));
        var sum = s;
        if (s.High != 0)
        {
            var s2 = Multiply(s, s);
            var power = s;
            for (var n = 3; n < 120; n += 2)
            {
                power = Multiply(power, s2);
                var term = Divide(power, n);
                sum = Add(sum, term);
                if (Math.Abs(term.High) <= 1e-34 * Math.Abs(sum.High))
                    break;
            }
        }
        var whole = Add(Product(e, Ln2A), Product(e, Ln2B));
        whole = Add(whole, new Pair(e * Ln2C, 0));
        return Add(whole, Scale(sum, 1)).High;
    }

    // The processor's π/2, 0xC90FDAA22168C235·2^-63, in parts of 24, 24 and 16 binary digits: their products with a
    // whole number below 2^29 are exact.
    const double HalfPiA = 1.570796251296997, HalfPiB = 7.549789415861596e-08, HalfPiC = 5.3903279409461824e-15;

    /// <summary>x less the nearest multiple of the processor's π/2, and which multiple modulo 4; for |x| below 2^29.</summary>
    static Pair Reduce(double x, out int quadrant)
    {
        var k = Math.Round(x / 1.5707963267948966);
        var r = Sum(x - k * HalfPiA, -(k * HalfPiB));
        r = Add(r, new Pair(-(k * HalfPiC), 0));
        quadrant = (int)((long)k & 3);
        return r;
    }

    static Pair SinSeries(Pair r)
    {
        var r2 = Multiply(r, r);
        var term = r;
        var sum = r;
        for (var n = 2; n < 60; n += 2)
        {
            term = Divide(Multiply(term, r2), -(double)(n * (n + 1)));
            sum = Add(sum, term);
            if (Math.Abs(term.High) <= 1e-34 * Math.Abs(sum.High))
                break;
        }
        return sum;
    }

    static Pair CosSeries(Pair r)
    {
        var r2 = Multiply(r, r);
        var term = new Pair(1, 0);
        var sum = term;
        for (var n = 1; n < 60; n += 2)
        {
            term = Divide(Multiply(term, r2), -(double)(n * (n + 1)));
            sum = Add(sum, term);
            if (Math.Abs(term.High) <= 1e-34)
                break;
        }
        return sum;
    }

    /// <summary>sin x and cos x for |x| below 2^29, the angle reduced by the processor's π.</summary>
    static void SinCos(double x, out Pair sin, out Pair cos)
    {
        var r = Reduce(x, out var quadrant);
        var s = SinSeries(r);
        var c = CosSeries(r);
        (sin, cos) = quadrant switch
        {
            0 => (s, c),
            1 => (c, Negate(s)),
            2 => (Negate(s), Negate(c)),
            _ => (Negate(c), s),
        };
    }

    /// <summary>The sine of an angle below 2^29.</summary>
    public static double Sin(double x)
    {
        SinCos(x, out var sin, out _);
        return sin.High;
    }

    /// <summary>The cosine of an angle below 2^29.</summary>
    public static double Cos(double x)
    {
        SinCos(x, out _, out var cos);
        return cos.High;
    }

    /// <summary>The tangent of an angle below 2^29: the quotient of the exact sine and cosine, rounded once.</summary>
    public static double Tan(double x)
    {
        SinCos(x, out var sin, out var cos);
        return Divide(sin, cos).High;
    }

    // π/2 in two parts.
    const double HalfPi = 1.5707963267948966, HalfPiLow = 6.123233995736766e-17;

    /// <summary>The arc tangent.</summary>
    public static double Atan(double x)
    {
        if (double.IsNaN(x) || x == 0)
            return x;
        var a = Math.Abs(x);
        Pair result;
        if (a <= 1)
            result = AtanSmall(new Pair(a, 0));
        else if (double.IsPositiveInfinity(a))
            result = new Pair(HalfPi, HalfPiLow);
        else
            result = Subtract(new Pair(HalfPi, HalfPiLow), AtanSmall(Divide(new Pair(1, 0), new Pair(a, 0))));
        return x < 0 ? -result.High : result.High;
    }

    /// <summary>atan w for |w| up to 1: the library's value made exact by one step, tan(y + d) = w.</summary>
    static Pair AtanSmall(Pair w)
    {
        var y = new Pair(Math.Atan(w.High), 0);
        var s = SinSeries(y);
        var c = CosSeries(y);
        // d = atan((w·cos y − sin y)/(cos y + w·sin y)); d is about a step of y, so its arc tangent is d itself.
        var d = Divide(Subtract(Multiply(w, c), s), Add(c, Multiply(w, s)));
        return Add(y, d);
    }

    /// <summary>The hyperbolic sine.</summary>
    public static double Sinh(double x)
    {
        var a = Math.Abs(x);
        if (double.IsNaN(x) || a < 1.4901161193847656E-08)
            return x;
        double v;
        if (a < 0.5)
        {
            var p = new Pair(a, 0);
            var p2 = Multiply(p, p);
            var term = p;
            var sum = p;
            for (var n = 2; n < 60; n += 2)
            {
                term = Divide(Multiply(term, p2), n * (n + 1));
                sum = Add(sum, term);
                if (Math.Abs(term.High) <= 1e-34 * sum.High)
                    break;
            }
            v = sum.High;
        }
        else if (a > 711)
            v = double.PositiveInfinity;
        else
        {
            var m = Exp(a, out var k);
            if (a > 40)
                v = Math.ScaleB(m.High, k - 1);
            else
            {
                var e = Scale(m, k);
                v = Scale(Subtract(e, Divide(new Pair(1, 0), e)), -1).High;
            }
        }
        return x < 0 ? -v : v;
    }

    /// <summary>The hyperbolic cosine.</summary>
    public static double Cosh(double x)
    {
        var a = Math.Abs(x);
        if (double.IsNaN(x))
            return x;
        if (a < 1.4901161193847656E-08)
            return 1;
        if (a < 0.5)
        {
            var p = new Pair(a, 0);
            var p2 = Multiply(p, p);
            var term = new Pair(1, 0);
            var sum = term;
            for (var n = 1; n < 60; n += 2)
            {
                term = Divide(Multiply(term, p2), n * (n + 1));
                sum = Add(sum, term);
                if (Math.Abs(term.High) <= 1e-34)
                    break;
            }
            return sum.High;
        }
        if (a > 711)
            return double.PositiveInfinity;
        var m = Exp(a, out var k);
        if (a > 40)
            return Math.ScaleB(m.High, k - 1);
        var e = Scale(m, k);
        return Scale(Add(e, Divide(new Pair(1, 0), e)), -1).High;
    }
}
