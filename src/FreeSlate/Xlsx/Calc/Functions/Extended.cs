namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// The sines, arc tangents, powers of e and logarithms Excel's angle functions are made of, with the last digits Excel
/// gives them: those of the processor's own instructions, which calculate in 64 binary digits. Their result is rounded
/// into 64 digits and from there into the 53 of a double (twice, as <see cref="Arithmetic"/> describes), and π, log2(e)
/// and ln(2) enter them as held in 64 digits. Measured with tens of thousands of results of the angle functions
/// (tests/corpus/xlsx/questions/math): the true values rounded once miss one in a few dozen, these agree but for the
/// few last digits named where they are used. The values are found with numbers of about 106 binary digits, each the
/// sum of two doubles (Dekker's double-double arithmetic, with Knuth's exact sum and the fused multiply-add for the
/// exact product), from Taylor series and one step of Newton's method.
/// </summary>
static class Extended
{
    /// <summary>A number as the sum of two doubles, the second smaller than a unit in the last place of the first.</summary>
    readonly struct Pair(double hi, double lo)
    {
        public readonly double Hi = hi, Lo = lo;

        public static implicit operator Pair(double value) => new(value, 0);

        /// <summary>The sum of two doubles and what it lacks of the true sum, exactly (Knuth's two-sum).</summary>
        public static Pair Sum(double a, double b)
        {
            var sum = a + b;
            var part = sum - a;
            return new(sum, a - (sum - part) + (b - part));
        }

        /// <summary>The same where the first is the larger in size (Dekker's fast two-sum).</summary>
        static Pair Fast(double a, double b)
        {
            var sum = a + b;
            return new(sum, b - (sum - a));
        }

        public static Pair operator -(Pair a) => new(-a.Hi, -a.Lo);

        public static Pair operator +(Pair a, Pair b)
        {
            var high = Sum(a.Hi, b.Hi);
            var low = Sum(a.Lo, b.Lo);
            var sum = Fast(high.Hi, high.Lo + low.Hi);
            return Fast(sum.Hi, sum.Lo + low.Lo);
        }

        public static Pair operator -(Pair a, Pair b) => a + -b;

        public static Pair operator *(Pair a, Pair b)
        {
            var product = a.Hi * b.Hi;
            return Fast(product, Math.FusedMultiplyAdd(a.Hi, b.Hi, -product) + (a.Hi * b.Lo + a.Lo * b.Hi));
        }

        public static Pair operator /(Pair a, Pair b)
        {
            // Three quotients of doubles, each of what the ones before leave over.
            var first = a.Hi / b.Hi;
            var rest = a - b * first;
            var second = rest.Hi / b.Hi;
            rest -= b * second;
            return Fast(first, second) + rest.Hi / b.Hi;
        }
    }

    /// <summary>
    /// A value rounded into 64 binary digits and from there into 53: <see cref="Pair.Hi"/> is the nearest double to it,
    /// and where the value lies within a 2048th of half a step from the middle between that and its neighbour, 64 digits
    /// hold the middle itself, which goes to the one of the two whose last digit is zero.
    /// </summary>
    static double Twice(Pair value)
    {
        var (result, rest) = (value.Hi, value.Lo);
        if (rest == 0 || !double.IsFinite(result) || Math.Abs(result) < 1E-290)
            return result;
        var next = rest > 0 ? Math.BitIncrement(result) : Math.BitDecrement(result);
        if (!double.IsFinite(next))
            return result;
        var half = Math.Abs(next - result) * 0.5;
        if (Math.Abs(rest) < half - half * (1.0 / 2048))
            return result;
        return (BitConverter.DoubleToInt64Bits(result) & 1) == 0 ? result : next;
    }

    // π as the processor holds it, in 64 binary digits: PiDigits × 2^-62, a little more than π. Half of it in three
    // parts of 26, 26 and 12 digits, so that a whole number below 2^27 times each part is a double, exactly.
    const ulong PiDigits = 0xC90FDAA22168C235;
    static readonly double half1 = Math.ScaleB(PiDigits >> 38, -25);
    static readonly double half2 = Math.ScaleB((PiDigits >> 12) & 0x3FFFFFF, -51);
    static readonly double half3 = Math.ScaleB(PiDigits & 0xFFF, -63);
    static readonly Pair quarter = new((half1 + half2) / 2, half3 / 2);

    /// <summary>
    /// The sine (0), cosine (1) or tangent (2) of a number below 2^27 in size, as the processor finds it: the nearest
    /// multiple of its π/2 is taken away exactly and the function of what is left calculated in that quadrant
    /// (measured: SIN(PI()) is 1.22514845490862E-16, the distance from the double π to the 64 digits one, where the
    /// true sine is 1.2246467991473532E-16; TAN(PI()/2) is 16324552277619072).
    /// </summary>
    public static double Circular(double x, int which)
    {
        var turns = Math.Round(x / (Math.PI / 2));
        var rest = Reduce(x, turns);
        // The double π/2 differs from the processor's: near the middle between two multiples the other one may be nearer.
        if ((rest - quarter).Hi > 0)
            rest = Reduce(x, ++turns);
        else if ((rest + quarter).Hi < 0)
            rest = Reduce(x, --turns);
        var (sin, cos) = SinCos(rest);
        var quadrant = (int)((long)turns & 3);
        var value = which switch
        {
            0 => quadrant switch { 0 => sin, 1 => cos, 2 => -sin, _ => -cos },
            1 => quadrant switch { 0 => cos, 1 => -sin, 2 => -cos, _ => sin },
            _ => (quadrant & 1) == 0 ? sin / cos : -(cos / sin),
        };
        return Twice(value) + 0.0;
    }

    /// <summary>
    /// A number less a whole multiple of the processor's π/2, exactly: what is left is a multiple of 2^-63 below 1 in
    /// size and fits into a pair.
    /// </summary>
    static Pair Reduce(double x, double turns) => Pair.Sum(x, -turns * half1) - turns * half2 - turns * half3;

    /// <summary>The sine and cosine of a number below 1 in size, from their Taylor series.</summary>
    static (Pair Sin, Pair Cos) SinCos(Pair r)
    {
        var square = r * r;
        Pair sin = r, cos = 1, odd = r, even = 1;
        for (var n = 2; n < 80; n += 2)
        {
            even = -(even * square) / (n - 1.0) / n;
            odd = -(odd * square) / (double)n / (n + 1.0);
            cos += even;
            sin += odd;
            if (Math.Abs(even.Hi) < 1E-34 && Math.Abs(odd.Hi) <= Math.Abs(sin.Hi) * 1E-34)
                break;
        }
        return (sin, cos);
    }

    static readonly Pair halfPi = new(1.5707963267948966, 6.123233995736766E-17);

    /// <summary>
    /// The arc tangent, rounded twice (measured with 4,200 arguments from 2^-1023 to 1E300: all but 70.625, where Excel's
    /// last digit is one higher).
    /// </summary>
    public static double Atan(double x)
    {
        var size = Math.Abs(x);
        // Below this the arc tangent differs from the number by less than 64 digits show.
        if (size < 1E-100 || double.IsNaN(size))
            return x;
        if (double.IsInfinity(size))
            return Math.CopySign(Math.PI / 2, x);
        var angle = size <= 1 ? AtanUpToOne(size) : halfPi - AtanUpToOne((Pair)1 / size);
        return Math.CopySign(Twice(angle), x);
    }

    /// <summary>
    /// The arc tangent of a number from 0 to 1: the double's, made exact by one step of Newton's method on the tangent.
    /// </summary>
    static Pair AtanUpToOne(Pair z)
    {
        var guess = Math.Atan(z.Hi);
        var (sin, cos) = SinCos(guess);
        // The tangent of what the guess lacks; that small, it is its own arc tangent to far more than 106 digits.
        var lack = (z * cos - sin) / (cos + z * sin);
        return (Pair)guess + lack;
    }

    /// <summary>The square root, rounded twice.</summary>
    public static double Sqrt(double v)
    {
        if (!(v > 0) || double.IsInfinity(v))
            return Math.Sqrt(v);
        // Scaled up where the rest of a square would fall below the smallest numbers.
        if (v < 1E-270)
            return Math.ScaleB(Sqrt(Math.ScaleB(v, 600)), -300);
        var root = Math.Sqrt(v);
        return Twice(new Pair(root, Math.FusedMultiplyAdd(-root, root, v) / (2 * root)));
    }

    // log2(e) as the processor holds it, in 64 binary digits: Log2EDigits × 2^-63.
    const ulong Log2EDigits = 0xB8AA3B295C17F0BC;
    static readonly Pair ln2 = new(0.6931471805599453, 2.3190468138462996E-17);

    /// <summary>
    /// e to a power as the processor finds it: the power times its log2(e), rounded into 64 digits, is the exponent of
    /// 2, and that power of 2 is rounded twice (measured with COSH and SINH: 4,800 arguments agree, where the true powers
    /// of e miss 74 of 2,502 results of COSH). Infinite where it is too large for a double.
    /// </summary>
    public static double Exp(double x)
    {
        if (x == 0 || double.IsNaN(x))
            return x == 0 ? 1 : x;
        if (Math.Abs(x) > 1000)
            return x > 0 ? double.PositiveInfinity : 0;
        var exponent = TimesLog2E(x);
        // 2 to that power differs from 1 by less than 64 digits show.
        if (Math.Abs(exponent.Hi) < 1E-17)
            return 1;
        var whole = Math.Round(exponent.Hi);
        var power = ExpSeries(Pair.Sum(exponent.Hi - whole, exponent.Lo) * ln2);
        return Twice(new Pair(Math.ScaleB(power.Hi, (int)whole), Math.ScaleB(power.Lo, (int)whole)));
    }

    /// <summary>A number times log2(e), rounded into 64 binary digits as the processor's multiplication does.</summary>
    static Pair TimesLog2E(double x)
    {
        var bits = BitConverter.DoubleToInt64Bits(x);
        var biased = (int)(bits >> 52) & 0x7FF;
        var digits = (ulong)bits & 0xFFFFFFFFFFFFFUL;
        if (biased == 0)
            biased = 1;
        else
            digits |= 1UL << 52;
        // The size of x is digits × 2^(biased - 1075); the product's digits, exactly, then rounded to the nearest of 64
        // digits (the even one in the middle).
        var product = (UInt128)digits * Log2EDigits;
        var scale = biased - 1075 - 63;
        var length = 128 - (int)UInt128.LeadingZeroCount(product);
        if (length > 64)
        {
            var shift = length - 64;
            var kept = product >> shift;
            var rest = product - (kept << shift);
            var half = (UInt128)1 << (shift - 1);
            if (rest > half || rest == half && (kept & 1) == 1)
                kept++;
            scale += shift;
            if (kept >> 64 != 0)
            {
                kept >>= 1;
                scale++;
            }
            product = kept;
        }
        var held = (ulong)product;
        var hi = Math.ScaleB((double)(held & ~0x7FFUL), scale);
        var lo = Math.ScaleB((double)(held & 0x7FFUL), scale);
        return x < 0 ? new Pair(-hi, -lo) : new Pair(hi, lo);
    }

    /// <summary>e to a power below 1 in size, from the Taylor series.</summary>
    static Pair ExpSeries(Pair z)
    {
        Pair sum = 1, term = 1;
        for (var n = 1; n < 80; n++)
        {
            term = term * z / n;
            sum += term;
            if (Math.Abs(term.Hi) < 1E-34)
                break;
        }
        return sum;
    }

    /// <summary>e to a power below 1 in size, less 1, rounded twice.</summary>
    public static double ExpMinusOne(double x)
    {
        Pair sum = x, term = x;
        for (var n = 2; n < 80; n++)
        {
            term = term * x / n;
            sum += term;
            if (Math.Abs(term.Hi) <= Math.Abs(sum.Hi) * 1E-34)
                break;
        }
        return Twice(sum);
    }

    // ln(2) as the processor holds it, in 64 binary digits: Ln2Digits × 2^-64, a little more than ln(2); in two parts
    // that are doubles.
    const ulong Ln2Digits = 0xB17217F7D1CF79AC;
    static readonly Pair ln2Held = new(Math.ScaleB(Ln2Digits & ~0x7FFUL, -64), Math.ScaleB(Ln2Digits & 0x7FFUL, -64));

    /// <summary>
    /// The natural logarithm as the processor finds it: the logarithm to base 2 times its ln(2), rounded twice
    /// (measured with ATANH: 0.159 is 0.16036059168340186, the true logarithm rounded twice gives 0.16036059168340183).
    /// Not a number for zero, numbers below and infinity.
    /// </summary>
    public static double Log(double v) => !(v > 0) || double.IsInfinity(v) ? double.NaN : Twice(ln2Held * Log2(v));

    // log10(2) as the processor holds it, in 64 binary digits: Lg2Digits × 2^-65, a little more than log10(2).
    const ulong Lg2Digits = 0x9A209A84FBCFF799;
    static readonly Pair lg2Held = new(Math.ScaleB(Lg2Digits & ~0x7FFUL, -65), Math.ScaleB(Lg2Digits & 0x7FFUL, -65));

    /// <summary>
    /// The logarithm to base 10 as the processor finds it: the logarithm to base 2 times its log10(2), rounded twice
    /// (measured: all 2,680 results of LOG10 asked agree, where the true logarithms rounded once miss 2). Not a number
    /// for zero, numbers below and infinity.
    /// </summary>
    public static double Log10(double v) => !(v > 0) || double.IsInfinity(v) ? double.NaN : Twice(lg2Held * Log2(v));

    /// <summary>The logarithm to base 2 of a positive number, to about 106 binary digits.</summary>
    static Pair Log2(double v)
    {
        // v = m × 2^exponent with m from √½ to √2, and ln(m) = 2 atanh((m - 1) / (m + 1)) from its series.
        var exponent = Math.ILogB(v);
        var m = Math.ScaleB(v, -exponent);
        if (m > 1.4142135623730951)
        {
            m /= 2;
            exponent++;
        }
        var u = (Pair)(m - 1) / Pair.Sum(m, 1);
        var square = u * u;
        Pair sum = u, power = u;
        for (var n = 3; n < 200; n += 2)
        {
            power *= square;
            var term = power / n;
            sum += term;
            if (Math.Abs(term.Hi) <= Math.Abs(sum.Hi) * 1E-34)
                break;
        }
        return (Pair)exponent + (sum + sum) / ln2;
    }
}
