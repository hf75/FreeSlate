using System.Numerics;

namespace FreeSlate.Xlsx.Calc;

// Counting: factorials, combinations, permutations, common divisors and multiples, power series. Excel counts with
// whole numbers up to 2,147,483,646 and multiplies the factors one by one, each product rounded as its processor rounds
// it in 64 digits before it is kept in 53 (Arithmetic.Multiply): the last digits of COMBIN show it.
static partial class Functions
{
    /// <summary>The largest whole number the counting functions take (measured: COMBIN(2^31-2,1) is 2147483646, COMBIN(2^31-1,1) #NUM!).</summary>
    const double MostCounted = 2147483646;

    /// <summary>The largest whole number GCD and LCM take, and the largest LCM they give: 2^53, beyond which not every whole number is a number.</summary>
    const double MostWhole = 9007199254740992;

    static void RegisterCombinatorics()
    {
        // FACT reads its number as the older functions read a count (2.9999998 is 3, 2.9999997 is 2), but a number
        // below zero, however little, is wrong (measured: FACT(-0.00000000001) is #NUM!, FACT(EXP(-740)) is 1).
        Set("FACT", static (ref Args a) =>
        {
            var x = a.Number(0);
            if (x < 0)
                return Value.BadNumber;
            var n = Arithmetic.Near(x);
            return n > 170 ? Value.BadNumber : Factorial((int)n, 1);
        });
        // FACTDOUBLE goes down to the next whole number, without any room below it (5.99999999999 is 5); -1 and 0 are 1.
        Set("FACTDOUBLE", static (ref Args a) =>
        {
            var n = Math.Floor(a.Number(0));
            if (n < -1)
                return Value.BadNumber;
            // 301!! is beyond the largest number already (measured: FACTDOUBLE(300) is 8.154414069380598E+307).
            return n > 302 ? Value.BadNumber : Factorial((int)n, 2);
        });

        // COMBIN, PERMUT and PERMUTATIONA cut their numbers toward zero; one below zero is wrong even where it is cut to
        // zero, except the count of PERMUTATIONA (measured: COMBIN(-0.5,0) is #NUM!, PERMUTATIONA(3,-0.5) is 1).
        Set("COMBIN", static (ref Args a) =>
        {
            var (n, k) = (a.Number(0), a.Number(1));
            if (n < 0 || k < 0)
                return Value.BadNumber;
            (n, k) = (Math.Truncate(n), Math.Truncate(k));
            return n > MostCounted || k > n ? Value.BadNumber : Choose(n, k);
        });
        // COMBINA is the COMBIN of n+k-1 things: n is cut first (COMBINA(-0.5,0) is 1), and n+k-1 must be counted.
        Set("COMBINA", static (ref Args a) =>
        {
            var (n, k) = (Math.Truncate(a.Number(0)), a.Number(1));
            if (n < 0 || k < 0)
                return Value.BadNumber;
            k = Math.Truncate(k);
            if (n == 0)
                return k == 0 ? 1 : Value.BadNumber;
            return n + k - 1 > MostCounted ? Value.BadNumber : Choose(n + k - 1, k);
        });
        Set("PERMUT", static (ref Args a) =>
        {
            var (n, k) = (a.Number(0), a.Number(1));
            if (n < 0 || k < 0)
                return Value.BadNumber;
            (n, k) = (Math.Truncate(n), Math.Truncate(k));
            if (n > MostCounted || k > n)
                return Value.BadNumber;
            // The factors from the smallest up (measured: PERMUT(24,20) is 2.585201673888498E+22, one more than from the largest down).
            var product = 1.0;
            for (var factor = n - k + 1; factor <= n && !double.IsInfinity(product); factor++)
                product = Arithmetic.Multiply(product, factor);
            return product;
        });
        // n to the power of k as POWER works out a whole power, by squaring (measured: 7^0 to 7^364, and 10^303 to 10^308 exact).
        Set("PERMUTATIONA", static (ref Args a) =>
        {
            var (n, k) = (a.Number(0), Math.Truncate(a.Number(1)));
            if (n < 0 || k < 0)
                return Value.BadNumber;
            n = Math.Truncate(n);
            if (n > MostCounted || k > MostCounted)
                return Value.BadNumber;
            return k == 0 ? 1 : Operators.Power(n, k);
        });

        Set("GCD", static (ref Args a) =>
        {
            var parts = new List<double>();
            if (!Wholes(ref a, parts, out _, out var failure))
                return failure;
            if (!WholeParts(parts, MostWhole, out failure))
                return failure;
            ulong divisor = 0;
            foreach (var part in parts)
                divisor = Divisor(divisor, (ulong)part);
            return divisor;
        });
        Set("LCM", static (ref Args a) =>
        {
            var parts = new List<double>();
            if (!Wholes(ref a, parts, out var zeros, out var failure))
                return failure;
            if (!WholeParts(parts, MostWhole, out failure))
                return failure;
            // A zero anywhere makes the multiple zero, before it could grow too large (measured: LCM(99999989,99999971,0) is 0).
            if (zeros || parts.Contains(0))
                return Value.Zero;
            UInt128 multiple = 1;
            foreach (var part in parts)
            {
                var whole = (ulong)part;
                multiple = multiple / Divisor((ulong)multiple, whole) * whole;
                if (multiple > (UInt128)MostWhole)
                    return Value.BadNumber;
            }
            return (double)(ulong)multiple;
        });
        // The sum's factorial over the factorials of the parts, as long as the sum's factorial is a number (measured:
        // MULTINOMIAL(85,85) is 9.144841845133712E+49, MULTINOMIAL(86,86) #NUM!). Excel works it out with a loss of the
        // last digits that grows with the sum (MULTINOMIAL(5) is 0.9999999999999996, MULTINOMIAL(1,2) 3.0000000000000004,
        // MULTINOMIAL(170) 1.0000000000001974); its way is not found, the result here is the exact one rounded.
        Set("MULTINOMIAL", static (ref Args a) =>
        {
            var parts = new List<double>();
            if (!Wholes(ref a, parts, out _, out var failure))
                return failure;
            if (!WholeParts(parts, 170, out failure))
                return failure;
            BigInteger result = 1;
            var sum = 0;
            foreach (var part in parts)
            {
                // Times the ways to place the next part among those before: C(sum + k, k), one factor at a time.
                var k = (int)part;
                if (sum + k > 170)
                    return Value.BadNumber;
                for (var i = 1; i <= k; i++)
                    result = result * (sum + i) / i;
                sum += k;
            }
            return Rounded(result);
        });

        Set("SERIESSUM", static (ref Args a) =>
        {
            var (x, n, m) = (a.Number(0), a.Number(1), a.Number(2));
            if (a.Failed)
                return a.Failure;
            var coefficients = new List<double>();
            if (!Coefficients(ref a, coefficients, out var failure))
                return failure;
            // The powers go up by the step one after the other (measured: from -3 by 0.7 the sixth power is 0.5 and taken as
            // the square root), each coefficient times its power added in turn.
            var (sum, power) = (0.0, n);
            foreach (var coefficient in coefficients)
            {
                if (!SeriesPower(x, power, out var term))
                    return Value.BadNumber;
                // A negative number has no power that is not whole: that term counts as nothing (measured: SERIESSUM(-2,2,0.5,{1,1}) is 4).
                if (!double.IsNaN(term))
                    sum = Arithmetic.Add(sum, Arithmetic.Multiply(coefficient, term));
                power = Arithmetic.Add(power, m);
            }
            return sum;
        });
    }

    /// <summary>n! or n!! as Excel multiplies it: from the largest factor down (measured: all of FACT(0) to FACT(170)).</summary>
    static double Factorial(int n, int step)
    {
        var product = 1.0;
        for (var factor = n; factor > 1 && !double.IsInfinity(product); factor -= step)
            product = Arithmetic.Multiply(product, factor);
        return product;
    }

    /// <summary>
    /// The number of ways to choose k of n things as Excel works it out: over the smaller of k and n-k, called m here,
    /// the quotients (n-m+i)/(i+1) multiplied in turn for i from 1, and n last (measured: COMBIN(9,3) is
    /// 83.99999999999999, COMBIN(10,4) 209.99999999999997; all 3,521 combinations asked for to the last bit).
    /// </summary>
    static double Choose(double n, double k)
    {
        var m = Math.Min(k, n - k);
        if (m == 0)
            return 1;
        // Every factor is 1 or more: once the product is infinite it stays so, after at most some 520 factors.
        var product = 1.0;
        for (var i = 1.0; i < m && !double.IsInfinity(product); i++)
            product = Arithmetic.Multiply(product, (n - m + i) / (i + 1));
        return Arithmetic.Multiply(product, n);
    }

    /// <summary>The greatest common divisor of two whole numbers, by Euclid's algorithm.</summary>
    static ulong Divisor(ulong a, ulong b)
    {
        while (b != 0)
            (a, b) = (b, a % b);
        return a;
    }

    /// <summary>
    /// The numbers GCD, LCM and MULTINOMIAL are given, as they are. They take texts that read as numbers, written, in
    /// cells and in arrays (GCD({12,"18",24}) is 6), but no logical value anywhere (GCD(TRUE,2) is #VALUE!) and no
    /// range among the items of an array (GCD(OFFSET(C1,{0;2},0)) is #VALUE!). The first argument left empty is #N/A,
    /// a later one is passed over (GCD(,2) is #N/A, LCM(2,,3) 6); so is a single empty cell, while an empty value is a
    /// zero (GCD(+Z99,4) is 4, LCM(+Z99,4) 0) and the empty cells of a range are zeros (LCM(2,Z99) is 2, LCM(C1:C3) with C2 empty 0): those are told by <paramref name="zeros"/>.
    /// Several rectangles are #VALUE!. With no number at all the result is #VALUE! (GCD(Z99)). The first argument that
    /// is no good decides, an error value among them too.
    /// </summary>
    static bool Wholes(ref Args a, List<double> parts, out bool zeros, out Value failure)
    {
        zeros = false;
        failure = default;
        for (var i = 0; i < a.Count; i++)
        {
            ref readonly var argument = ref a[i];
            switch (argument.Kind)
            {
                case Kind.Missing:
                    if (i == 0)
                    {
                        failure = Value.NA;
                        return false;
                    }
                    break;
                case Kind.Empty:
                    parts.Add(0);
                    break;
                case Kind.Reference:
                    var reference = argument.Reference;
                    if (reference.Next != null)
                    {
                        failure = Value.BadValue;
                        return false;
                    }
                    if (reference.IsSingleCell)
                    {
                        var cell = a.E.Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column);
                        if (cell.Kind != Kind.Empty && !Whole(a.E, cell, parts, out failure))
                            return false;
                        break;
                    }
                    var walk = new WholeWalk(parts, a.E);
                    if (!a.E.Scan(reference, ref walk, static (ref WholeWalk w, in Value cell) => w.Take(cell)))
                    {
                        failure = walk.Failure;
                        return false;
                    }
                    if (walk.Cells < a.E.CountCells(reference))
                        zeros = true;
                    break;
                case Kind.Array:
                    var array = argument.Array;
                    foreach (ref readonly var item in array.Held)
                    {
                        if (item.Kind == Kind.Empty)
                            zeros = true;
                        else if (!Whole(a.E, item, parts, out failure))
                            return false;
                    }
                    if (!array.IsDense)
                    {
                        // The items not held are one value: a few of it tell as much as all (more than 170 of a part
                        // above zero are too many for MULTINOMIAL anyway).
                        if (array.Rest.Kind == Kind.Empty)
                            zeros = true;
                        else
                        {
                            var times = Math.Min(array.Count - (long)array.HeldRows * array.HeldColumns, 171);
                            for (var n = 0; n < times; n++)
                            {
                                if (!Whole(a.E, array.Rest, parts, out failure))
                                    return false;
                            }
                        }
                    }
                    break;
                default:
                    if (!Whole(a.E, argument, parts, out failure))
                        return false;
                    break;
            }
        }
        if (parts.Count == 0 && !zeros)
        {
            failure = Value.BadValue;
            return false;
        }
        return true;
    }

    /// <summary>One value given to GCD, LCM or MULTINOMIAL: a number, or a text that reads as one.</summary>
    static bool Whole(Evaluator e, in Value value, List<double> parts, out Value failure)
    {
        failure = default;
        switch (value.Kind)
        {
            case Kind.Number:
                parts.Add(value.Number);
                return true;
            case Kind.Text when e.Lotus:
                parts.Add(0);
                return true;
            case Kind.Text when e.Calc.TryNumber(value.Text, out var number):
                parts.Add(number);
                return true;
            case Kind.Error:
                failure = value;
                return false;
            default:
                failure = Value.BadValue;
                return false;
        }
    }

    /// <summary>The cells of a range given to GCD, LCM or MULTINOMIAL, walked for <see cref="Wholes"/>.</summary>
    struct WholeWalk(List<double> parts, Evaluator e)
    {
        public long Cells;
        public Value Failure;

        public bool Take(in Value cell)
        {
            Cells++;
            switch (cell.Kind)
            {
                case Kind.Number:
                    parts.Add(cell.Number);
                    return true;
                case Kind.Text when e.Lotus:
                    parts.Add(0);
                    return true;
                case Kind.Text when e.Calc.TryNumber(cell.Text, out var number):
                    parts.Add(number);
                    return true;
                case Kind.Error:
                    Failure = cell;
                    return false;
                default:
                    Failure = Value.BadValue;
                    return false;
            }
        }
    }

    /// <summary>
    /// The numbers cut to whole ones: one below zero, however little, is wrong, and so is one that is beyond the
    /// largest taken once it is cut (measured: GCD(2^53,2^53) is 2^53, GCD(2^53+2,4) #NUM!, MULTINOMIAL(170.5) the
    /// same as MULTINOMIAL(170)). This comes after the errors of all arguments (GCD(-1,1/0) is #DIV/0!).
    /// </summary>
    static bool WholeParts(List<double> parts, double most, out Value failure)
    {
        failure = default;
        for (var i = 0; i < parts.Count; i++)
        {
            var part = parts[i];
            if (part < 0 || Math.Truncate(part) > most)
            {
                failure = Value.BadNumber;
                return false;
            }
            parts[i] = Math.Truncate(part);
        }
        return true;
    }

    /// <summary>A whole number as the nearest number to it, halfway ones to the even one.</summary>
    static double Rounded(BigInteger value)
    {
        var length = (int)value.GetBitLength();
        if (length <= 53)
            return (double)(ulong)value;
        // The top 53 digits, the one after them, and whether any below that is set.
        var shift = length - 54;
        var top = (ulong)(value >> shift);
        var below = !(value & ((BigInteger.One << shift) - 1)).IsZero;
        var mantissa = top >> 1;
        if ((top & 1) != 0 && (below || (mantissa & 1) != 0))
            mantissa++;
        return Math.ScaleB(mantissa, shift + 1);
    }

    /// <summary>
    /// The coefficients of SERIESSUM: a number or a text that reads as one written alone, the numbers of a range (its
    /// empty cells passed over: SERIESSUM(2,1,1,C1:C3) with C2 empty is 12*2+24*4) or of an array, row by row. A text
    /// or logical value in a range or an array is #VALUE! (SERIESSUM(2,1,1,{1,"3"})), and so are several rectangles;
    /// the argument left empty is #N/A.
    /// </summary>
    static bool Coefficients(ref Args a, List<double> into, out Value failure)
    {
        failure = default;
        if (a.Count < 4 || a[3].Kind == Kind.Missing)
        {
            failure = Value.NA;
            return false;
        }
        var argument = a[3];
        switch (argument.Kind)
        {
            case Kind.Reference when argument.Reference.Next != null:
                failure = Value.BadValue;
                return false;
            case Kind.Reference:
                var walk = new CoefficientWalk(into);
                if (!a.E.Scan(argument.Reference, ref walk, static (ref CoefficientWalk w, in Value cell) => w.Take(cell)))
                {
                    failure = walk.Failure;
                    return false;
                }
                return true;
            case Kind.Array:
                var array = argument.Array;
                for (long i = 0; i < array.Count; i++)
                {
                    var item = array.At(i);
                    if (item.Kind == Kind.Empty)
                        continue;
                    if (item.Kind != Kind.Number)
                    {
                        failure = item.Kind == Kind.Error ? item : Value.BadValue;
                        return false;
                    }
                    into.Add(item.Number);
                }
                return true;
            case Kind.Number or Kind.Empty:
                into.Add(argument.Number);
                return true;
            case Kind.Text when a.E.Calc.TryNumber(argument.Text, out var number):
                into.Add(number);
                return true;
            case Kind.Error:
                failure = argument;
                return false;
            default:
                failure = Value.BadValue;
                return false;
        }
    }

    /// <summary>The cells of the coefficients' range, walked for <see cref="Coefficients"/>.</summary>
    struct CoefficientWalk(List<double> into)
    {
        public Value Failure;

        public bool Take(in Value cell)
        {
            switch (cell.Kind)
            {
                case Kind.Number:
                    into.Add(cell.Number);
                    return true;
                case Kind.Error:
                    Failure = cell;
                    return false;
                default:
                    Failure = Value.BadValue;
                    return false;
            }
        }
    }

    /// <summary>
    /// A power of SERIESSUM, as its processor works it out (measured: 2,399 of 2,400 sums of powers to the last bit): a
    /// whole power by squaring, the power 1/2 as the square root, any other by the exponential of the power times the
    /// logarithm, the power below zero as one over the power above it. Zero to a power of zero or below is false, a
    /// power that is not whole of a number below zero is no number (NaN).
    /// </summary>
    static bool SeriesPower(double x, double p, out double power)
    {
        var below = p < 0;
        var q = Math.Abs(p);
        if (x == 0)
        {
            power = 0;
            return q != 0 && !below;
        }
        if (q == Math.Floor(q))
        {
            // Beyond 2^53 every number is even: the power of a number beyond 1 is too large, of one below 1 nothing.
            if (q > MostWhole)
                power = Math.Abs(x) == 1 ? 1 : Math.Abs(x) > 1 ? double.PositiveInfinity : 0;
            else
            {
                power = 1;
                var factor = x;
                for (var n = (ulong)q; n != 0; n >>= 1)
                {
                    if ((n & 1) != 0)
                        power = Arithmetic.Multiply(power, factor);
                    if (n > 1)
                        factor = Arithmetic.Multiply(factor, factor);
                }
            }
        }
        else if (x < 0)
            power = double.NaN;
        else if (q == 0.5)
            power = Math.Sqrt(x);
        else
            power = Extended.Exp(Arithmetic.Multiply(q, Extended.Log(x)));
        if (below)
            power = Arithmetic.Divide(1, power);
        return true;
    }
}
