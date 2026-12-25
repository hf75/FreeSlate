using System.Globalization;

namespace FreeSlate.Xlsx.Calc;

// Sums, counts and the functions of arithmetic. What Excel does differently from plain arithmetic is measured:
// rounding works on a number's fifteen digits, a sum's last step drops the noise of two numbers that cancel.
static partial class Functions
{
    static void RegisterMath()
    {
        Set("SUM", Sum);
        Set("AVERAGE", static (ref Args a) => Average(ref a, Evaluator.Counting.Plain));
        // In arrays logical values do not count, texts count as 0 to AVERAGEA and not at all to MINA and MAXA (measured:
        // AVERAGEA({TRUE,1,2,"12"},3) is 1.5, MAXA({TRUE}) 0, MINA({TRUE,1,2,"12"},3) 1), where VARA counts them all.
        Set("AVERAGEA", static (ref Args a) => Average(ref a, Evaluator.Counting.All | Evaluator.Counting.NotLogicalItems));
        Set("COUNT", Count);
        Set("COUNTA", CountA);
        Set("MIN", static (ref Args a) => Extreme(ref a, least: true, Evaluator.Counting.Plain));
        Set("MAX", static (ref Args a) => Extreme(ref a, least: false, Evaluator.Counting.Plain));
        Set("MINA", static (ref Args a) => Extreme(ref a, least: true, Evaluator.Counting.All | Evaluator.Counting.NotItems));
        Set("MAXA", static (ref Args a) => Extreme(ref a, least: false, Evaluator.Counting.All | Evaluator.Counting.NotItems));
        Set("PRODUCT", Product);
        Set("SUMSQ", static (ref Args a) =>
        {
            var tally = new Tally();
            return a.E.EachNumber(a.From(0), ref tally, static (ref Tally t, double x) => t.Add(Arithmetic.Multiply(x, x)), Evaluator.Counting.Plain, out var failure) ? Value.Of(tally.Sum) : failure;
        });
        Set("SUMPRODUCT", SumProduct);

        Set("ABS", static (ref Args a) => Math.Abs(a.Number(0)));
        Set("SIGN", static (ref Args a) => a.Number(0) is var x && Arithmetic.IsNothing(x) ? 0 : Math.Sign(x));
        Set("SQRT", static (ref Args a) => a.Number(0) is >= 0 and var x ? Math.Sqrt(x) : Value.BadNumber);
        // As the processor finds them, with its own constants (measured: of 4,000 results of EXP and 7,000 of LN, LOG10
        // and LOG 3 differ, where the true values rounded once miss 130).
        Set("EXP", static (ref Args a) => Extended.Exp(a.Number(0)));
        Set("LN", static (ref Args a) => a.Number(0) is > 0 and var x ? Extended.Log(x) : Value.BadNumber);
        Set("LOG10", static (ref Args a) => a.Number(0) is > 0 and var x ? Extended.Log10(x) : Value.BadNumber);
        Set("LOG", static (ref Args a) =>
        {
            var (x, b) = (a.Number(0), a.Number(1, 10));
            if (x <= 0 || b <= 0)
                return Value.BadNumber;
            if (b == 1)
                return Value.DivisionByZero;
            // Without a base the logarithm is LOG10's; with one, even 10, the quotient of the two LN (measured:
            // LOG(x) is LOG10(x), LOG(x,10) differs from it in the last digit for 599 of 1,000 numbers).
            return a.Count < 2 ? Extended.Log10(x) : Arithmetic.Divide(Extended.Log(x), Extended.Log(b));
        });
        Set("PI", static (ref Args a) => Math.PI);
        Set("POWER", static (ref Args a) => Operators.Power(a.Number(0), a.Number(1)));
        Set("MOD", static (ref Args a) =>
        {
            var (n, d) = (a.Number(0), a.Number(1));
            if (a.Failed)
                return a.Failure;
            if (Arithmetic.IsNothing(d))
                return Value.DivisionByZero;
            // Excel gives up where the number holds the divisor too often (measured: from 1,125,900,000,000 times on).
            if (Math.Abs(n / d) >= 1125900000000.0)
                return Value.BadNumber;
            // The remainder of the division as it is, with the divisor's sign.
            var r = n % d;
            if (r != 0 && r < 0 != d < 0)
            {
                r += d;
                // A remainder so small that the divisor swallows it is none.
                if (r == d)
                    return Value.Zero;
            }
            // And one too small to be a normal number is no number (measured: MOD(EXP(-709),1) is #NUM!).
            return r != 0 && Arithmetic.TooSmall(r) ? Value.BadNumber : r;
        });
        Set("QUOTIENT", static (ref Args a) =>
        {
            var (n, d) = (a.Number(0), a.Number(1));
            return d == 0 ? Value.DivisionByZero : Math.Truncate(Arithmetic.Divide(n, d));
        });
        // A number too small to be a normal one is zero to INT, also below zero (measured: INT(0-EXP(-740)) is 0, not -1).
        Set("INT", static (ref Args a) => a.Number(0) is var x && Arithmetic.TooSmall(x) ? 0 : Math.Floor(Operators.Round15(x)));
        Set("TRUNC", static (ref Args a) => Rounded(a.Number(0), CutPlaces(a.Number(1, 0)), Rounding.Down));
        Set("ROUND", static (ref Args a) => Rounded(a.Number(0), RoundPlaces(a.Number(1)), Rounding.Nearest));
        Set("ROUNDUP", static (ref Args a) => Rounded(a.Number(0), CutPlaces(a.Number(1)), Rounding.Up));
        Set("ROUNDDOWN", static (ref Args a) => Rounded(a.Number(0), CutPlaces(a.Number(1)), Rounding.Down));
    }

    /// <summary>
    /// A running sum that remembers its last step: what SUM needs to drop the noise two numbers leave that cancel each
    /// other. The numbers are added one after the other, each sum a number of its own (measured: no wider sum is kept,
    /// and none that makes up for what was rounded away).
    /// </summary>
    struct Tally
    {
        public double Sum, Before, Last;
        public long Count;

        public void Add(double x)
        {
            (Before, Last) = (Sum, x);
            Sum = Arithmetic.Add(Sum, x);
            Count++;
        }

        /// <summary>The sum, zero where its last step left only the noise of the numbers' last bits (0.1 + 0.2 - 0.3).</summary>
        public readonly double Settled => Operators.Settle(Sum, Before, Last);
    }

    static Value Sum(ref Args a)
    {
        var tally = new Tally();
        return a.E.EachNumber(a.From(0), ref tally, static (ref Tally t, double x) => t.Add(x), Evaluator.Counting.Plain, out var failure)
            ? Value.Of(tally.Settled) : failure;
    }

    static Value Average(ref Args a, Evaluator.Counting how)
    {
        var tally = new Tally();
        if (!a.E.EachNumber(a.From(0), ref tally, static (ref Tally t, double x) => t.Add(x), how, out var failure))
            return failure;
        return tally.Count == 0 ? Value.DivisionByZero : Value.Of(Arithmetic.Divide(tally.Settled, tally.Count));
    }

    struct Bounds
    {
        public double Least, Most;
        public bool Any;
    }

    static Value Extreme(ref Args a, bool least, Evaluator.Counting how)
    {
        var bounds = new Bounds();
        if (!a.E.EachNumber(a.From(0), ref bounds, static (ref Bounds b, double x) =>
            {
                if (!b.Any)
                    (b.Least, b.Most, b.Any) = (x, x, true);
                else if (x < b.Least)
                    b.Least = x;
                else if (x > b.Most)
                    b.Most = x;
            }, how, out var failure))
            return failure;
        return !bounds.Any ? Value.Zero : Value.Raw(least ? bounds.Least : bounds.Most);
    }

    static Value Product(ref Args a)
    {
        // The first number as it is, times the others: a single number is multiplied with nothing (measured: PRODUCT(EXP(-740)) is that number).
        var product = (Value: 1.0, Any: false);
        if (!a.E.EachNumber(a.From(0), ref product, static (ref (double Value, bool Any) p, double x) => p = (p.Any ? Arithmetic.Multiply(p.Value, x) : x, true),
                Evaluator.Counting.SkipMissing, out var failure))
            return failure;
        return product.Any ? Value.Of(product.Value) : Value.Zero;
    }

    /// <summary>COUNT: how many numbers. Written as arguments, logical values, texts that read as numbers and empty values count too; error values never do.</summary>
    static Value Count(ref Args a)
    {
        long count = 0;
        for (var i = 0; i < a.Count; i++)
        {
            ref readonly var value = ref a[i];
            switch (value.Kind)
            {
                case Kind.Number:
                case Kind.Logical:
                case Kind.Missing:
                case Kind.Empty:
                    count++;
                    break;
                case Kind.Text:
                    if (a.E.Lotus || a.E.Calc.TryNumber(value.Text, out _))
                        count++;
                    break;
                case Kind.Reference:
                    a.E.Scan(value.Reference, ref count, static (ref long n, in Value cell) =>
                    {
                        if (cell.Kind == Kind.Number)
                            n++;
                        return true;
                    });
                    break;
                case Kind.Array:
                    count += CountItems(a.E, value.Array, numbersOnly: true);
                    break;
            }
        }
        return (double)count;
    }

    /// <summary>COUNTA: how many values of any kind; only empty cells do not count.</summary>
    static Value CountA(ref Args a)
    {
        long count = 0;
        for (var i = 0; i < a.Count; i++)
        {
            ref readonly var value = ref a[i];
            switch (value.Kind)
            {
                case Kind.Reference:
                    a.E.Scan(value.Reference, ref count, static (ref long n, in Value cell) =>
                    {
                        n++;
                        return true;
                    });
                    break;
                case Kind.Array:
                    count += CountItems(a.E, value.Array, numbersOnly: false);
                    break;
                default:
                    count++;
                    break;
            }
        }
        return (double)count;
    }

    static long CountItems(Evaluator e, ArrayValue array, bool numbersOnly)
    {
        long count = 0;
        foreach (ref readonly var item in array.Held)
            count += Counts(e, item, numbersOnly);
        if (!array.IsDense)
            count += Counts(e, array.Rest, numbersOnly) * (array.Count - (long)array.HeldRows * array.HeldColumns);
        return count;

        static long Counts(Evaluator e, in Value item, bool numbersOnly)
        {
            // An item that is a range is no number to COUNT, though SUM adds its first cell (measured); to COUNTA it is
            // something, and so is an empty item of an array, which an empty cell of a range is not (measured:
            // COUNTA(SORT(A1:A3)) is 3 with A2 empty, COUNTA(A1:A3) is 2).
            if (item.IsReference)
                return numbersOnly ? 0 : 1;
            return numbersOnly ? item.Kind == Kind.Number ? 1 : 0 : 1;
        }
    }

    /// <summary>
    /// SUMPRODUCT: the sum of the products of the items at each place of arrays of one shape; what is no number counts as
    /// zero. The arguments are looked at in turn first, then their items for an error value, one array after the other,
    /// and only then their shapes (measured: SUMPRODUCT({1,#N/A},{#DIV/0!,1}) and SUMPRODUCT({1,#N/A},{1,2,3}) are #N/A);
    /// a function given is #VALUE! as an item is.
    /// </summary>
    static Value SumProduct(ref Args a)
    {
        var arrays = new ArrayValue[a.Count];
        var alike = true;
        for (var i = 0; i < a.Count; i++)
        {
            if (a[i].IsLambda)
                arrays[i] = OneItem(Value.BadValue).Array;
            else if (!a.E.ToItems(a[i], out arrays[i], out var failure))
                return failure;
            alike &= arrays[i].Rows == arrays[0].Rows && arrays[i].Columns == arrays[0].Columns;
        }
        if (arrays.Length == 0)
            return Value.BadValue;
        if (!alike)
            return Error();
        var (heldRows, heldColumns) = (0, 0);
        foreach (var array in arrays)
            (heldRows, heldColumns) = (Math.Max(heldRows, array.HeldRows), Math.Max(heldColumns, array.HeldColumns));
        double sum = 0;
        for (var r = 0; r < heldRows; r++)
        {
            for (var c = 0; c < heldColumns; c++)
            {
                // The first array's number as it is, times the others': a single array multiplies nothing.
                double product = 0;
                for (var i = 0; i < arrays.Length; i++)
                {
                    var item = arrays[i][r, c];
                    if (item.IsError)
                        return Error();
                    var number = item.Kind == Kind.Number ? item.Number : 0;
                    product = i == 0 ? number : Arithmetic.Multiply(product, number);
                }
                sum = Arithmetic.Add(sum, product);
            }
        }
        // What the arrays do not hold item by item is one product many times.
        long beyond = arrays[0].Count - (long)heldRows * heldColumns;
        if (beyond > 0)
        {
            double product = 0;
            for (var i = 0; i < arrays.Length; i++)
            {
                var item = arrays[i].IsDense ? Value.Empty : arrays[i].Rest;
                if (item.IsError)
                    return Error();
                var number = item.Kind == Kind.Number ? item.Number : 0;
                product = i == 0 ? number : Arithmetic.Multiply(product, number);
            }
            // The same product added that many times, one after the other, is no multiple of it to the last bit; but it is zero wherever it matters (cells that are empty).
            sum = Arithmetic.Add(sum, Arithmetic.Multiply(product, beyond));
        }
        return Value.Of(sum);

        // The first error value of the first array that has one; without any the shapes differ.
        Value Error()
        {
            foreach (var array in arrays)
            {
                foreach (ref readonly var item in array.Held)
                {
                    if (item.IsError)
                        return item;
                }
                if (!array.IsDense && array.Rest.IsError)
                    return array.Rest;
            }
            return Value.BadValue;
        }
    }

    /// <summary>
    /// ROUND's count of places: a whole number of 32 binary digits, read toward zero, a number just below a whole one
    /// being that one. A count beyond those digits is the lowest they hold, so ROUND(5.5,1E+50) is 0.
    /// </summary>
    static int RoundPlaces(double places)
    {
        var whole = Arithmetic.NearCut(places);
        return whole is >= -2147483648.0 and <= 2147483647.0 ? (int)whole : int.MinValue;
    }

    /// <summary>
    /// The count of places of ROUNDUP, ROUNDDOWN and TRUNC: cut toward zero, and of its size only the lower sixteen
    /// binary digits count (measured: 65537 places are one place, -65538 are two to the left, and 4294967296 or more
    /// are 65535).
    /// </summary>
    static int CutPlaces(double places)
    {
        if (double.IsNaN(places))
            return 0;
        var low = (int)((uint)Math.Min(Math.Truncate(Math.Abs(places)), 4294967295.0) & 0xFFFF);
        return places < 0 ? -low : low;
    }

    enum Rounding
    {
        /// <summary>To the nearest, a five away from zero.</summary>
        Nearest,
        /// <summary>Away from zero.</summary>
        Up,
        /// <summary>Towards zero.</summary>
        Down,
    }

    /// <summary>
    /// A number rounded to a count of decimal places (negative: to tens, hundreds), the way Excel rounds: on the
    /// number's fifteen digits as people read them, so 1.005 to two places is 1.01 although the processor holds a
    /// little less than 1.005.
    /// </summary>
    static double Rounded(double value, int places, Rounding how)
    {
        if (value == 0 || !double.IsFinite(value))
            return value;
        // Numbers too small to be normal ones stay as they are; only ROUND makes zero of them, unless they count as nothing anyway.
        if (Arithmetic.TooSmall(value))
            return how != Rounding.Nearest || Arithmetic.IsNothing(value) ? value : 0;
        // Beyond 308 places ROUNDUP cuts (measured: ROUNDUP(1.23456789012345E-300,310) is 1.2345678901E-300).
        if (how == Rounding.Up && places > 308)
            how = Rounding.Down;
        // d.dddddddddddddd E±xxx: fifteen digits and the exponent of the first.
        Span<char> text = stackalloc char[32];
        value.TryFormat(text, out var written, "E14", CultureInfo.InvariantCulture);
        var negative = text[0] == '-';
        var digits = text[(negative ? 1 : 0)..written];
        var e = digits.IndexOf('E');
        var exponent = int.Parse(digits[(e + 1)..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        Span<char> mantissa = stackalloc char[16];
        mantissa[0] = '0';
        mantissa[1] = digits[0];
        digits.Slice(2, 14).CopyTo(mantissa[2..]);
        // The digit at index i (from 1) stands for 10^(exponent - (i - 1)); the last one kept stands for 10^-places.
        // Counted in 32 binary digits, as Excel does: with a count of places near their end the sum runs over to the
        // other end (measured: ROUND(5.5,2147483646) is 5.5 and ROUND(5.5,2147483647) is 0).
        var last = unchecked(exponent + places + 1);
        if (last >= 15)
            return value;
        if (last < 0)
        {
            // Everything is below the place rounded to: nothing, or one of that place where rounding goes away from zero.
            if (how != Rounding.Up)
                return 0;
            var unit = places <= 0 ? Operators.Ten(-places) : double.Parse("1E-" + places.ToString(CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture);
            return negative ? -unit : unit;
        }
        var up = how switch
        {
            Rounding.Nearest => mantissa[last + 1] >= '5',
            Rounding.Up => mantissa[(last + 1)..].IndexOfAnyExcept('0') >= 0,
            _ => false,
        };
        if (up)
        {
            var i = last;
            while (mantissa[i] == '9')
                mantissa[i--] = '0';
            mantissa[i]++;
        }
        // The digits kept, as a whole number times a power of ten.
        Span<char> result = stackalloc char[40];
        var length = 0;
        if (negative)
            result[length++] = '-';
        mantissa[..(last + 1)].CopyTo(result[length..]);
        length += last + 1;
        result[length++] = 'E';
        (exponent - (last - 1)).TryFormat(result[length..], out var exponentLength, default, CultureInfo.InvariantCulture);
        return double.Parse(result[..(length + exponentLength)], NumberStyles.Float, CultureInfo.InvariantCulture);
    }
}
