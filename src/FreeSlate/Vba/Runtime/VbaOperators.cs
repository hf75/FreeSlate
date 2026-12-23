using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba;

/// <summary>Which operands of a comparison are of types a program declares: a variable, a literal; the others are Variants.</summary>
[Flags]
enum Declared : byte
{
    None = 0,
    Left = 1,
    Right = 2,
    Both = 3,
}

/// <summary>
/// The operators for values of all types. A Variant grows where a result is too large for its type (Integer, Long, Double);
/// between operands of declared types the result has the type the declarations give and is an overflow instead. Measured for
/// all pairs of types: tests/corpus/xlsx/questions/vba/01-operators and 02-typed.
/// </summary>
static class VbaOperators
{
    /// <summary>What two operands are to an operator beside numbers.</summary>
    static bool IsNone(VbaKind kind) => kind is VbaKind.Error or VbaKind.Array or VbaKind.Record or VbaKind.Object;

    public static VbaValue Binary(Operator op, in VbaValue a, in VbaValue b, bool typed, VbaRegion region, bool text) => op switch
    {
        Operator.Add => Add(a, b, typed, region),
        Operator.Subtract or Operator.Multiply => Arithmetic(op, a, b, typed, region),
        Operator.Divide => Divide(a, b, typed, region),
        Operator.IntegerDivide or Operator.Modulo or Operator.And or Operator.Or or Operator.Xor or Operator.Eqv or Operator.Imp => Whole(op, a, b, typed, region),
        Operator.Power => Power(a, b, region),
        Operator.Concatenate => Concatenate(a, b, region),
        Operator.Like => Like(a, b, region, text),
        _ => Compare(op, a, b, typed ? Declared.Both : Declared.None, region, text),
    };

    // ---- + - *

    public static VbaValue Add(in VbaValue a, in VbaValue b, bool typed, VbaRegion region)
    {
        if (a.kind == VbaKind.String || b.kind == VbaKind.String)
        {
            // Two texts are joined; a text and nothing are the text; "12" + 1 is 13.
            if (a.kind == VbaKind.String && b.kind == VbaKind.String)
                return VbaValue.RawText(Join(a.o, b.o));
            if (a.kind is VbaKind.Empty)
                return b;
            if (b.kind is VbaKind.Empty)
                return a;
            if (a.kind == VbaKind.Null || b.kind == VbaKind.Null)
                return VbaValue.Null;
        }
        return Arithmetic(Operator.Add, a, b, typed, region);
    }

    static VbaValue Arithmetic(Operator op, in VbaValue a, in VbaValue b, bool typed, VbaRegion region)
    {
        var (x, y) = (a.kind, b.kind);
        if (NullOrNone(a, b, region, out var isNull))
            return isNull;
        x = Counts(x, y);
        y = Counts(y, x);
        if (x == VbaKind.Decimal || y == VbaKind.Decimal)
        {
            try
            {
                var (m, n) = (region.ToDecimal(a), region.ToDecimal(b));
                return VbaValue.Decimal(op switch { Operator.Add => m + n, Operator.Subtract => m - n, _ => m * n });
            }
            catch (OverflowException)
            {
                throw VbaErrors.Overflowed();
            }
        }
        if (op != Operator.Multiply && (x == VbaKind.Date || y == VbaKind.Date))
        {
            var (m, n) = (region.ToDouble(a), region.ToDouble(b));
            var sum = op == Operator.Add ? m + n : m - n;
            if (op == Operator.Subtract && x == y)
                return VbaValue.Double(sum);
            if (sum > VbaRegion.FirstDay - 1 && sum < VbaRegion.LastDay + 1)
                return VbaValue.Date(sum);
            // Beyond the dates there are a Variant is a number. Of declared types a date before the sign is checked, one
            // behind it is not (measured: 1 + #12/31/9999# is a date nobody can write).
            return !typed ? VbaValue.Double(sum) : x == VbaKind.Date || op == Operator.Add && (y == VbaKind.String || x == VbaKind.String) ? throw VbaErrors.Overflowed() : VbaValue.Date(sum);
        }
        if ((x == VbaKind.Currency || y == VbaKind.Currency) && (op != Operator.Multiply || IsWhole(x) && y == VbaKind.Currency || x == VbaKind.Currency && (y == VbaKind.Currency || IsWhole(y))))
            return Money(op, a, b, typed, region);
        if (IsWhole(x) && IsWhole(y))
            return WholeSum(op, a.bits, b.bits, WidestWhole(x, y), typed);
        var (p, q) = (region.ToDouble(a), region.ToDouble(b));
        var result = op switch { Operator.Add => p + q, Operator.Subtract => p - q, _ => p * q };
        if (IsSingle(x, y))
        {
            var single = (float)result;
            if (float.IsFinite(single))
                return VbaValue.Single(single);
            if (typed)
                throw VbaErrors.Overflowed();
        }
        return double.IsFinite(result) ? VbaValue.Double(result) : throw VbaErrors.Overflowed();
    }

    /// <summary>Whether the result is decided by an operand that is no number: Null, or an error raised here.</summary>
    static bool NullOrNone(in VbaValue a, in VbaValue b, VbaRegion region, out VbaValue result)
    {
        result = VbaValue.Null;
        if (a.kind != VbaKind.Null && b.kind != VbaKind.Null)
            return IsNone(a.kind) || IsNone(b.kind) ? throw VbaErrors.Mismatch() : false;
        var other = a.kind == VbaKind.Null ? b : a;
        // Nothing beside Null is Null here, an error or an array never; a text has to be a number even so.
        if (other.kind is VbaKind.Error or VbaKind.Array or VbaKind.Record)
            throw VbaErrors.Mismatch();
        if (other.kind == VbaKind.String)
            region.ToDouble(other);
        return true;
    }

    /// <summary>The kind an operand counts as beside another: an empty Variant as what the other is, a Boolean as an Integer.</summary>
    static VbaKind Counts(VbaKind kind, VbaKind other) => kind switch
    {
        VbaKind.Boolean => VbaKind.Integer,
        VbaKind.Empty => other is VbaKind.Empty or VbaKind.Boolean ? VbaKind.Integer : other == VbaKind.Date ? VbaKind.Integer : other,
        _ => kind,
    };

    static bool IsWhole(VbaKind kind) => kind is VbaKind.Byte or VbaKind.Integer or VbaKind.Long or VbaKind.LongLong or VbaKind.Boolean;

    static VbaKind WidestWhole(VbaKind x, VbaKind y) =>
        x == VbaKind.LongLong || y == VbaKind.LongLong ? VbaKind.LongLong : x == VbaKind.Long || y == VbaKind.Long ? VbaKind.Long : x == VbaKind.Byte && y == VbaKind.Byte ? VbaKind.Byte : VbaKind.Integer;

    /// <summary>A Single stays one beside small whole numbers; beside a Long both are Doubles.</summary>
    static bool IsSingle(VbaKind x, VbaKind y) =>
        x == VbaKind.Single && y is VbaKind.Single or VbaKind.Integer or VbaKind.Byte or VbaKind.Boolean || y == VbaKind.Single && x is VbaKind.Integer or VbaKind.Byte or VbaKind.Boolean;

    static VbaValue WholeSum(Operator op, long a, long b, VbaKind kind, bool typed)
    {
        var over = false;
        var result = op switch
        {
            Operator.Add => unchecked(a + b),
            Operator.Subtract => unchecked(a - b),
            _ => unchecked(a * b),
        };
        if (kind == VbaKind.LongLong)
        {
            over = op switch
            {
                Operator.Add => ((a ^ result) & (b ^ result)) < 0,
                Operator.Subtract => ((a ^ b) & (a ^ result)) < 0,
                _ => Math.BigMul(a, b, out var low) != low >> 63,
            };
            return !over ? VbaValue.LongLong(result) : typed ? throw VbaErrors.Overflowed() : VbaValue.Double(op switch { Operator.Add => (double)a + b, Operator.Subtract => (double)a - b, _ => (double)a * b });
        }
        if (kind == VbaKind.Byte && result is >= 0 and <= 255)
            return VbaValue.Byte((byte)result);
        if (kind != VbaKind.Byte || !typed)
        {
            if (kind != VbaKind.Long && result is >= short.MinValue and <= short.MaxValue)
                return VbaValue.Integer((short)result);
            if ((kind == VbaKind.Long || !typed) && result is >= int.MinValue and <= int.MaxValue)
                return VbaValue.Long((int)result);
            if (!typed)
                return VbaValue.Double(op switch { Operator.Add => (double)a + b, Operator.Subtract => (double)a - b, _ => (double)a * b });
        }
        throw VbaErrors.Overflowed();
    }

    /// <summary>Sums and products of amounts: both operands become amounts first. A product is rounded to the even neighbor.</summary>
    static VbaValue Money(Operator op, in VbaValue a, in VbaValue b, bool typed, VbaRegion region)
    {
        if (op == Operator.Multiply)
        {
            // An amount times a whole number is exact; times an amount it has four decimals too many.
            if (a.kind != VbaKind.Currency || b.kind != VbaKind.Currency)
            {
                var (amount, count) = a.kind == VbaKind.Currency ? (a.bits, b.bits) : (b.bits, a.bits);
                return Math.BigMul(amount, count, out var low) == low >> 63 ? VbaValue.Currency(low) : throw VbaErrors.Overflowed();
            }
            var product = (Int128)a.bits * b.bits;
            var (quotient, rest) = Int128.DivRem(product, 10000);
            var twice = Int128.Abs(rest) * 2;
            if (twice > 10000 || twice == 10000 && quotient % 2 != 0)
                quotient += product < 0 ? -1 : 1;
            return quotient >= long.MinValue && quotient <= long.MaxValue ? VbaValue.Currency((long)quotient) : throw VbaErrors.Overflowed();
        }
        if (!typed && (TooLarge(a) || TooLarge(b)))
            throw VbaErrors.Overflowed();
        var (x, y) = (region.ToCurrency(a), region.ToCurrency(b));
        var sum = op == Operator.Add ? unchecked(x + y) : unchecked(x - y);
        var over = op == Operator.Add ? ((x ^ sum) & (y ^ sum)) < 0 : ((x ^ y) & (x ^ sum)) < 0;
        return over ? throw VbaErrors.Overflowed() : VbaValue.Currency(sum);

        static bool TooLarge(in VbaValue value) => value.kind == VbaKind.LongLong && value.bits is > 922337203685477 or < -922337203685477;
    }

    // ---- / and ^

    public static VbaValue Divide(in VbaValue a, in VbaValue b, bool typed, VbaRegion region)
    {
        if (NullOrNone(a, b, region, out var isNull))
            return isNull;
        if (a.kind == VbaKind.Decimal || b.kind == VbaKind.Decimal)
        {
            try
            {
                var (m, n) = (region.ToDecimal(a), region.ToDecimal(b));
                return n == 0 ? throw VbaErrors.Raise(m == 0 ? VbaErrors.Overflow : VbaErrors.DivisionByZero) : VbaValue.Decimal(m / n);
            }
            catch (OverflowException)
            {
                throw VbaErrors.Overflowed();
            }
        }
        var (p, q) = (region.ToDouble(a), region.ToDouble(b));
        if (q == 0)
            throw VbaErrors.Raise(p == 0 ? VbaErrors.Overflow : VbaErrors.DivisionByZero);
        var result = p / q;
        if (IsSingle(a.kind == VbaKind.Empty ? VbaKind.Integer : a.kind, b.kind == VbaKind.Empty ? VbaKind.Integer : b.kind))
        {
            var single = (float)result;
            if (float.IsFinite(single))
                return VbaValue.Single(single);
            if (typed)
                throw VbaErrors.Overflowed();
        }
        return double.IsFinite(result) ? VbaValue.Double(result) : throw VbaErrors.Overflowed();
    }

    public static VbaValue Power(in VbaValue a, in VbaValue b, VbaRegion region)
    {
        if (IsNone(a.kind) || IsNone(b.kind))
            throw VbaErrors.Mismatch();
        var (x, y) = (a.kind == VbaKind.Null ? 0 : region.ToDouble(a), b.kind == VbaKind.Null ? 0 : region.ToDouble(b));
        return a.kind == VbaKind.Null || b.kind == VbaKind.Null ? VbaValue.Null : VbaValue.Double(Power(x, y));
    }

    /// <summary>0 to a power below 0 and a number below 0 to a power that is not whole are no numbers: error 5.</summary>
    public static double Power(double x, double y)
    {
        if (x == 0 && y < 0 || x < 0 && y != Math.Floor(y))
            throw VbaErrors.Invalid();
        var result = Math.Pow(x, y);
        return double.IsFinite(result) ? result : throw VbaErrors.Overflowed();
    }

    // ---- Whole numbers: \ Mod And Or Xor Eqv Imp Not

    /// <summary>
    /// The operators of whole numbers: a number with decimals is rounded to a Long first (a LongLong beside one), a text too. Null
    /// beside a number gives Null, but for And with 0 (0), Or with another number (that number) and Imp.
    /// </summary>
    public static VbaValue Whole(Operator op, in VbaValue a, in VbaValue b, bool typed, VbaRegion region)
    {
        var (x, y) = (a.kind, b.kind);
        if (x == VbaKind.Boolean && y == VbaKind.Boolean && op is not (Operator.IntegerDivide or Operator.Modulo))
            return VbaValue.Boolean(Logic(op, a.bits, b.bits) != 0);
        var kind = x == VbaKind.LongLong || y == VbaKind.LongLong ? VbaKind.LongLong : x == VbaKind.Byte && y == VbaKind.Byte ? VbaKind.Byte : IsSmall(x) && IsSmall(y) ? VbaKind.Integer : VbaKind.Long;
        if (typed && x == VbaKind.Boolean && y == VbaKind.String && op is Operator.IntegerDivide or Operator.Modulo)
        {
            // Measured, and nobody would guess it: a declared Boolean before a text makes a Boolean of the text and of the result.
            var other = VbaValue.Boolean(region.ToBoolean(b));
            return VbaValue.Boolean(Whole(op, a, other, false, region).bits != 0);
        }
        var (m, n) = (Number(a, kind, region), Number(b, kind, region));
        if (x == VbaKind.Null || y == VbaKind.Null)
            return WithNull(op, a, b, m, n);
        if (op is Operator.IntegerDivide or Operator.Modulo)
        {
            if (n == 0)
                throw VbaErrors.Raise(VbaErrors.DivisionByZero);
            if (n == -1)
            {
                // The smallest number has no negative of its own type.
                if (op == Operator.Modulo)
                    return Made(kind, 0);
                return m == long.MinValue ? throw VbaErrors.Overflowed() : Made(kind, -m, typed);
            }
            return Made(kind, op == Operator.IntegerDivide ? m / n : m % n);
        }
        return Made(kind, Logic(op, m, n));
    }

    static bool IsSmall(VbaKind kind) => kind is VbaKind.Integer or VbaKind.Byte or VbaKind.Boolean or VbaKind.Empty;

    static long Logic(Operator op, long a, long b) => op switch
    {
        Operator.And => a & b,
        Operator.Or => a | b,
        Operator.Xor => a ^ b,
        Operator.Eqv => ~(a ^ b),
        _ => ~a | b,
    };

    static long Number(in VbaValue value, VbaKind kind, VbaRegion region) =>
        value.kind == VbaKind.Null ? 0 : IsNone(value.kind) ? throw VbaErrors.Mismatch() : kind == VbaKind.LongLong ? region.ToLongLong(value) : region.ToLong(value);

    static VbaValue Made(VbaKind kind, long number, bool typed = true) => kind switch
    {
        VbaKind.Byte => VbaValue.Byte((byte)number),
        VbaKind.Boolean => VbaValue.Boolean(number != 0),
        VbaKind.Integer => number is >= short.MinValue and <= short.MaxValue ? VbaValue.Integer((short)number) : typed ? throw VbaErrors.Overflowed() : VbaValue.Long((int)number),
        VbaKind.Long => number is >= int.MinValue and <= int.MaxValue ? VbaValue.Long((int)number) : typed ? throw VbaErrors.Overflowed() : VbaValue.Double(number),
        _ => VbaValue.LongLong(number),
    };

    /// <summary>The kind of whole number a value alone becomes.</summary>
    static VbaKind Alone(VbaKind kind) => kind switch
    {
        VbaKind.Boolean or VbaKind.Byte or VbaKind.LongLong => kind,
        VbaKind.Integer or VbaKind.Empty => VbaKind.Integer,
        _ => VbaKind.Long,
    };

    static VbaValue WithNull(Operator op, in VbaValue a, in VbaValue b, long m, long n)
    {
        if (a.kind == b.kind)
            return VbaValue.Null;
        var left = a.kind != VbaKind.Null;
        var (kind, number) = left ? (Alone(a.kind), m) : (Alone(b.kind), n);
        switch (op)
        {
            case Operator.And when number == 0:
                return Made(kind, 0);
            case Operator.Or when number != 0:
                return Made(kind, number);
            case Operator.Imp:
                var result = Made(kind, left ? ~number : number);
                return result.bits != 0 ? result : VbaValue.Null;
        }
        return VbaValue.Null;
    }

    public static VbaValue Not(in VbaValue value, VbaRegion region)
    {
        if (value.kind == VbaKind.Null)
            return value;
        if (IsNone(value.kind))
            throw VbaErrors.Mismatch();
        var kind = Alone(value.kind);
        return kind switch
        {
            VbaKind.Boolean => VbaValue.Boolean(value.bits == 0),
            VbaKind.Byte => VbaValue.Byte((byte)~value.bits),
            VbaKind.LongLong => VbaValue.LongLong(~value.bits),
            _ => Made(kind, ~region.ToLong(value)),
        };
    }

    public static VbaValue Negate(in VbaValue value, bool typed, VbaRegion region)
    {
        switch (value.kind)
        {
            case VbaKind.Null:
                return value;
            case VbaKind.Empty:
                return VbaValue.Integer(0);
            case VbaKind.Boolean or VbaKind.Byte or VbaKind.Integer or VbaKind.Long or VbaKind.LongLong:
                return WholeSum(Operator.Subtract, 0, value.bits, value.kind is VbaKind.Long or VbaKind.LongLong ? value.kind : VbaKind.Integer, typed);
            case VbaKind.Single or VbaKind.Double:
                return VbaValue.OfKind(value.kind, BitConverter.DoubleToInt64Bits(-value.Number));
            case VbaKind.Date:
                var date = -value.Number;
                return date > VbaRegion.FirstDay - 1 && date < VbaRegion.LastDay + 1 ? VbaValue.Date(date) : typed ? throw VbaErrors.Overflowed() : VbaValue.Double(date);
            case VbaKind.Currency:
                return value.bits == long.MinValue ? throw VbaErrors.Overflowed() : VbaValue.Currency(-value.bits);
            case VbaKind.Decimal:
                return VbaValue.Decimal(-value.DecimalValue);
            case VbaKind.String:
                return VbaValue.Double(-region.ToDouble(value));
            default:
                throw VbaErrors.Mismatch();
        }
    }

    // ---- Texts

    public static object? Join(object? a, object? b)
    {
        if (a is not OddText && b is not OddText)
            return string.Concat(OddText.Of(a), OddText.Of(b));
        byte[] bytes = [.. OddText.Bytes(a), .. OddText.Bytes(b)];
        return OddText.From(bytes);
    }

    /// <summary>What "&amp;" makes of two values that are not both texts.</summary>
    /// <param name="grows">Whether the result goes where the first came from: see <see cref="GrownText"/>.</param>
    public static VbaValue Concatenate(in VbaValue a, in VbaValue b, VbaRegion region, bool grows = false)
    {
        if (a.kind == VbaKind.Null && b.kind == VbaKind.Null)
            return VbaValue.Null;
        var left = Characters(a, region);
        return VbaValue.RawText(grows ? GrownText.Join(left, Characters(b, region)) : Join(left, Characters(b, region)));
    }

    /// <summary>An operand of "&amp;" and Like as a text: Null as none. Nothing is an object that is not there, while the operators of numbers call it a type mismatch.</summary>
    static object? Characters(in VbaValue value, VbaRegion region) => value.kind switch
    {
        VbaKind.String => value.o,
        VbaKind.Null => "",
        VbaKind.Object when value.o == null => throw VbaErrors.Raise(VbaErrors.ObjectNotSet),
        _ => region.ToText(value),
    };

    public static VbaValue Like(in VbaValue a, in VbaValue b, VbaRegion region, bool text)
    {
        var (value, pattern) = (Characters(a, region), Characters(b, region));
        if (a.kind == VbaKind.Null || b.kind == VbaKind.Null)
            return VbaValue.Null;
        return VbaValue.Boolean(VbaPattern.Matches(OddText.Of(value), OddText.Of(pattern), region, text));
    }

    // ---- Comparisons

    /// <summary>
    /// = &lt;&gt; &lt; &gt; &lt;= &gt;=. Texts are compared by their codes, with Option Compare Text as the region orders them. A Variant with a text is
    /// more than any with a number; where one side is declared, the text is read as a number.
    /// </summary>
    public static VbaValue Compare(Operator op, in VbaValue a, in VbaValue b, Declared declared, VbaRegion region, bool text)
    {
        if (a.kind == VbaKind.Object || b.kind == VbaKind.Object)
            throw VbaErrors.Raise(a.IsNothing || b.IsNothing ? VbaErrors.ObjectNotSet : VbaErrors.NoSuchMember);
        if (a.kind is VbaKind.Array or VbaKind.Record || b.kind is VbaKind.Array or VbaKind.Record)
            throw VbaErrors.Mismatch();
        if (a.kind == VbaKind.Error || b.kind == VbaKind.Error)
            return a.kind == b.kind ? Holds(op, a.bits.CompareTo(b.bits)) : throw VbaErrors.Mismatch();
        if (a.kind == VbaKind.Null || b.kind == VbaKind.Null)
            return VbaValue.Null;
        return Holds(op, Order(a, b, declared, region, text));
    }

    static VbaValue Holds(Operator op, int order) => VbaValue.Boolean(op switch
    {
        Operator.Equal => order == 0,
        Operator.NotEqual => order != 0,
        Operator.Less => order < 0,
        Operator.Greater => order > 0,
        Operator.LessOrEqual => order <= 0,
        _ => order >= 0,
    });

    /// <summary>The order of two texts. Of one that ends in half a character the last byte counts as one.</summary>
    public static int Order(object? a, object? b, VbaRegion region, bool text)
    {
        // Whether a text is empty is known without its characters.
        if (b is GrownText or PiecedText && OddText.Length(a) == 0 || a is GrownText or PiecedText && OddText.Length(b) == 0)
            return OddText.Length(a).CompareTo(OddText.Length(b));
        var order = region.Compare(OddText.Of(a), OddText.Of(b), text);
        if (a is not OddText && b is not OddText || text && order != 0)
            return order;
        return string.CompareOrdinal(Whole(a), Whole(b));

        static string Whole(object? text) => text is OddText odd ? odd.Characters + (char)odd.Last : OddText.Of(text);
    }

    /// <summary>The order of two values that are neither Null nor errors nor objects.</summary>
    public static int Order(in VbaValue a, in VbaValue b, Declared declared, VbaRegion region, bool text)
    {
        var (x, y) = (a.kind, b.kind);
        if (x == VbaKind.String || y == VbaKind.String)
        {
            if (x == y || x == VbaKind.Empty || y == VbaKind.Empty)
                return Order(a.kind == VbaKind.Empty ? "" : a.o, b.kind == VbaKind.Empty ? "" : b.o, region, text);
            // Of two Variants the text is more than any number. A text of a declared type is compared with the text of the Variant ("01" < CVar(1)), a
            // number of one with what the text in the Variant reads as; a text that is no number is more than it, no error.
            if (declared == Declared.None)
                return x == VbaKind.String ? 1 : -1;
            if (declared == (x == VbaKind.String ? Declared.Left : Declared.Right))
                return region.Compare(region.ToText(a), region.ToText(b), text);
            if (declared != Declared.Both)
                return x == VbaKind.String ? -OrderOfText(b, a.Characters, region) : OrderOfText(a, b.Characters, region);
            // A declared Boolean makes a Boolean of the text, a declared Date a date.
            if (x == VbaKind.Boolean || y == VbaKind.Boolean)
                return -region.ToBoolean(a).CompareTo(region.ToBoolean(b));
            if (x == VbaKind.Date || y == VbaKind.Date)
                return region.ToDate(a).CompareTo(region.ToDate(b));
            return region.ToDouble(a).CompareTo(region.ToDouble(b));
        }
        if ((IsWhole(x) || x == VbaKind.Empty) && (IsWhole(y) || y == VbaKind.Empty))
        {
            // Beside a Byte True is one too: 255, and so more than 200.
            return x == VbaKind.Byte && y == VbaKind.Boolean || x == VbaKind.Boolean && y == VbaKind.Byte ? ((byte)a.bits).CompareTo((byte)b.bits) : a.bits.CompareTo(b.bits);
        }
        // The narrower of two types decides: 1.2345@ = 1.23451 and 0.1! = 0.1 are True. A date counts as a Double there, unless both are declared.
        var dates = declared != Declared.Both;
        if (x == VbaKind.Currency && (y is VbaKind.Double or VbaKind.Single || dates && y == VbaKind.Date) || y == VbaKind.Currency && (x is VbaKind.Double or VbaKind.Single || dates && x == VbaKind.Date))
        {
            var (m, n) = (region.ToDouble(a), region.ToDouble(b));
            return Math.Abs(m) < 9e14 && Math.Abs(n) < 9e14 ? region.ToCurrency(a).CompareTo(region.ToCurrency(b)) : m.CompareTo(n);
        }
        if (x == VbaKind.Single && (y == VbaKind.Double || dates && y == VbaKind.Date) || y == VbaKind.Single && (x == VbaKind.Double || dates && x == VbaKind.Date))
            return ((float)a.Number).CompareTo((float)b.Number);
        if (x == VbaKind.Decimal && y == VbaKind.Double || x == VbaKind.Double && y == VbaKind.Decimal)
        {
            // What no Decimal holds is beyond them all.
            var wide = x == VbaKind.Double ? a.Number : b.Number;
            if (Math.Abs(wide) >= 79228162514264337593543950335.0)
                return x == VbaKind.Double == wide > 0 ? 1 : -1;
            return region.ToDecimal(a).CompareTo(region.ToDecimal(b));
        }
        if (x is VbaKind.Double or VbaKind.Single or VbaKind.Date || y is VbaKind.Double or VbaKind.Single or VbaKind.Date)
            return region.ToDouble(a).CompareTo(region.ToDouble(b));
        if (x == VbaKind.Decimal || y == VbaKind.Decimal)
            return region.ToDecimal(a).CompareTo(region.ToDecimal(b));
        if (declared != Declared.Both && (x == VbaKind.LongLong && a.bits is > 922337203685477 or < -922337203685477 || y == VbaKind.LongLong && b.bits is > 922337203685477 or < -922337203685477))
            throw VbaErrors.Overflowed();
        return region.ToCurrency(a).CompareTo(region.ToCurrency(b));
    }

    /// <summary>The order of a number of a declared type and a text in a Variant.</summary>
    static int OrderOfText(in VbaValue value, string text, VbaRegion region)
    {
        switch (value.kind)
        {
            case VbaKind.Boolean:
                return region.TryParseBoolean(text, out var holds) ? value.bits.CompareTo(holds ? -1L : 0) : -1;
            case VbaKind.Date:
                return VbaDates.TryParse(text, region, out var date) ? value.Number.CompareTo(date) : -1;
            case VbaKind.Currency:
                return region.TryParseDouble(text, out var money) && Math.Abs(money) < 922337203685477 ? value.bits.CompareTo(region.ToCurrency(text)) : region.TryParseDouble(text, out money) && money < 0 ? 1 : -1;
            default:
                return region.TryParseDouble(text, out var number) && double.IsFinite(number) ? region.ToDouble(value).CompareTo(number) : -1;
        }
    }
}
