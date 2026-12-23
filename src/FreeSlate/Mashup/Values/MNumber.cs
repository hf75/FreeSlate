using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>
/// A number. M calculates with doubles, but keeps whole numbers and numbers of many digits as they are until something
/// is calculated with them: a number is held as a double, as a whole number or as a decimal, whichever loses nothing.
/// </summary>
public abstract class MNumber : MValue
{
    /// <summary>The number as M calculates with it.</summary>
    public abstract double Double { get; }

    public override MKind Kind => MKind.Number;

    protected override MType PlainType => MType.Number;

    static readonly MNumber[] Small = [.. Enumerable.Range(-1, 258).Select(i => new Whole(i))];

    public static MNumber Zero { get; } = Of(0);
    public static MNumber One { get; } = Of(1);

    public static MNumber Of(double value) => new Real(value);

    public static MNumber Of(int value) => Of((long)value);

    public static MNumber Of(long value) => value is >= -1 and < 257 ? Small[value + 1] : new Whole(value);

    public static MNumber Of(decimal value) => new Exact(value, (double)value);

    /// <summary>The number as a decimal, a double rounded to its first fifteen digits; false where a decimal cannot hold it.</summary>
    internal abstract bool TryDecimal(out decimal value);

    /// <summary>The number as a whole one; false where it is none or lies beyond 64 bits.</summary>
    internal virtual bool TryWhole(out long value)
    {
        var number = Double;
        value = 0;
        if (number is not (>= -9.2233720368547758E18 and < 9.2233720368547758E18) || Math.Floor(number) != number)
            return false;
        value = (long)number;
        return true;
    }

    /// <summary>Whether the number is held as a double, so that its last digits are not to be trusted.</summary>
    internal virtual bool IsReal => false;

    internal abstract MNumber Negated { get; }

    /// <summary>A number as a formula writes it.</summary>
    internal static MNumber FromLiteral(ReadOnlySpan<char> text)
    {
        if (text.Length <= 18 && long.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var whole))
            return Of(whole);
        var real = double.Parse(text, NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture);
        if (!decimal.TryParse(text, NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out var exact) || exact == 0 && real != 0)
            return Of(real);
        return text.IndexOfAny('.', 'e', 'E') < 0 ? Of(exact) : FromText(exact, real);
    }

    /// <summary>
    /// A number that was read, as a decimal and as the nearest double. The decimal is kept where the number has more than
    /// fifteen digits, or more than fifteen behind the point; otherwise it is a double (measured: 0.1 and 1e-15 are
    /// doubles, 0.1234567890123456 and 1e-16 are not).
    /// </summary>
    internal static MNumber FromText(decimal exact, double real) =>
        Math.Abs(real) < 7.9e28 && (decimal)real == exact && decimal.Round(exact, 15) == exact ? Of(real) : new Exact(exact, real);

    /// <summary>A number in base sixteen: its last 64 bits, without a sign.</summary>
    internal static MNumber FromHexadecimal(ReadOnlySpan<char> digits)
    {
        var bits = ulong.Parse(digits[^Math.Min(digits.Length, 16)..], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture);
        return bits <= long.MaxValue ? Of((long)bits) : Of((decimal)bits);
    }

    class Real(double value) : MNumber
    {
        public override double Double => value;

        internal override bool IsReal => true;

        internal override bool TryDecimal(out decimal number)
        {
            number = 0;
            if (!(Math.Abs(value) < 7.9228162514264338E28))
                return false;
            number = (decimal)value;
            return true;
        }

        internal override MNumber Negated => new Real(-value);

        internal override MValue Marked(MMarks? marks) => marks == null ? new Real(value) : new MarkedReal(value, marks);
    }

    sealed class MarkedReal(double value, MMarks marks) : Real(value)
    {
        internal override MMarks Marks => marks;
    }

    class Whole(long value) : MNumber
    {
        public override double Double => value;

        internal override bool TryDecimal(out decimal number)
        {
            number = value;
            return true;
        }

        internal override bool TryWhole(out long number)
        {
            number = value;
            return true;
        }

        internal override MNumber Negated => value == long.MinValue ? Of(-(decimal)value) : Of(-value);

        internal override MValue Marked(MMarks? marks) => marks == null ? Of(value) : new MarkedWhole(value, marks);
    }

    sealed class MarkedWhole(long value, MMarks marks) : Whole(value)
    {
        internal override MMarks Marks => marks;
    }

    /// <param name="value">The number.</param>
    /// <param name="real">The nearest double; another one stands for the decimals that calculating gives, whose way to a double rounds twice.</param>
    class Exact(decimal value, double real) : MNumber
    {
        public override double Double => real;

        internal override bool TryDecimal(out decimal number)
        {
            number = value;
            return true;
        }

        internal override bool TryWhole(out long number)
        {
            number = 0;
            if (value is < long.MinValue or > long.MaxValue || decimal.Floor(value) != value)
                return false;
            number = (long)value;
            return true;
        }

        internal override MNumber Negated => new Exact(-value, -real);

        internal override MValue Marked(MMarks? marks) => marks == null ? new Exact(value, real) : new MarkedExact(value, real, marks);
    }

    sealed class MarkedExact(decimal value, double real, MMarks marks) : Exact(value, real)
    {
        internal override MMarks Marks => marks;
    }
}
