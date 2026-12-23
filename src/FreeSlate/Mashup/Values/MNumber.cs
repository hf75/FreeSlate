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

    public static MNumber Of(decimal value) => new Exact(value);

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

    /// <summary>
    /// A number as a formula writes it: whole numbers and those with more digits than a double keeps for certain stay
    /// exact where a decimal holds them (measured: 0.1 is a double, 0.1234567890123456 is not).
    /// </summary>
    internal static MNumber FromLiteral(ReadOnlySpan<char> text)
    {
        if (text.Length <= 18 && long.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var whole))
            return Of(whole);
        var real = double.Parse(text, NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture);
        if (!decimal.TryParse(text, NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out var exact) || exact == 0 && real != 0)
            return Of(real);
        if (text.IndexOfAny('.', 'e', 'E') < 0)
            return Of(exact);
        return Math.Abs(real) < 7.9e28 && (decimal)real == exact ? Of(real) : Of(exact);
    }

    internal static MNumber FromHexadecimal(ReadOnlySpan<char> digits)
    {
        if (digits.TrimStart('0').Length <= 15)
            return Of(long.Parse(digits, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture));
        // Digit by digit: exact as long as a decimal holds the number, a double beyond.
        decimal exact = 0;
        double real = 0;
        var fits = true;
        foreach (var c in digits)
        {
            var digit = char.IsAsciiDigit(c) ? c - '0' : (c | 0x20) - 'a' + 10;
            real = real * 16 + digit;
            if (fits && exact > (decimal.MaxValue - digit) / 16)
                fits = false;
            if (fits)
                exact = exact * 16 + digit;
        }
        return fits ? Of(exact) : Of(real);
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

    class Exact(decimal value) : MNumber
    {
        // Through its text: the conversion of .NET rounds twice (0.12345678901234567890123 became the double above the nearest).
        public override double Double { get; } = double.Parse(value.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);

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

        internal override MNumber Negated => new Exact(-value);

        internal override MValue Marked(MMarks? marks) => marks == null ? new Exact(value) : new MarkedExact(value, marks);
    }

    sealed class MarkedExact(decimal value, MMarks marks) : Exact(value)
    {
        internal override MMarks Marks => marks;
    }
}
