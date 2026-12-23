using System.Globalization;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// What the operators of a formula do with two single values, measured from Excel: numbers are added and compared as
/// people read them (fifteen digits), not as the processor holds them; texts that read as numbers count as numbers;
/// the first error wins.
/// </summary>
static class Operators
{
    /// <summary>The longest text a cell holds; a longer one is no value.</summary>
    public const int LongestText = 32767;

    /// <summary>An operator between two single values.</summary>
    public static Value Apply(BinaryOp op, in Value left, in Value right, Calculator calc, bool last = false)
    {
        switch (op)
        {
            case BinaryOp.Add:
            case BinaryOp.Subtract:
            case BinaryOp.Multiply:
            case BinaryOp.Divide:
            case BinaryOp.Power:
                if (!ToNumber(left, calc, out var x, out var failure) || !ToNumber(right, calc, out var y, out failure))
                    return failure;
                return op switch
                {
                    BinaryOp.Add => Value.Of(last ? Settle(Arithmetic.Add(x, y), x, y) : Arithmetic.Add(x, y)),
                    BinaryOp.Subtract => Value.Of(last ? Settle(Arithmetic.Subtract(x, y), x, y) : Arithmetic.Subtract(x, y)),
                    BinaryOp.Multiply => Value.Of(Arithmetic.Multiply(x, y)),
                    // A divisor too small to be a normal number is zero to the division (measured: 1/EXP(-709.5) is #DIV/0!).
                    BinaryOp.Divide => Arithmetic.TooSmall(y) ? Value.DivisionByZero : Value.Of(Arithmetic.Divide(x, y)),
                    _ => Power(x, y),
                };
            case BinaryOp.Concat:
                if (!ToText(left, calc.Culture, out var a, out failure) || !ToText(right, calc.Culture, out var b, out failure))
                    return failure;
                // Joined texts longer than a cell holds are cut off there.
                return a.Length + b.Length > LongestText ? Value.Of(string.Concat(a, b)[..LongestText]) : Value.Of(a.Length == 0 ? b : b.Length == 0 ? a : string.Concat(a, b));
            default:
                if (left.IsError)
                    return left;
                if (right.IsError)
                    return right;
                // An entity, a picture or a link is equal to one of the same content and to nothing else (measured: ="Berlin"
                // is FALSE for the entity that shows Berlin); it has no place in an order (#VALUE!).
                if ((left.IsRich || right.IsRich) && op is BinaryOp.Equal or BinaryOp.NotEqual && (left.IsRich || Comparable(left)) && (right.IsRich || Comparable(right)))
                    return Value.Of(SameRich(left, right) == (op == BinaryOp.Equal));
                if (!Comparable(left) || !Comparable(right))
                    return Value.BadValue;
                var order = Compare(left, right, calc.Culture);
                return Value.Of(op switch
                {
                    BinaryOp.Equal => order == 0,
                    BinaryOp.NotEqual => order != 0,
                    BinaryOp.Less => order < 0,
                    BinaryOp.LessEqual => order <= 0,
                    BinaryOp.Greater => order > 0,
                    _ => order >= 0,
                });
        }
    }

    static bool SameRich(in Value left, in Value right) => left.IsRich && right.IsRich && left.Rich == right.Rich;

    static bool Comparable(in Value value) => value.Kind is Kind.Empty or Kind.Number or Kind.Text or Kind.Logical or Kind.Missing;

    /// <summary>
    /// A sum or difference that is the last step of a formula: what is left of two numbers that cancel each other but
    /// for the noise of their last bits is zero (0.1+0.2-0.3 is 0, not 5.55E-17). Excel does this where the result is
    /// more than 49 binary digits below the larger of the two.
    /// </summary>
    public static double Settle(double result, double x, double y)
    {
        if (result == 0 || !double.IsFinite(result))
            return result;
        var larger = Math.Max(Math.Abs(x), Math.Abs(y));
        return Math.ILogB(result) < Math.ILogB(larger) - 49 ? 0 : result;
    }

    /// <summary>
    /// A power, calculated the way Excel does, which shows in the last digits: a whole exponent by squaring and
    /// multiplying (0.3^3 is 0.027, where the nearest number to the true power is 0.026999999999999996; but ten to a
    /// whole power is exact), a negative one as one over the positive power, a square root as one, everything else by
    /// logarithm and exponential (all 98 powers measured come out to the last bit). A negative number has
    /// roots where the exponent is one over an odd number (the cube root of -8 is -2); zero to the power of zero is
    /// no number for Excel.
    /// </summary>
    public static Value Power(double x, double y)
    {
        if (x == 0)
            return y == 0 ? Value.BadNumber : y < 0 ? Value.DivisionByZero : Value.Zero;
        if (double.IsNaN(x) || double.IsNaN(y))
            return Value.BadNumber;
        // A base that counts as nothing is no number to the power of zero, like zero; a power that is neither whole
        // nor the square root leaves it as it is (measured: EXP(-740)^1.5 is EXP(-740)).
        var nothing = Arithmetic.IsNothing(x);
        if (nothing && y == 0)
            return Value.BadNumber;
        var negative = y < 0;
        if (negative)
            y = -y;
        double result;
        if (x == 10 && y == Math.Floor(y))
        {
            // Ten to a whole power is the power of ten itself, to the last bit.
            result = y < tens.Length ? tens[(int)y] : double.PositiveInfinity;
        }
        else if (y == Math.Floor(y) && y < uint.MaxValue)
        {
            // Squaring and multiplying, the exponent's bits from the lowest; from 2^32 - 1 on Excel takes the logarithm
            // (measured: (-1)^4294967294 is 1, (-1)^4294967295 #NUM!, 1.0000000001^4294967295 1.5364841164009413).
            result = 1;
            var factor = x;
            for (var n = (ulong)y; n != 0; n >>= 1)
            {
                if ((n & 1) != 0)
                    result = Arithmetic.Multiply(result, factor);
                if (n > 1)
                    factor = Arithmetic.Multiply(factor, factor);
            }
        }
        else if (x < 0)
        {
            // A root of a negative number: there is one where the exponent is one over an odd number, in fifteen digits.
            var root = Round15(1 / y);
            if (root != Math.Floor(root) || Math.Abs(root % 2) != 1)
                return Value.BadNumber;
            result = -Extended.Exp(y * Extended.Log(-x));
        }
        else if (y == 0.5)
            result = Math.Sqrt(x);
        else
        {
            // e to the power times the logarithm, both as the processor finds them, the product a double (measured:
            // 13,000 powers of bases and exponents of all sizes agree but for 3, where the true powers miss 63).
            result = nothing ? x : Extended.Exp(y * Extended.Log(x));
        }
        if (negative)
        {
            // One over a power too small to divide by is a division by zero: 0.5^-2000.
            if (Arithmetic.TooSmall(result))
                return Value.DivisionByZero;
            result = Arithmetic.Divide(1, result);
        }
        // Products and quotients too small are zero already; a power by logarithm keeps the small number it comes to
        // (measured: EXP(-700)^1.05 is 6.2E-320).
        return Value.Of(result);
    }

    /// <summary>Ten to a whole power from zero on, to the last bit; infinite beyond what a number holds.</summary>
    internal static double Ten(int power) => power < tens.Length ? tens[power] : double.PositiveInfinity;

    static readonly double[] tens = Tens();

    static double[] Tens()
    {
        var powers = new double[309];
        for (var i = 0; i < powers.Length; i++)
            powers[i] = double.Parse("1E" + i.ToString(CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture);
        return powers;
    }

    /// <summary>A value as the number an operator calculates with; false with the error that stands for it where it is none.</summary>
    public static bool ToNumber(in Value value, Calculator calc, out double number, out Value failure)
    {
        failure = default;
        switch (value.Kind)
        {
            case Kind.Number:
            case Kind.Logical:
                number = value.Number;
                return true;
            case Kind.Empty:
            case Kind.Missing:
                number = 0;
                return true;
            case Kind.Text:
                if (calc.TryNumber(value.Text, out number))
                    return true;
                failure = Value.BadValue;
                return false;
            case Kind.Error:
                number = 0;
                failure = value;
                return false;
            default:
                number = 0;
                failure = Value.BadValue;
                return false;
        }
    }

    /// <summary>A value as the text an operator joins; false with the error that stands for it where it has none.</summary>
    public static bool ToText(in Value value, Culture culture, out string text, out Value failure)
    {
        failure = default;
        switch (value.Kind)
        {
            case Kind.Text:
                text = value.Text;
                return true;
            case Kind.Number:
                text = culture.General(value.Number);
                return true;
            case Kind.Logical:
                text = culture.Logical(value.Logical);
                return true;
            case Kind.Empty:
            case Kind.Missing:
                text = "";
                return true;
            case Kind.Error:
                text = "";
                failure = value;
                return false;
            default:
                text = "";
                failure = Value.BadValue;
                return false;
        }
    }

    /// <summary>
    /// The order of two values that are no errors: numbers before texts before logical values; an empty cell is the
    /// nothing of the other's kind (0, "", FALSE). Numbers are compared in fifteen digits, texts by the culture's
    /// alphabet without regard to case.
    /// </summary>
    public static int Compare(in Value left, in Value right, Culture culture)
    {
        var (a, b) = (left.Kind, right.Kind);
        if (a is Kind.Empty or Kind.Missing)
        {
            if (b is Kind.Empty or Kind.Missing)
                return 0;
            return b switch
            {
                Kind.Number => CompareNumbers(0, right.Number),
                Kind.Text => right.Text.Length == 0 ? 0 : -1,
                _ => right.Number != 0 ? -1 : 0,
            };
        }
        if (b is Kind.Empty or Kind.Missing)
            return -Compare(right, left, culture);
        if (a != b)
            return Rank(a).CompareTo(Rank(b));
        return a switch
        {
            Kind.Number => CompareNumbers(left.Number, right.Number),
            Kind.Text => culture.Compare(left.Text, right.Text),
            _ => left.Number.CompareTo(right.Number),
        };

        static int Rank(Kind kind) => kind switch { Kind.Number => 0, Kind.Text => 1, _ => 2 };
    }

    /// <summary>The order of two numbers as Excel compares them: by their first fifteen digits.</summary>
    public static int CompareNumbers(double x, double y)
    {
        if (x == y)
            return 0;
        // Numbers further apart than the fifteenth digit of the larger differ in what they round to.
        var larger = Math.Max(Math.Abs(x), Math.Abs(y));
        if (Math.Abs(x - y) > larger * 1e-14 || !double.IsFinite(larger))
            return x < y ? -1 : 1;
        return Round15(x).CompareTo(Round15(y));
    }

    /// <summary>A number cut to its first fifteen digits, the sixteenth rounded: what Excel keeps of a number written into a formula and what it compares.</summary>
    public static double Round15(double value)
    {
        if (value == 0 || !double.IsFinite(value))
            return value;
        Span<char> digits = stackalloc char[32];
        value.TryFormat(digits, out var written, "E14", CultureInfo.InvariantCulture);
        return double.Parse(digits[..written], NumberStyles.Float, CultureInfo.InvariantCulture);
    }

    /// <summary>Whether two values are equal as the equals sign finds them.</summary>
    public static bool Same(in Value left, in Value right, Culture culture) =>
        left.IsRich || right.IsRich ? SameRich(left, right) : !left.IsError && !right.IsError && Comparable(left) && Comparable(right) && Compare(left, right, culture) == 0;
}
