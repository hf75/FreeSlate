namespace FreeSlate.Xlsx.Calc;

// Numbers in other bases, complex numbers, units, and the functions of engineering.
static partial class Functions
{
    static void RegisterEngineering()
    {
        // Binary, octal and hexadecimal numbers are texts of at most ten digits; ten digits are a number in two's
        // complement, the first digit's upper half negative (measured: BIN2DEC("1000000000") is -512, HEX2DEC of ten
        // F is -1). A number written where such a text is asked for is read as the text a formula makes of it.
        Set("BIN2DEC", static (ref Args a) => FromBase(ref a, 2, 10));
        Set("BIN2HEX", static (ref Args a) => FromBase(ref a, 2, 16));
        Set("BIN2OCT", static (ref Args a) => FromBase(ref a, 2, 8));
        Set("OCT2BIN", static (ref Args a) => FromBase(ref a, 8, 2));
        Set("OCT2DEC", static (ref Args a) => FromBase(ref a, 8, 10));
        Set("OCT2HEX", static (ref Args a) => FromBase(ref a, 8, 16));
        Set("HEX2BIN", static (ref Args a) => FromBase(ref a, 16, 2));
        Set("HEX2DEC", static (ref Args a) => FromBase(ref a, 16, 10));
        Set("HEX2OCT", static (ref Args a) => FromBase(ref a, 16, 8));
        Set("DEC2BIN", static (ref Args a) => FromDecimal(ref a, 2));
        Set("DEC2HEX", static (ref Args a) => FromDecimal(ref a, 16));
        Set("DEC2OCT", static (ref Args a) => FromDecimal(ref a, 8));

        Set("BITAND", static (ref Args a) => Bitwise(ref a, '&'));
        Set("BITOR", static (ref Args a) => Bitwise(ref a, '|'));
        Set("BITXOR", static (ref Args a) => Bitwise(ref a, '^'));
        Set("BITLSHIFT", static (ref Args a) => Shift(ref a, left: true));
        Set("BITRSHIFT", static (ref Args a) => Shift(ref a, left: false));

        // Whether two numbers are the same, and whether one is at least another: to the last bit, not in fifteen digits
        // as the comparison operators see them (measured: DELTA(0.1+0.2,0.3) is 0, GESTEP(0.3,0.1+0.2) is 0).
        // The second number is read first (measured: DELTA(1/0,"a") is #VALUE!).
        Set("DELTA", static (ref Args a) => a.Number(1, 0) == a.Number(0) ? 1 : 0);
        Set("GESTEP", static (ref Args a) => a.Number(1, 0) <= a.Number(0) ? 1 : 0);
    }

    /// <summary>The ten digits of a number in a base hold this many values; the upper half of them is negative.</summary>
    static long Span10(int radix) => radix switch { 2 => 1L << 10, 8 => 1L << 30, _ => 1L << 40 };

    /// <summary>
    /// BIN2DEC and its kin: the text of a number in one base as a number, or as its text in another base. The places
    /// are read before the number (measured: BIN2HEX("2","a") and DEC2BIN("a","a") are #VALUE!, DEC2BIN("a",-1) is
    /// #NUM!: Excel reads these functions' arguments from the last).
    /// </summary>
    static Value FromBase(ref Args a, int from, int to)
    {
        var places = 0;
        if (to != 10 && !Places(ref a, out places, out var bad))
            return bad;
        var text = a.Text(0);
        if (a.Failed)
            return a.Failure;
        if (!ReadBase(text, from, out var value))
            return Value.BadNumber;
        return to == 10 ? value : ToBase(value, to, places);
    }

    /// <summary>DEC2BIN and its kin: a number cut toward zero (measured: -0.5 is "0", -1.5 is ten ones, 511.5 is 511).</summary>
    static Value FromDecimal(ref Args a, int to)
    {
        if (!Places(ref a, out var places, out var bad))
            return bad;
        var number = a.Number(0);
        if (a.Failed)
            return a.Failure;
        var whole = Math.Truncate(number);
        var span = Span10(to);
        if (!(whole >= -span / 2 && whole < span / 2))
            return Value.BadNumber;
        return ToBase((long)whole, to, places);
    }

    /// <summary>
    /// The count of digits a result in another base is to have: 1 to 10, a fraction cut off (measured: 2.9999998 is 2,
    /// 10.9999999 is 10, 0.5 and 11.5 are #NUM!); none where the argument is left out or left empty. An empty cell is 0.
    /// </summary>
    static bool Places(ref Args a, out int places, out Value bad)
    {
        places = 0;
        bad = default;
        if (!a.Has(1))
            return true;
        var count = a.Number(1);
        if (a.Failed)
        {
            bad = a.Failure;
            return false;
        }
        if (!(count >= 1 && count < 11))
        {
            bad = Value.BadNumber;
            return false;
        }
        places = (int)count;
        return true;
    }

    /// <summary>
    /// A number's text in a base: at most ten digits, letters of either case, nothing else (no blank, no sign, no
    /// prefix); the empty text is 0.
    /// </summary>
    static bool ReadBase(string text, int radix, out long value)
    {
        value = 0;
        if (text.Length > 10)
            return false;
        foreach (var c in text)
        {
            var digit = c is >= '0' and <= '9' ? c - '0' : c is >= 'A' and <= 'Z' ? c - 'A' + 10 : c is >= 'a' and <= 'z' ? c - 'a' + 10 : int.MaxValue;
            if (digit >= radix)
                return false;
            value = value * radix + digit;
        }
        var span = Span10(radix);
        if (value >= span / 2)
            value -= span;
        return true;
    }

    /// <summary>
    /// A number as its text in a base: a negative number in ten digits of two's complement, whatever the places say
    /// (they must still be good); a number the ten digits cannot hold is #NUM!, and so is one with more digits than places.
    /// </summary>
    static Value ToBase(long value, int radix, int places)
    {
        var span = Span10(radix);
        if (value < -span / 2 || value >= span / 2)
            return Value.BadNumber;
        var negative = value < 0;
        if (negative)
            value += span;
        Span<char> digits = stackalloc char[10];
        var at = digits.Length;
        do
        {
            var digit = (int)(value % radix);
            digits[--at] = (char)(digit < 10 ? '0' + digit : 'A' + digit - 10);
            value /= radix;
        }
        while (value != 0);
        var length = digits.Length - at;
        if (negative || places == 0)
            return new string(digits[at..]);
        if (length > places)
            return Value.BadNumber;
        return new string('0', places - length) + new string(digits[at..]);
    }

    /// <summary>A number the bit functions take: a whole number from 0 below 2^48 (measured: 2.99999999999 is #NUM!).</summary>
    static bool IsBits(double x) => x >= 0 && x < 281474976710656.0 && x == Math.Floor(x);

    /// <summary>BITAND, BITOR, BITXOR. Both numbers are read before either is checked (measured: BITAND(-1,"a") is #VALUE!).</summary>
    static Value Bitwise(ref Args a, char op)
    {
        var (x, y) = (a.Number(0), a.Number(1));
        if (a.Failed)
            return a.Failure;
        if (!IsBits(x) || !IsBits(y))
            return Value.BadNumber;
        var (m, n) = ((long)x, (long)y);
        return op switch { '&' => m & n, '|' => m | n, _ => m ^ n };
    }

    /// <summary>
    /// BITLSHIFT and BITRSHIFT: a negative shift goes the other way, a fraction of a shift is cut off. Measured: zero
    /// stays zero however far it is shifted; any other number shifted more than 53 places is #NUM!; shifted left by 49
    /// to 53 places it is 0, by less it must stay below 2^48 (BITLSHIFT(1,48) is #NUM!, BITLSHIFT(1,49) is 0).
    /// </summary>
    static Value Shift(ref Args a, bool left)
    {
        var (x, shift) = (a.Number(0), a.Number(1));
        if (a.Failed)
            return a.Failure;
        if (!IsBits(x))
            return Value.BadNumber;
        shift = Math.Truncate(shift);
        if (!left)
            shift = -shift;
        var number = (long)x;
        if (number == 0)
            return 0;
        if (Math.Abs(shift) > 53)
            return Value.BadNumber;
        if (shift <= 0)
            return number >> (int)-shift;
        if (shift > 48)
            return 0;
        return number < 1L << (48 - (int)shift) ? number << (int)shift : Value.BadNumber;
    }
}
