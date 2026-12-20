using System.Globalization;

namespace FreeSlate.Xlsx.Formats;

/// <summary>
/// A number's size as Excel shows it: its first fifteen significant digits and the place of the decimal point. What a
/// format shows is rounded from these digits, half away from zero, never from the binary number behind them: 1.005 with
/// two decimals is 1.01, and digits beyond the fifteenth are zeros.
/// </summary>
readonly struct Digits15
{
    /// <summary>The significant digits without zeros at their end; empty for zero.</summary>
    public readonly string Digits;

    /// <summary>How many of the digits stand before the decimal point; zero or less for a number below one tenth times ten (0.00123 is "123" with -2).</summary>
    public readonly int Point;

    public Digits15(string digits, int point)
    {
        Digits = digits;
        Point = digits.Length == 0 ? 0 : point;
    }

    public bool IsZero => Digits.Length == 0;

    /// <summary>A whole number written in digits ("" for zero), one more.</summary>
    public static string Increment(string digits)
    {
        var characters = digits.ToCharArray();
        for (var i = characters.Length - 1; i >= 0; i--)
        {
            if (characters[i] != '9')
            {
                characters[i]++;
                return new string(characters);
            }
            characters[i] = '0';
        }
        return "1" + new string(characters);
    }

    /// <summary>The digits of a number's size (its sign is the caller's).</summary>
    public static Digits15 Of(double number)
    {
        number = Math.Abs(number);
        if (number == 0 || !double.IsFinite(number))
            return new Digits15("", 0);
        // d.ddddddddddddddE+XXX: fifteen digits and the exponent of the first.
        Span<char> buffer = stackalloc char[32];
        number.TryFormat(buffer, out var written, "E14", CultureInfo.InvariantCulture);
        var text = buffer[..written];
        var e = text.IndexOf('E');
        var exponent = int.Parse(text[(e + 1)..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        Span<char> digits = stackalloc char[15];
        digits[0] = text[0];
        text.Slice(2, 14).CopyTo(digits[1..]);
        var count = 15;
        while (count > 0 && digits[count - 1] == '0')
            count--;
        return new Digits15(new string(digits[..count]), exponent + 1);
    }

    /// <summary>The number times a power of ten.</summary>
    public Digits15 Shift(int power) => new(Digits, Point + power);

    /// <summary>The exponent of the first digit: the number is d.ddd times ten to this power.</summary>
    public int Exponent => Point - 1;

    /// <summary>
    /// The number rounded to a count of decimals, half away from zero: the digits of its whole part (empty for none)
    /// and its decimals, as many as asked for.
    /// </summary>
    public void Round(int places, out string whole, out string fraction)
    {
        var kept = Rounded(Point + places);
        // kept is the number as a whole count of the last place.
        if (kept.Length <= places)
        {
            whole = "";
            fraction = kept.PadLeft(places, '0');
        }
        else
        {
            whole = kept[..^places];
            fraction = places == 0 ? "" : kept[^places..];
        }
        if (whole.Length > 0 && whole[0] == '0')
            whole = whole.TrimStart('0');
    }

    /// <summary>The number rounded to a count of significant digits.</summary>
    public Digits15 Significant(int count)
    {
        if (Digits.Length <= count)
            return this;
        var kept = Rounded(count);
        // A carry out of the first digit makes the number one digit longer: 9.99 becomes 10.
        var point = Point + (kept.Length - count);
        return new Digits15(kept.TrimEnd('0'), point);
    }

    /// <summary>The first digits up to a cut, the last one rounded up where the digit behind the cut is five or more; zeros fill a cut beyond the digits.</summary>
    string Rounded(int cut)
    {
        if (cut < 0 || Digits.Length == 0)
            return "";
        if (cut >= Digits.Length)
            return Digits.PadRight(cut, '0');
        if (Digits[cut] < '5')
            return Digits[..cut];
        Span<char> kept = stackalloc char[cut + 1];
        kept[0] = '0';
        Digits.AsSpan(0, cut).CopyTo(kept[1..]);
        var i = cut;
        while (true)
        {
            if (i == 0)
            {
                kept[0] = '1';
                break;
            }
            if (kept[i] == '9')
                kept[i--] = '0';
            else
            {
                kept[i]++;
                break;
            }
        }
        return new string(kept[0] == '0' ? kept[1..] : kept);
    }

    /// <summary>The number as a double again, exact to its fifteen digits.</summary>
    public double ToDouble() =>
        Digits.Length == 0 ? 0 : double.Parse(string.Concat("0.", Digits, "E", Point.ToString(CultureInfo.InvariantCulture)), NumberStyles.Float, CultureInfo.InvariantCulture);
}
