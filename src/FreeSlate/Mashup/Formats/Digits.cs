using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>
/// A number as decimal digits, ready to be written: 0.DIGITS times ten to the power of <see cref="Scale"/>. Numbers kept
/// as doubles give the fifteen digits that can be trusted, or seventeen where all are asked for; so Excel's evaluator
/// writes them, which counts in its rounding: 1.005 with two decimals is 1.01, though the double lies below the middle.
/// </summary>
readonly struct Digits
{
    Digits(bool negative, string text, int scale)
    {
        text = text.TrimEnd('0');
        var zeros = text.Length - text.AsSpan().TrimStart('0').Length;
        (IsNegative, Text, Scale) = (negative, zeros == 0 ? text : text[zeros..], text.Length == zeros ? 0 : scale - zeros);
    }

    public bool IsNegative { get; }

    /// <summary>The digits from the first that is not zero to the last that is not; empty for zero.</summary>
    public string Text { get; }

    /// <summary>How many of the digits stand before the decimal point; fewer than none for small numbers.</summary>
    public int Scale { get; }

    public bool IsZero => Text.Length == 0;

    /// <summary>The digits of a number that is one and not infinite.</summary>
    public static Digits Of(MNumber number, int precision) =>
        !number.IsReal && number.TryDecimal(out var exact) ? Of(exact) : Of(number.Double, precision);

    public static Digits Of(double number, int precision)
    {
        // The shortest digits that mean the number are its first fifteen where they are no more than that. Otherwise it
        // is rounded from many of its digits, where a five goes up (measured: 1e15 + 0.3 is 1000000000000000.3, though
        // the double is 1000000000000000.25 and rounding to even gave a two).
        var digits = Read(Math.Abs(number).ToString("R", CultureInfo.InvariantCulture));
        // The smallest doubles have fewer digits than fifteen that count, and show them all the same.
        if (precision > 15 || digits.Text.Length > precision || Math.Abs(number) < 2.2250738585072014E-308)
            digits = Read(Math.Abs(number).ToString("E40", CultureInfo.InvariantCulture)).Rounded(precision);
        return double.IsNegative(number) ? new Digits(true, digits.Text, digits.Scale) : digits;

        // "12.5" or "1.25E+001"
        static Digits Read(string text)
        {
            var e = text.IndexOf('E');
            var exponent = e < 0 ? 0 : int.Parse(text.AsSpan(e + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
            var mantissa = e < 0 ? text : text[..e];
            var point = mantissa.IndexOf('.');
            return new Digits(false, point < 0 ? mantissa : mantissa.Remove(point, 1), (point < 0 ? mantissa.Length : point) + exponent);
        }
    }

    public static Digits Of(decimal number)
    {
        var text = Math.Abs(number).ToString(CultureInfo.InvariantCulture);
        var point = text.IndexOf('.');
        return new Digits(number < 0, point < 0 ? text : text.Remove(point, 1), point < 0 ? text.Length : point);
    }

    /// <summary>The number times a power of ten.</summary>
    public Digits Shifted(int places) => IsZero ? this : new(IsNegative, Text, Scale + places);

    /// <summary>The number rounded to so many digits from the first on; halves go up. Negative counts of digits leave nothing.</summary>
    public Digits Rounded(int count)
    {
        if (count >= Text.Length)
            return this;
        if (count < 0 || count == 0 && Text[0] < '5')
            return new Digits(IsNegative, "", 0);
        if (Text[count] < '5')
            return new Digits(IsNegative, Text[..count], Scale);
        var kept = Text[..count].ToCharArray();
        for (var i = count - 1; i >= 0; i--)
        {
            if (kept[i] != '9')
            {
                kept[i]++;
                return new Digits(IsNegative, new string(kept, 0, i + 1), Scale);
            }
        }
        return new Digits(IsNegative, "1", Scale + 1);
    }

    /// <summary>The digit at a place before (0 is the ones, 1 the tens) or behind (-1 the tenths) the decimal point.</summary>
    public char At(int place)
    {
        var index = Scale - 1 - place;
        return (uint)index < (uint)Text.Length ? Text[index] : '0';
    }
}
