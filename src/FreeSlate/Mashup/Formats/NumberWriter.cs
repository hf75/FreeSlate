using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// Writes numbers by a format: a letter for one of the standard ones ("N2", "P", "E3") or a picture of the number of
/// one's own ("#,##0.00;(0)"), as the pages on number formats of .NET describe them, whose engine Excel evaluates M with.
/// </summary>
static class NumberWriter
{
    /// <summary>A number the way it is written where no format is named: all digits it takes to read it back the same.</summary>
    public static string Plain(MNumber number, NumberFormatInfo info)
    {
        number = Settled(number);
        if (Special(number.Double, info) is { } special)
            return special;
        if (!number.IsReal)
            return WrittenOut(number, info);
        // Fifteen digits, or seventeen where these do not lead back to the number.
        var digits = Digits.Of(number.Double, 15);
        return Back(digits) == number.Double ? General(digits, 0, 'E', info, 15) : General(Digits.Of(number.Double, 17), 0, 'E', info, 17);
    }

    /// <summary>A number that is no double has no exponent, however small it is (measured: 1e-20 is "0.00000000000000000001").</summary>
    static string WrittenOut(MNumber number, NumberFormatInfo info)
    {
        var digits = Digits.Of(number, 29);
        return digits.IsZero ? "0" : Sign(digits, info) + Fixed(digits, Math.Max(0, digits.Text.Length - digits.Scale), null, null, info.NumberDecimalSeparator);
    }

    static double Back(Digits digits) => digits.IsZero ? 0 : (digits.IsNegative ? -1 : 1) * double.Parse("0." + digits.Text + "E" + digits.Scale.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);

    /// <summary>
    /// A whole number that calculating gave as one that is kept whole: all of its digits are written up to 64 bits, beyond
    /// that fifteen as for decimals (measured: 2147483647 * 2147483647 is 4611686014132420608, 1e20 / 3 is 33333333333333300000).
    /// </summary>
    static MNumber Settled(MNumber number)
    {
        var real = number.Double;
        if (!number.IsReal || Math.Floor(real) != real || real == 0)
            return number;
        return number.TryWhole(out var whole) ? MNumber.Of(whole) : number.TryDecimal(out var exact) ? MNumber.Of(exact) : number;
    }

    static string? Special(double number, NumberFormatInfo info) =>
        double.IsNaN(number) ? info.NaNSymbol : double.IsPositiveInfinity(number) ? info.PositiveInfinitySymbol : double.IsNegativeInfinity(number) ? info.NegativeInfinitySymbol : null;

    /// <summary>A number by a format. Throws a <see cref="FormatException"/> for one that is none.</summary>
    public static string Write(MNumber number, string format, NumberFormatInfo info)
    {
        if (format.Length == 0)
            return Plain(number, info);
        // A whole number that calculating gave and that is too large for 64 bits is written without a look at the format
        // (measured: 2 to the power of 64 by "N0" is 18446744073709600000, without separators).
        var standard = IsStandard(format, out var letter, out var precision);
        var kind = char.ToUpperInvariant(letter);
        if (standard && kind is 'D' or 'X' && standard)
            return Whole(number, letter, precision, info);
        if (number.IsReal && Settled(number) is { IsReal: false } settled)
        {
            number = settled;
            if (!number.TryWhole(out _))
                return Plain(number, info);
        }
        if (Special(number.Double, info) is { } special)
            return special;
        if (!standard)
            return Picture(number, format, info);
        switch (kind)
        {
            case 'R':
                return Plain(number, info);
            case 'E':
            {
                var decimals = precision < 0 ? 6 : precision;
                var digits = Digits.Of(number, decimals > 14 ? 17 : 15).Rounded(decimals + 1);
                return Sign(digits, info) + Scientific(digits, decimals, letter, 3, true, info);
            }
            case 'F':
            {
                var decimals = precision < 0 ? info.NumberDecimalDigits : precision;
                var digits = Digits.Of(number, 15);
                digits = digits.Rounded(digits.Scale + decimals);
                return Sign(digits, info) + Fixed(digits, decimals, null, null, info.NumberDecimalSeparator);
            }
            case 'G' when precision <= 0 && !number.IsReal:
                return WrittenOut(number, info);
            case 'G':
                return General(Digits.Of(number, precision > 15 ? 17 : 15), precision, letter == 'g' ? 'e' : 'E', info, number.IsReal ? 15 : 29);
            case 'N':
            {
                var decimals = precision < 0 ? info.NumberDecimalDigits : precision;
                var digits = Digits.Of(number, 15);
                digits = digits.Rounded(digits.Scale + decimals);
                var text = Fixed(digits, decimals, info.NumberGroupSizes, info.NumberGroupSeparator, info.NumberDecimalSeparator);
                return digits is { IsNegative: true, IsZero: false } ? Pattern(NumberNegative[info.NumberNegativePattern], text, "", info) : text;
            }
            case 'C':
            {
                var decimals = precision < 0 ? info.CurrencyDecimalDigits : precision;
                var digits = Digits.Of(number, 15);
                digits = digits.Rounded(digits.Scale + decimals);
                var text = Fixed(digits, decimals, info.CurrencyGroupSizes, info.CurrencyGroupSeparator, info.CurrencyDecimalSeparator);
                return Pattern(digits is { IsNegative: true, IsZero: false } ? CurrencyNegative[info.CurrencyNegativePattern] : CurrencyPositive[info.CurrencyPositivePattern], text, info.CurrencySymbol, info);
            }
            case 'P':
            {
                var decimals = precision < 0 ? info.PercentDecimalDigits : precision;
                var digits = Digits.Of(number, 15).Shifted(2);
                digits = digits.Rounded(digits.Scale + decimals);
                var text = Fixed(digits, decimals, info.PercentGroupSizes, info.PercentGroupSeparator, info.PercentDecimalSeparator);
                return Pattern(digits is { IsNegative: true, IsZero: false } ? PercentNegative[info.PercentNegativePattern] : PercentPositive[info.PercentPositivePattern], text, info.PercentSymbol, info);
            }
            default:
                throw new FormatException($"\"{format}\" is no format of numbers.");
        }
    }

    /// <summary>A letter, and up to two digits for the precision.</summary>
    static bool IsStandard(string format, out char letter, out int precision)
    {
        (letter, precision) = (format[0], -1);
        if (!char.IsAsciiLetter(letter) || format.Length > 3)
            return false;
        for (var i = 1; i < format.Length; i++)
        {
            if (!char.IsAsciiDigit(format[i]))
                return false;
            precision = Math.Max(precision, 0) * 10 + (format[i] - '0');
        }
        return true;
    }

    static string Sign(Digits digits, NumberFormatInfo info) => digits is { IsNegative: true, IsZero: false } ? info.NegativeSign : "";

    // Where the sign, the symbol and the number stand, by the numbers the fields of a NumberFormatInfo use for them.
    internal static readonly string[] NumberNegative = ["(n)", "-n", "- n", "n-", "n -"];
    internal static readonly string[] CurrencyPositive = ["$n", "n$", "$ n", "n $"];
    internal static readonly string[] CurrencyNegative = ["($n)", "-$n", "$-n", "$n-", "(n$)", "-n$", "n-$", "n$-", "-n $", "-$ n", "n $-", "$ n-", "$ -n", "n- $", "($ n)", "(n $)", "$- n"];
    internal static readonly string[] PercentPositive = ["n $", "n$", "$n", "$ n"];
    internal static readonly string[] PercentNegative = ["-n $", "-n$", "-$n", "$-n", "$n-", "n-$", "n$-", "-$ n", "n $-", "$ n-", "$ -n", "n- $"];

    static string Pattern(string pattern, string number, string symbol, NumberFormatInfo info)
    {
        var text = new StringBuilder();
        foreach (var c in pattern)
            text.Append(c switch { 'n' => number, '$' => symbol, '-' => info.NegativeSign, _ => c.ToString() });
        return text.ToString();
    }

    /// <summary>Digits before the point, in groups where these have sizes, and so many behind it.</summary>
    static string Fixed(Digits digits, int decimals, int[]? groups, string? separator, string point)
    {
        var text = new StringBuilder();
        var whole = Math.Max(digits.Scale, 1);
        for (var place = whole - 1; place >= 0; place--)
        {
            text.Append(digits.At(place));
            if (separator != null && place > 0 && EndsGroup(place, groups!))
                text.Append(separator);
        }
        if (decimals > 0)
        {
            text.Append(point);
            for (var place = -1; place >= -decimals; place--)
                text.Append(digits.At(place));
        }
        return text.ToString();
    }

    /// <summary>Whether a separator stands after so many digits, counted from the point: sizes of groups from there on, the last for all further ones, 0 for no more.</summary>
    static bool EndsGroup(int place, int[] sizes)
    {
        var end = 0;
        for (var i = 0; ; i = Math.Min(i + 1, sizes.Length - 1))
        {
            if (sizes.Length == 0 || sizes[i] == 0)
                return false;
            end += sizes[i];
            if (end >= place)
                return end == place;
        }
    }

    static string Scientific(Digits digits, int decimals, char letter, int exponentDigits, bool plus, NumberFormatInfo info)
    {
        var text = new StringBuilder().Append(digits.IsZero ? '0' : digits.Text[0]);
        if (decimals > 0)
        {
            text.Append(info.NumberDecimalSeparator);
            for (var i = 1; i <= decimals; i++)
                text.Append(i < digits.Text.Length ? digits.Text[i] : '0');
        }
        return text.Append(Exponent(digits.IsZero ? 0 : digits.Scale - 1, letter, exponentDigits, plus, info)).ToString();
    }

    static string Exponent(int exponent, char letter, int digits, bool plus, NumberFormatInfo info) =>
        letter + (exponent < 0 ? info.NegativeSign : plus ? info.PositiveSign : "") + Math.Abs(exponent).ToString(CultureInfo.InvariantCulture).PadLeft(digits, '0');

    /// <summary>The shorter of the fixed and the scientific way of writing.</summary>
    static string General(Digits digits, int precision, char letter, NumberFormatInfo info, int usual)
    {
        if (precision <= 0)
            precision = usual;
        digits = digits.Rounded(precision);
        if (digits.IsZero)
            return "0";
        var scientific = digits.Scale > precision || digits.Scale < -3;
        return Sign(digits, info) + (scientific
            ? Scientific(digits, digits.Text.Length - 1, letter, 2, true, info)
            : Fixed(digits, Math.Max(0, digits.Text.Length - digits.Scale), null, null, info.NumberDecimalSeparator));
    }

    /// <summary>The formats D and X, for whole numbers only.</summary>
    static string Whole(MNumber number, char letter, int precision, NumberFormatInfo info)
    {
        if (!number.TryWhole(out var whole))
            throw MException.Expression("The formats D and X are for whole numbers.", number);
        if (char.ToUpperInvariant(letter) == 'D')
        {
            var digits = Digits.Of(whole);
            return Sign(digits, info) + Fixed(digits, 0, null, null, "").PadLeft(Math.Max(precision, 1), '0');
        }
        var hexadecimal = whole.ToString("X", CultureInfo.InvariantCulture);
        return (letter == 'x' ? hexadecimal.ToLowerInvariant() : hexadecimal).PadLeft(Math.Max(precision, 1), '0');
    }

    // --- Pictures -------------------------------------------------------------------------------------------------

    static string Picture(MNumber number, string format, NumberFormatInfo info)
    {
        var sections = Sections(format);
        var digits = Digits.Of(number, 15);
        // The second section is for negative numbers and has no sign but its own; the third for zero.
        var negative = digits is { IsNegative: true, IsZero: false };
        var section = digits.IsZero && sections.Count > 2 && sections[2].Length > 0 ? 2 : negative && sections.Count > 1 && sections[1].Length > 0 ? 1 : 0;
        while (true)
        {
            var picture = new NumberPicture(sections[section]);
            var shown = picture.Rounded(digits);
            // What rounds to zero is written as zero is.
            if (shown.IsZero && !digits.IsZero && section != 2 && sections.Count > 2 && sections[2].Length > 0)
            {
                (section, digits) = (2, shown);
                continue;
            }
            var text = picture.Write(shown, info);
            return negative && section == 0 && !shown.IsZero ? info.NegativeSign + text : text;
        }
    }

    /// <summary>The sections of a picture, which semicolons outside of quotes part.</summary>
    static List<string> Sections(string format)
    {
        var sections = new List<string>();
        var start = 0;
        for (var i = 0; i < format.Length; i++)
        {
            switch (format[i])
            {
                case '\\':
                    i++;
                    break;
                case '\'' or '"':
                    var close = format.IndexOf(format[i], i + 1);
                    i = close < 0 ? format.Length : close;
                    break;
                case ';':
                    sections.Add(format[start..i]);
                    start = i + 1;
                    break;
            }
        }
        sections.Add(format[Math.Min(start, format.Length)..]);
        return sections;
    }
}

/// <summary>One section of a picture of numbers: places for digits (0 and #), a point, separators, percent signs, an exponent, and text between.</summary>
sealed class NumberPicture
{
    enum Kind { Text, Zero, Digit, Point, Percent, PerMille, Exponent }

    readonly record struct Part(Kind Kind, string Text, int Digits = 0, bool Plus = false);

    readonly List<Part> parts = [];
    readonly int before, behind, firstZero = int.MaxValue, lastZero;
    readonly int shift;
    readonly bool grouped, scientific;

    public NumberPicture(string picture)
    {
        var (places, point, commas) = (0, -1, 0);
        var text = "";
        for (var i = 0; i < picture.Length; i++)
        {
            var c = picture[i];
            switch (c)
            {
                case '0' or '#':
                    Text();
                    if (c == '0')
                    {
                        if (firstZero == int.MaxValue)
                            firstZero = places;
                        lastZero = places + 1;
                    }
                    // Commas between places ask for groups.
                    if (commas > 0 && point < 0)
                        grouped = true;
                    commas = 0;
                    parts.Add(new Part(c == '0' ? Kind.Zero : Kind.Digit, ""));
                    places++;
                    break;
                case '.':
                    if (point >= 0)
                        break;
                    Text();
                    // Commas right before the point, or at the end, each leave out three digits.
                    shift -= 3 * commas;
                    commas = 0;
                    point = places;
                    parts.Add(new Part(Kind.Point, ""));
                    break;
                case ',':
                    if (places > 0 && point < 0)
                        commas++;
                    break;
                case '%' or '‰':
                    Text();
                    shift += c == '%' ? 2 : 3;
                    parts.Add(new Part(c == '%' ? Kind.Percent : Kind.PerMille, ""));
                    break;
                case '\'' or '"':
                    var close = picture.IndexOf(c, i + 1);
                    text += close < 0 ? picture[(i + 1)..] : picture[(i + 1)..close];
                    i = close < 0 ? picture.Length : close;
                    break;
                case '\\':
                    if (i + 1 < picture.Length)
                        text += picture[++i];
                    break;
                case 'E' or 'e' when IsExponent(picture, i, out var end, out var plus):
                    Text();
                    scientific = true;
                    parts.Add(new Part(Kind.Exponent, c.ToString(), end - i - 1 - (picture[i + 1] is '+' or '-' ? 1 : 0), plus));
                    i = end - 1;
                    break;
                default:
                    text += c;
                    break;
            }
        }
        Text();
        if (point < 0)
        {
            shift -= 3 * commas;
            point = places;
        }
        (before, behind) = (point, places - point);

        void Text()
        {
            if (text.Length > 0)
                parts.Add(new Part(Kind.Text, text));
            text = "";
        }
    }

    static bool IsExponent(string picture, int at, out int end, out bool plus)
    {
        end = at + 1;
        plus = end < picture.Length && picture[end] == '+';
        if (end < picture.Length && picture[end] is '+' or '-')
            end++;
        var first = end;
        while (end < picture.Length && picture[end] == '0')
            end++;
        return end > first;
    }

    /// <summary>The number as the picture shows it: with its percent signs and commas counted in, and only as many digits as there are places for.</summary>
    public Digits Rounded(Digits digits)
    {
        if (scientific)
            return digits.Rounded(before + behind);
        digits = digits.Shifted(shift);
        return digits.Rounded(digits.Scale + behind);
    }

    public string Write(Digits digits, NumberFormatInfo info)
    {
        var text = new StringBuilder();
        // The exponent moves the point so that the places before it are filled.
        var exponent = scientific && !digits.IsZero ? digits.Scale - before : 0;
        if (scientific)
            digits = digits.Shifted(-exponent);
        var highest = Math.Max(digits.IsZero ? 0 : digits.Scale, before - firstZero);
        var lowest = Math.Max(lastZero - before, digits.IsZero ? 0 : digits.Text.Length - digits.Scale);
        var place = before - 1;
        var first = true;
        foreach (var part in parts)
        {
            switch (part.Kind)
            {
                case Kind.Zero or Kind.Digit:
                    if (first)
                    {
                        // More digits than places before the point: they all stand at the first place.
                        for (var i = highest - 1; i > place; i--)
                            Put(i);
                        first = false;
                    }
                    if (place >= 0 ? place < highest : -place <= lowest)
                        Put(place);
                    place--;
                    break;
                case Kind.Point:
                    if (first && before == 0)
                    {
                        for (var i = highest - 1; i >= 0; i--)
                            Put(i);
                        first = false;
                    }
                    if (behind > 0 && lowest > 0)
                        text.Append(info.NumberDecimalSeparator);
                    break;
                case Kind.Percent:
                    text.Append(info.PercentSymbol);
                    break;
                case Kind.PerMille:
                    text.Append(info.PerMilleSymbol);
                    break;
                case Kind.Exponent:
                    text.Append(part.Text).Append(exponent < 0 ? info.NegativeSign : part.Plus ? info.PositiveSign : "")
                        .Append(Math.Abs(exponent).ToString(CultureInfo.InvariantCulture).PadLeft(part.Digits, '0'));
                    break;
                default:
                    text.Append(part.Text);
                    break;
            }
        }
        return text.ToString();

        void Put(int at)
        {
            text.Append(digits.At(at));
            if (grouped && at > 0 && Ends(at))
                text.Append(info.NumberGroupSeparator);
        }

        bool Ends(int at)
        {
            var sizes = info.NumberGroupSizes;
            var end = 0;
            for (var i = 0; ; i = Math.Min(i + 1, sizes.Length - 1))
            {
                if (sizes.Length == 0 || sizes[i] == 0)
                    return false;
                end += sizes[i];
                if (end >= at)
                    return end == at;
            }
        }
    }
}
