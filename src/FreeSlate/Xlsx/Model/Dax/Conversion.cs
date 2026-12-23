using System.Globalization;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// Values as values of another type (measured, tests/corpus/xlsx/questions/dax/05). A text is read in the model's language: in German "1,5" is one and
/// a half and "1.5" fifteen; what is no number is tried as a date.
/// </summary>
static class Conversion
{
    /// <summary>A value as a floating-point number.</summary>
    public static double Number(in ModelValue value, Run run) => value.Kind != ModelValue.TextKind ? value.Number
        : TryNumber(value.Text, run, out var number) ? number
        : throw new DaxException(DaxError.Value, $"The text \"{Shortened(value.Text)}\" is no number.");

    static string Shortened(string text) => text.Length <= 40 ? text : text[..40] + "…";

    public static bool TryNumber(string text, Run run, out double number) => TryPlain(text, run.Culture, out number) || DaxDates.TryRead(text, run.Culture, run.Now, out number);

    /// <summary>
    /// A number as the language writes it: a sign before or after it or parentheses, the currency before or after it, separators of thousands
    /// anywhere, an exponent. A percent sign is not read (measured).
    /// </summary>
    public static bool TryPlain(ReadOnlySpan<char> text, Culture culture, out double number)
    {
        number = 0;
        text = text.Trim(" \t\r\n\v\f");
        if (text.Length is 0 or > 400)
            return false;
        Span<char> plain = stackalloc char[text.Length + 1];
        var (length, digits, negative, signed, point, money) = (0, 0, false, false, false, false);
        if (text[0] == '(' && text[^1] == ')')
        {
            (negative, signed) = (true, true);
            text = text[1..^1].Trim(' ');
        }
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (char.IsAsciiDigit(c))
            {
                plain[length++] = c;
                digits++;
            }
            else if (c == culture.DecimalSeparator && !point)
            {
                plain[length++] = '.';
                point = true;
            }
            else if (c == culture.GroupSeparator && digits > 0)
            {
                // Passed over, behind the decimal separator too: "1,234.5" is 1.2345 in German.
            }
            else if (c is '+' or '-' && !signed && (length == 0 || i == text.Length - 1))
                (negative, signed) = (c == '-', true);
            else if (!money && text[i..].StartsWith(culture.CurrencySymbol, StringComparison.Ordinal))
            {
                money = true;
                i += culture.CurrencySymbol.Length - 1;
            }
            else if (c is 'e' or 'E' && digits > 0)
            {
                var rest = text[(i + 1)..];
                if (rest.Length > 0 && rest[0] is '+' or '-')
                    rest = rest[1..];
                if (rest.Length is 0 or > 5 || rest.ContainsAnyExceptInRange('0', '9'))
                    return false;
                plain[length++] = 'E';
                text[(i + 1)..].CopyTo(plain[length..]);
                length += text.Length - i - 1;
                break;
            }
            else if (c != ' ' || length > 0 && i < text.Length - 1 && !Ends(text[i..], culture))
                return false;
        }
        if (digits == 0 || !double.TryParse(plain[..length], NumberStyles.Float, CultureInfo.InvariantCulture, out number) || !double.IsFinite(number))
            return false;
        if (negative)
            number = -number;
        return true;

        // Blanks may stand before the currency or the sign at the end.
        static bool Ends(ReadOnlySpan<char> rest, Culture culture) => rest.TrimStart(' ') is var last && (last is "-" or "+" || last.SequenceEqual(culture.CurrencySymbol));
    }

    /// <summary>A number of days as a date.</summary>
    public static ModelValue Date(double days) => ModelValue.OfDate(days);

    /// <summary>A number as an amount of money: four decimals, halves away from zero (measured: 1.00005 is 1.0001).</summary>
    public static ModelValue Money(double number)
    {
        // As written in decimals: 1.00015 lies a little below, and yet it is half a unit.
        if (Math.Abs(number) >= 922337203685477.58)
            throw new DaxException(DaxError.Value, "The number is too large for an amount of money.");
        if (double.IsNaN(number))
            throw new DaxException(DaxError.Value, "This is no number and no amount of money.");
        return ModelValue.OfMoney((long)Math.Round((decimal)number * 10000m, MidpointRounding.AwayFromZero));
    }

    /// <summary>A number as a whole one: halves away from zero.</summary>
    public static ModelValue Whole(double number)
    {
        var rounded = Math.Round(number, MidpointRounding.AwayFromZero);
        if (!(Math.Abs(rounded) < 9223372036854775808.0))
            throw new DaxException(DaxError.Value, "The number is too large for a whole one.");
        return ModelValue.Of((long)rounded);
    }

    /// <summary>
    /// A value as true or false: a number is true unless it is zero, a text by the words TRUE and FALSE, in every language, or by the number it reads
    /// as. A blank and an empty text stay blanks, which count as false.
    /// </summary>
    public static ModelValue Logical(in ModelValue value, Run run)
    {
        switch (value.Kind)
        {
            case 0 or ModelValue.LogicalKind:
                return value;
            case ModelValue.TextKind:
                {
                    var text = value.Text;
                    if (text.Length == 0)
                        return default;
                    if (text.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
                        return ModelValue.Of(true);
                    if (text.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
                        return ModelValue.Of(false);
                    return TryNumber(text, run, out var number) ? ModelValue.Of(number != 0)
                        : throw new DaxException(DaxError.Value, $"The text \"{Shortened(text)}\" is neither true nor false.");
                }
            case ModelValue.WholeKind or ModelValue.MoneyKind:
                return ModelValue.Of(value.Whole != 0);
            case ModelValue.BinaryKind:
                throw new DaxException(DaxError.Value, "Bytes are neither true nor false.");
            default:
                return ModelValue.Of(value.Number != 0);
        }
    }

    /// <summary>
    /// A value as a text, as &amp; joins it: a decimal number with fifteen digits and the language's decimal separator, without separators of
    /// thousands; a day as the language writes it short, with the time where it has one; TRUE and FALSE in every language.
    /// </summary>
    public static string Text(in ModelValue value, Culture culture)
    {
        switch (value.Kind)
        {
            case 0:
                return "";
            case ModelValue.TextKind:
                return value.Text;
            case ModelValue.WholeKind:
                return value.Whole.ToString(CultureInfo.InvariantCulture);
            case ModelValue.LogicalKind:
                return value.Logical ? "TRUE" : "FALSE";
            case ModelValue.MoneyKind:
                return (value.Whole / 10000m).ToString("0.####", CultureInfo.InvariantCulture).Replace('.', culture.DecimalSeparator);
            case ModelValue.DateKind:
                return DaxDates.Text(value.Number, culture);
            case ModelValue.BinaryKind:
                throw new DaxException(DaxError.Value, "Bytes are no text.");
            default:
                return Text(value.Number, culture);
        }
    }

    /// <summary>A number with fifteen digits: 0.1+0.2 is "0,3"; from 1E+15 on with an exponent, small ones written out as long as fifteen decimals show them.</summary>
    public static string Text(double number, Culture culture)
    {
        if (double.IsNaN(number))
            return "-nan(ind)";
        if (double.IsInfinity(number))
            return number > 0 ? "inf" : "-inf";
        if (number == 0)
            return "0";
        Span<char> buffer = stackalloc char[32];
        number.TryFormat(buffer, out var length, "E14", CultureInfo.InvariantCulture);
        var written = buffer[..length];
        var at = written.IndexOf('E');
        var exponent = int.Parse(written[(at + 1)..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        var negative = written[0] == '-';
        // The fifteen digits without the point, without zeros at the end.
        Span<char> digits = stackalloc char[15];
        var count = 0;
        foreach (var c in written[..at])
        {
            if (char.IsAsciiDigit(c))
                digits[count++] = c;
        }
        while (count > 1 && digits[count - 1] == '0')
            count--;
        var text = new System.Text.StringBuilder(24);
        if (negative)
            text.Append('-');
        if (exponent is >= 15 or < -15 || exponent < 0 && count - exponent - 1 > 15)
        {
            text.Append(digits[0]);
            if (count > 1)
                text.Append(culture.DecimalSeparator).Append(digits[1..count]);
            return text.Append('E').Append(exponent < 0 ? '-' : '+').Append(Math.Abs(exponent).ToString("00", CultureInfo.InvariantCulture)).ToString();
        }
        if (exponent < 0)
            return text.Append('0').Append(culture.DecimalSeparator).Append('0', -exponent - 1).Append(digits[..count]).ToString();
        if (count <= exponent + 1)
            return text.Append(digits[..count]).Append('0', exponent + 1 - count).ToString();
        return text.Append(digits[..(exponent + 1)]).Append(culture.DecimalSeparator).Append(digits[(exponent + 1)..count]).ToString();
    }

    /// <summary>A value as one of a type; a blank stays one.</summary>
    public static ModelValue To(in ModelValue value, DaxType type, Run run)
    {
        if (value.IsBlank)
            return value;
        switch (type)
        {
            case DaxType.Text:
                return value.Kind == ModelValue.TextKind ? value : ModelValue.Of(Text(value, run.Culture));
            case DaxType.Whole:
                return value.Kind switch
                {
                    ModelValue.WholeKind => value,
                    ModelValue.LogicalKind => ModelValue.Of(value.Whole),
                    // The half of a text goes to the even number, that of a number away from zero (measured: LEFT("hello","2,5") is "he",
                    // LEFT("hello",2.5) is "hel").
                    ModelValue.TextKind => Whole(Math.Round(Number(value, run), MidpointRounding.ToEven)),
                    _ => Whole(Number(value, run)),
                };
            case DaxType.Decimal:
                return value.Kind == ModelValue.DecimalKind ? value : ModelValue.Of(Number(value, run));
            case DaxType.Currency:
                return value.Kind switch
                {
                    ModelValue.MoneyKind => value,
                    ModelValue.WholeKind or ModelValue.LogicalKind => ModelValue.OfMoney(value.Whole * 10000),
                    _ => Money(Number(value, run)),
                };
            case DaxType.Date:
                return value.Kind switch
                {
                    ModelValue.DateKind => value,
                    ModelValue.TextKind => DaxDates.TryRead(value.Text, run.Culture, run.Now, out var days) ? ModelValue.OfDate(days)
                        : TryPlain(value.Text, run.Culture, out var number) ? ModelValue.OfDate(number)
                        : throw new DaxException(DaxError.Value, $"The text \"{Shortened(value.Text)}\" is no date."),
                    _ => ModelValue.OfDate(value.Number),
                };
            case DaxType.Logical:
                return Logical(value, run);
            default:
                return value;
        }
    }
}
