using System.Globalization;
using System.Runtime.CompilerServices;
using FreeSlate.Xlsx;

namespace FreeSlate.Vba;

/// <summary>
/// What a program's conversions take from the user's language and country: how texts read as numbers and dates, how numbers and
/// dates are written, the words for True and False, the order of texts. A program that runs has one, made from the
/// workbook's <see cref="Culture"/>; all of it measured from Excel in German.
/// </summary>
sealed partial class VbaRegion
{
    readonly Culture culture;
    readonly string trueText, falseText;
    readonly char point, group;

    VbaRegion(Culture culture)
    {
        this.culture = culture;
        (point, group) = (culture.DecimalSeparator, culture.GroupSeparator);
        trueText = culture.TrueText[..1] + culture.TrueText[1..].ToLowerInvariant();
        falseText = culture.FalseText[..1] + culture.FalseText[1..].ToLowerInvariant();
        Words = culture.Words;
        IsGerman = culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);
    }

    public static VbaRegion Of(Culture culture, Func<DateTime>? now = null) => new(culture) { Now = now ?? (static () => DateTime.Now) };

    public static readonly VbaRegion English = Of(Culture.EnUS);

    [ThreadStatic]
    static VbaRegion? current;

    /// <summary>The region of the program that runs on this thread, English where none does.</summary>
    public static VbaRegion Current
    {
        get => current ?? English;
        set => current = value;
    }

    public Culture Culture => culture;

    public FormatWords Words { get; }

    public bool IsGerman { get; }

    /// <summary>What the system calls the half of the day an hour is in ("AMPM", "Medium Time"): nothing in German, where cells still say AM and PM.</summary>
    public string Half(int hour) => IsGerman ? "" : hour < 12 ? Words.Names.Am : Words.Names.Pm;

    public char Point => point;

    public char Group => group;

    /// <summary>The clock: a date without a year is one of this year.</summary>
    public Func<DateTime> Now { get; private init; } = static () => DateTime.Now;

    // ---- To numbers

    /// <summary>What an object is worth where a value is needed: what its default member gives.</summary>
    static VbaValue Plain(in VbaValue value)
    {
        var plain = value;
        for (var i = 0; i < 16 && plain.kind == VbaKind.Object; i++)
            plain = plain.o is VbaObject o ? o.GetDefault() : throw VbaErrors.Raise(VbaErrors.ObjectNotSet);
        return plain.kind == VbaKind.Object ? throw VbaErrors.Mismatch() : plain;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public double ToDouble(in VbaValue value) => value.kind switch
    {
        VbaKind.Double => value.Number,
        VbaKind.Long or VbaKind.Integer => value.bits,
        _ => ToDoubleOthers(value),
    };

    double ToDoubleOthers(in VbaValue value) => value.kind switch
    {
        VbaKind.Single or VbaKind.Date => value.Number,
        VbaKind.Byte or VbaKind.LongLong or VbaKind.Boolean => value.bits,
        VbaKind.Currency => value.bits / 10000.0,
        VbaKind.Decimal => (double)value.DecimalValue,
        VbaKind.Empty => 0,
        VbaKind.String => ParseDouble(value.Characters),
        VbaKind.Object => ToDouble(Plain(value)),
        VbaKind.Null => throw VbaErrors.Raise(VbaErrors.InvalidNull),
        _ => throw VbaErrors.Mismatch(),
    };

    public bool ToBoolean(in VbaValue value) => value.kind switch
    {
        VbaKind.Boolean or VbaKind.Byte or VbaKind.Integer or VbaKind.Long or VbaKind.LongLong or VbaKind.Currency => value.bits != 0,
        VbaKind.Double or VbaKind.Single or VbaKind.Date => value.Number != 0,
        VbaKind.Empty => false,
        VbaKind.String => ParseBoolean(value.Characters),
        VbaKind.Decimal => value.DecimalValue != 0,
        VbaKind.Object => ToBoolean(Plain(value)),
        VbaKind.Null => throw VbaErrors.Raise(VbaErrors.InvalidNull),
        _ => throw VbaErrors.Mismatch(),
    };

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public int ToLong(in VbaValue value) => value.kind is VbaKind.Long or VbaKind.Integer or VbaKind.Byte or VbaKind.Boolean ? (int)value.bits : ToLongOthers(value);

    int ToLongOthers(in VbaValue value) => value.kind switch
    {
        VbaKind.Double or VbaKind.Single or VbaKind.Date => VbaConvert.Long(value.Number),
        VbaKind.String => ParseWhole(value.Characters, out var radix, out var digits) ? radix is >= int.MinValue and <= uint.MaxValue && digits <= 8 ? (int)radix : throw VbaErrors.Overflowed() : VbaConvert.Long(ParseDouble(value.Characters)),
        _ => VbaConvert.Long(ToLongLong(value)),
    };

    public short ToInteger(in VbaValue value) => value.kind switch
    {
        VbaKind.Integer or VbaKind.Byte or VbaKind.Boolean => (short)value.bits,
        VbaKind.Double or VbaKind.Single or VbaKind.Date => VbaConvert.Integer(value.Number),
        VbaKind.String => ParseWhole(value.Characters, out var radix, out _) ? radix is >= 0 and <= ushort.MaxValue ? (short)radix : VbaConvert.Integer((long)(int)radix) : VbaConvert.Integer(ParseDouble(value.Characters)),
        _ => VbaConvert.Integer(ToLongLong(value)),
    };

    /// <summary>True is 255 (measured), any other number below 0 too small.</summary>
    public byte ToByte(in VbaValue value) => value.kind switch
    {
        VbaKind.Byte => (byte)value.bits,
        VbaKind.Boolean => (byte)value.bits,
        VbaKind.Double or VbaKind.Single or VbaKind.Date => VbaConvert.Byte(value.Number),
        VbaKind.String => VbaConvert.Byte(ParseDouble(value.Characters)),
        _ => VbaConvert.Byte(ToLongLong(value)),
    };

    public long ToLongLong(in VbaValue value) => value.kind switch
    {
        VbaKind.Long or VbaKind.Integer or VbaKind.Byte or VbaKind.LongLong or VbaKind.Boolean => value.bits,
        VbaKind.Double or VbaKind.Single or VbaKind.Date => VbaConvert.LongLong(value.Number),
        VbaKind.Currency => (long)decimal.Round(VbaConvert.FromCurrency(value.bits), MidpointRounding.ToEven),
        VbaKind.Decimal => VbaConvert.LongLong(value.DecimalValue),
        VbaKind.Empty => 0,
        VbaKind.String => ParseWhole(value.Characters, out var radix, out _) ? radix : TryParseDecimal(value.Characters, out var number) ? VbaConvert.LongLong(number) : VbaConvert.LongLong(ParseDouble(value.Characters)),
        VbaKind.Object => ToLongLong(Plain(value)),
        VbaKind.Null => throw VbaErrors.Raise(VbaErrors.InvalidNull),
        _ => throw VbaErrors.Mismatch(),
    };

    public float ToSingle(in VbaValue value) => value.kind == VbaKind.Single ? (float)value.Number : VbaConvert.Single(ToDouble(value));

    /// <summary>An amount in ten thousandths. A LongLong too large for it loses its upper bits, as in Excel (measured).</summary>
    public long ToCurrency(in VbaValue value) => value.kind switch
    {
        VbaKind.Currency => value.bits,
        VbaKind.Long or VbaKind.Integer or VbaKind.Byte or VbaKind.LongLong or VbaKind.Boolean => unchecked(value.bits * 10000),
        VbaKind.Double or VbaKind.Single or VbaKind.Date => VbaConvert.Currency(value.Number),
        VbaKind.Decimal => VbaConvert.Currency(value.DecimalValue),
        VbaKind.Empty => 0,
        VbaKind.String => VbaConvert.Currency(ParseDecimal(value.Characters)),
        VbaKind.Object => ToCurrency(Plain(value)),
        VbaKind.Null => throw VbaErrors.Raise(VbaErrors.InvalidNull),
        _ => throw VbaErrors.Mismatch(),
    };

    public decimal ToDecimal(in VbaValue value) => value.kind switch
    {
        VbaKind.Decimal => value.DecimalValue,
        VbaKind.Long or VbaKind.Integer or VbaKind.Byte or VbaKind.LongLong or VbaKind.Boolean => value.bits,
        VbaKind.Currency => VbaConvert.FromCurrency(value.bits),
        VbaKind.Double or VbaKind.Date => VbaConvert.Decimal(value.Number),
        VbaKind.Single => VbaConvert.Decimal(value.Number, single: true),
        VbaKind.Empty => 0,
        VbaKind.String => ParseDecimal(value.Characters),
        VbaKind.Object => ToDecimal(Plain(value)),
        VbaKind.Null => throw VbaErrors.Raise(VbaErrors.InvalidNull),
        _ => throw VbaErrors.Mismatch(),
    };

    /// <summary>The first and the last day a date can be: January 1, 100, and December 31, 9999.</summary>
    public const double FirstDay = -657434, LastDay = 2958465;

    /// <summary>A date as its number of days: a number beyond the dates there are does not become one (a type mismatch).</summary>
    public double ToDate(in VbaValue value)
    {
        if (value.kind == VbaKind.Date)
            return value.Number;
        if (value.kind == VbaKind.String)
            return VbaDates.TryParse(value.Characters, this, out var date) ? date : throw (double.IsInfinity(date) ? VbaErrors.Overflowed() : VbaErrors.Mismatch());
        var number = ToDouble(value);
        return number > FirstDay - 1 && number < LastDay + 1 ? number : throw VbaErrors.Mismatch();
    }

    // ---- To texts

    /// <summary>A value as CStr and "&amp;" write it.</summary>
    public string ToText(in VbaValue value) => value.kind switch
    {
        VbaKind.String => value.Characters,
        VbaKind.Integer or VbaKind.Long or VbaKind.Byte or VbaKind.LongLong => VbaConvert.Text(value.bits),
        VbaKind.Double => VbaConvert.Text(value.Number, 15, point),
        VbaKind.Single => VbaConvert.Text(value.Number, 7, point),
        VbaKind.Boolean => value.bits != 0 ? trueText : falseText,
        VbaKind.Date => VbaDates.Text(value.Number, this),
        VbaKind.Currency => VbaConvert.Text(VbaConvert.FromCurrency(value.bits), point),
        VbaKind.Decimal => VbaConvert.Text(value.DecimalValue, point),
        VbaKind.Empty => "",
        VbaKind.Object => ToText(Plain(value)),
        VbaKind.Null => throw VbaErrors.Raise(VbaErrors.InvalidNull),
        VbaKind.Array when ((VbaArray)value.o!).AsBytes is { } bytes => OddText.Of(OddText.From(bytes)),
        _ => throw VbaErrors.Mismatch(),
    };

    /// <summary>A text with its odd byte, where it has one: what an array of bytes becomes may.</summary>
    public object? ToRawText(in VbaValue value) => value.kind switch
    {
        VbaKind.String => value.o,
        VbaKind.Array when ((VbaArray)value.o!).AsBytes is { } bytes => OddText.From(bytes),
        _ => ToText(value),
    };

    public string Text(bool value) => value ? trueText : falseText;

    /// <summary>What CStr says of an error value: "Error 2007".</summary>
    public string ErrorText(int number) => (IsGerman ? "Fehler " : "Error ") + VbaConvert.Text(number);

    // ---- To any type

    /// <summary>A value as one of another type, as an assignment to a variable of the type makes it.</summary>
    public VbaValue Convert(in VbaValue value, VbaKind kind)
    {
        if (value.kind == kind)
            return value;
        return kind switch
        {
            VbaKind.Variant => value,
            VbaKind.Long => VbaValue.Long(ToLong(value)),
            VbaKind.Double => VbaValue.Double(ToDouble(value)),
            VbaKind.String => VbaValue.RawText(ToRawText(value)),
            VbaKind.Boolean => VbaValue.Boolean(ToBoolean(value)),
            VbaKind.Integer => VbaValue.Integer(ToInteger(value)),
            VbaKind.Byte => VbaValue.Byte(ToByte(value)),
            VbaKind.LongLong => VbaValue.LongLong(ToLongLong(value)),
            VbaKind.Single => VbaValue.Single(ToSingle(value)),
            VbaKind.Currency => VbaValue.Currency(ToCurrency(value)),
            VbaKind.Decimal => VbaValue.Decimal(ToDecimal(value)),
            VbaKind.Date => VbaValue.Date(ToDate(value)),
            VbaKind.Object => throw VbaErrors.Raise(value.kind == VbaKind.Empty ? VbaErrors.ObjectRequired : VbaErrors.ObjectRequired),
            _ => throw VbaErrors.Mismatch(),
        };
    }

    // ---- Reading texts as numbers

    /// <summary>True and False in English and in the region's language; a number is True where it is not 0.</summary>
    bool ParseBoolean(string text) => TryParseBoolean(text, out var value) ? value : ParseDouble(text) != 0;

    /// <summary>Whether a text reads as a Boolean: "True" and "False", the words of the region, and numbers.</summary>
    public bool TryParseBoolean(string text, out bool value)
    {
        value = text.Equals("True", StringComparison.OrdinalIgnoreCase) || text.Equals(trueText, StringComparison.OrdinalIgnoreCase);
        if (value || text.Equals("False", StringComparison.OrdinalIgnoreCase) || text.Equals(falseText, StringComparison.OrdinalIgnoreCase))
            return true;
        if (!TryParseDouble(text, out var number) || !double.IsFinite(number))
            return false;
        value = number != 0;
        return true;
    }

    public double ParseDouble(string text)
    {
        if (!TryParseDouble(text, out var number))
            throw VbaErrors.Mismatch();
        return double.IsFinite(number) ? number : throw VbaErrors.Overflowed();
    }

    /// <summary>Whether a text reads as a number: what is too large reads as infinite.</summary>
    public bool TryParseDouble(string text, out double number)
    {
        number = 0;
        if (ParseWhole(text, out var radix, out _))
        {
            number = radix;
            return true;
        }
        Span<char> plain = text.Length <= 120 ? stackalloc char[text.Length + 8] : new char[text.Length + 8];
        if (!Simplify(text, plain, out var length))
            return false;
        return double.TryParse(plain[..length], NumberStyles.Float, CultureInfo.InvariantCulture, out number);
    }

    decimal ParseDecimal(string text)
    {
        if (ParseWhole(text, out var radix, out _))
            return radix;
        if (TryParseDecimal(text, out var number))
            return number;
        throw TryParseDouble(text, out _) ? VbaErrors.Overflowed() : VbaErrors.Mismatch();
    }

    bool TryParseDecimal(string text, out decimal number)
    {
        number = 0;
        Span<char> plain = text.Length <= 120 ? stackalloc char[text.Length + 8] : new char[text.Length + 8];
        if (!Simplify(text, plain, out var length))
            return false;
        if (decimal.TryParse(plain[..length], NumberStyles.Float, CultureInfo.InvariantCulture, out number))
            return true;
        // A number too small for a Decimal is 0 ("1E-400").
        return double.TryParse(plain[..length], NumberStyles.Float, CultureInfo.InvariantCulture, out var approximate) && Math.Abs(approximate) < 1e-20;
    }

    /// <summary>A blank, a tab, the ends of lines, and the blanks of other widths.</summary>
    static bool IsBlank(char c) => char.IsWhiteSpace(c);

    /// <summary>
    /// A text in hexadecimal or octal digits: "&amp;HFF", "&amp;O17", "&amp;17". Up to eight digits make 32 bits with a sign ("&amp;HFFFFFFFF" is -1),
    /// more make 64.
    /// </summary>
    static bool ParseWhole(string text, out long number, out int digits)
    {
        (number, digits) = (0, 0);
        var span = text.AsSpan();
        while (span.Length > 0 && IsBlank(span[0]))
            span = span[1..];
        while (span.Length > 0 && IsBlank(span[^1]))
            span = span[..^1];
        if (span.Length < 2 || span[0] != '&')
            return false;
        var bits = 3;
        if (span[1] is 'H' or 'h')
            bits = 4;
        span = span[(span[1] is 'H' or 'h' or 'O' or 'o' ? 2 : 1)..];
        if (span.Length == 0)
            return false;
        ulong value = 0;
        foreach (var c in span)
        {
            var digit = char.IsAsciiDigit(c) ? c - '0' : bits == 4 && char.IsAsciiHexDigit(c) ? (c | 0x20) - 'a' + 10 : 16;
            if (digit >= 1 << bits)
                return false;
            if (value >> (64 - bits) != 0)
                throw VbaErrors.Overflowed();
            value = value << bits | (uint)digit;
        }
        digits = value <= uint.MaxValue ? 8 : 16;
        number = value <= uint.MaxValue ? (int)value : (long)value;
        return true;
    }

    /// <summary>
    /// Writes a number as the user writes it in the notation of the machine: digits with the region's point, the signs that group
    /// digits left out wherever they stand behind the first ("1.2.3" is 123 in German), a sign and the currency's sign, each before or behind;
    /// parentheses for a negative number, an exponent with E or D right behind the digits. A character 0 ends the text.
    /// </summary>
    bool Simplify(ReadOnlySpan<char> text, Span<char> plain, out int length)
    {
        length = 1;
        if (text.IndexOf('\0') is >= 0 and var zero)
            text = text[..zero];
        var (at, end) = (0, text.Length);
        while (end > 0 && IsBlank(text[end - 1]))
            end--;
        text = text[..end];
        var (signed, negative, money, open) = (false, false, false, false);
        var currency = culture.CurrencySymbol.AsSpan();
        while (at < end)
        {
            var c = text[at];
            if (IsBlank(c))
                at++;
            else if (c is '+' or '-' && !signed && !open)
            {
                (signed, negative) = (true, c == '-');
                at++;
            }
            else if (c == '(' && !signed && !open)
            {
                (open, negative, signed) = (true, true, true);
                at++;
            }
            else if (!money && text[at..].StartsWith(currency, StringComparison.Ordinal))
            {
                money = true;
                at += currency.Length;
            }
            else
                break;
        }
        var (digits, pointed, isZero) = (0, false, true);
        for (; at < end; at++)
        {
            var c = text[at];
            if (char.IsAsciiDigit(c))
            {
                plain[length++] = c;
                digits++;
                isZero &= c == '0';
            }
            else if (c == point && !pointed)
            {
                pointed = true;
                plain[length++] = '.';
            }
            else if (c != group || digits == 0 && !pointed)
                break;
        }
        if (digits == 0)
            return false;
        if (at < end && text[at] is 'e' or 'E' or 'd' or 'D')
        {
            at++;
            var (less, from, power) = (at < end && text[at] == '-', at, 0L);
            if (at < end && text[at] is '+' or '-')
                from = ++at;
            // "1e400" is too large, "1e99999999999", whose exponent no Long holds, no number at all.
            for (; at < end && char.IsAsciiDigit(text[at]); at++)
            {
                power = power * 10 + text[at] - '0';
                if (power > int.MaxValue)
                    return false;
            }
            if (at == from)
                return false;
            // An exponent beyond a Double's is too large even for 0. (Of "0e300" Excel makes a number that has nothing to do with it; here it is 0.)
            if (isZero && power > 308 && !less)
                (plain[1], power) = ('1', 9999);
            plain[length++] = 'E';
            if (less)
                plain[length++] = '-';
            Math.Min(power, 9999).TryFormat(plain[length..], out var written, default, CultureInfo.InvariantCulture);
            length += written;
        }
        while (at < end)
        {
            var c = text[at];
            if (IsBlank(c))
                at++;
            else if (c is '+' or '-' && !signed)
            {
                (signed, negative) = (true, c == '-');
                at++;
            }
            else if (c == ')' && open)
            {
                open = false;
                at++;
            }
            else if (text[at..].StartsWith(currency, StringComparison.Ordinal))
                at += currency.Length;
            else
                return false;
        }
        plain[0] = negative ? '-' : '+';
        return !open;
    }
}
