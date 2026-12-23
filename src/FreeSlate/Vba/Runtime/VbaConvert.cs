using System.Globalization;

namespace FreeSlate.Vba;

/// <summary>How numbers become numbers of another type, in every region alike (measured: tests/corpus/xlsx/questions/vba/03, 04).</summary>
static class VbaConvert
{
    /// <summary>A whole number of 16 bits, rounded to the even neighbor: 2.5 is 2, 3.5 is 4, 32767.5 too large.</summary>
    public static short Integer(double value)
    {
        value = Math.Round(value);
        return value is >= short.MinValue and <= short.MaxValue ? (short)value : throw VbaErrors.Overflowed();
    }

    public static int Long(double value)
    {
        value = Math.Round(value);
        return value is >= int.MinValue and <= int.MaxValue ? (int)value : throw VbaErrors.Overflowed();
    }

    public static long LongLong(double value)
    {
        value = Math.Round(value);
        return value is >= -9223372036854775808.0 and < 9223372036854775808.0 ? (long)value : throw VbaErrors.Overflowed();
    }

    public static byte Byte(double value)
    {
        value = Math.Round(value);
        return value is >= 0 and <= 255 ? (byte)value : throw VbaErrors.Overflowed();
    }

    public static float Single(double value)
    {
        var single = (float)value;
        return float.IsFinite(single) ? single : throw VbaErrors.Overflowed();
    }

    public static short Integer(long value) => value is >= short.MinValue and <= short.MaxValue ? (short)value : throw VbaErrors.Overflowed();

    public static int Long(long value) => value is >= int.MinValue and <= int.MaxValue ? (int)value : throw VbaErrors.Overflowed();

    public static byte Byte(long value) => value is >= 0 and <= 255 ? (byte)value : throw VbaErrors.Overflowed();

    /// <summary>
    /// An amount in ten thousandths, rounded by the exact product: 0.12345 is a little more than its digits say in binary, so it
    /// becomes 0.1235.
    /// </summary>
    public static long Currency(double value)
    {
        var product = value * 10000;
        if (!(product is >= -9223372036854775808.0 and < 9223372036854775808.0))
            throw VbaErrors.Overflowed();
        if (Math.Abs(product) >= 1L << 52)
        {
            // A product so large has no room for its decimals: the whole amount and what is behind its point apart, both exact.
            var whole = Math.Truncate(value);
            var sum = (Int128)(long)whole * 10000 + (long)Math.Round((value - whole) * 10000);
            return sum >= long.MinValue && sum <= long.MaxValue ? (long)sum : throw VbaErrors.Overflowed();
        }
        var rounded = Math.Round(product);
        if (Math.Abs(product - Math.Truncate(product)) == 0.5)
        {
            // What the product of doubles lost decides where it stands in the middle.
            var lost = Math.FusedMultiplyAdd(value, 10000, -product);
            if (lost != 0)
                rounded = lost > 0 ? Math.Ceiling(product) : Math.Floor(product);
        }
        return (long)rounded;
    }

    public static bool TryCurrency(decimal amount, out long currency)
    {
        currency = 0;
        if (amount is > 922337203685478m or < -922337203685478m)
            return false;
        var scaled = decimal.Round(amount * 10000m, MidpointRounding.ToEven);
        if (scaled is > long.MaxValue or < long.MinValue)
            return false;
        currency = (long)scaled;
        return true;
    }

    public static long Currency(decimal amount) => TryCurrency(amount, out var currency) ? currency : throw VbaErrors.Overflowed();

    public static decimal FromCurrency(long currency) => new decimal(currency) / 10000m;

    /// <summary>A number with fifteen digits as a Decimal, one with seven where it was a Single.</summary>
    public static decimal Decimal(double value, bool single = false)
    {
        try
        {
            return single ? new decimal((float)value) : new decimal(value);
        }
        catch (OverflowException)
        {
            throw VbaErrors.Overflowed();
        }
    }

    public static long LongLong(decimal value)
    {
        value = decimal.Round(value, MidpointRounding.ToEven);
        return value is >= long.MinValue and <= long.MaxValue ? (long)value : throw VbaErrors.Overflowed();
    }

    /// <summary>
    /// A number as a text with so many significant digits (15 for a Double, 7 for a Single): written out where the number has no
    /// more digits before the point and no more decimals than that, else with an exponent of two digits at least: 0.00001,
    /// 1.23456789012346E-04, 1E+15.
    /// </summary>
    public static string Text(double value, int precision, char point)
    {
        if (!double.IsFinite(value))
            return double.IsNaN(value) ? "-1" + point + "#IND" : value > 0 ? "1" + point + "#INF" : "-1" + point + "#INF";
        Span<char> digits = stackalloc char[32], text = stackalloc char[40];
        value.TryFormat(digits, out var written, precision == 15 ? "E14" : "E6", CultureInfo.InvariantCulture);
        var at = 0;
        var source = digits[..written];
        if (source[0] == '-')
        {
            text[at++] = '-';
            source = source[1..];
        }
        var e = source.IndexOf('E');
        var exponent = int.Parse(source[(e + 1)..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        // The digits without the point, and without the zeros at their end.
        source[1] = source[0];
        var significant = source[1..e].TrimEnd('0');
        if (significant.Length == 0)
            significant = source[1..2];
        var count = significant.Length;
        if (exponent >= precision || exponent < 0 && count - 1 - exponent > precision)
        {
            text[at++] = significant[0];
            if (count > 1)
            {
                text[at++] = point;
                significant[1..].CopyTo(text[at..]);
                at += count - 1;
            }
            text[at++] = 'E';
            text[at++] = exponent < 0 ? '-' : '+';
            Math.Abs(exponent).TryFormat(text[at..], out written, "00", CultureInfo.InvariantCulture);
            at += written;
        }
        else if (exponent < 0)
        {
            text[at++] = '0';
            text[at++] = point;
            text.Slice(at, -1 - exponent).Fill('0');
            at += -1 - exponent;
            significant.CopyTo(text[at..]);
            at += count;
        }
        else
        {
            var whole = Math.Min(count, exponent + 1);
            significant[..whole].CopyTo(text[at..]);
            at += whole;
            text.Slice(at, exponent + 1 - whole).Fill('0');
            at += exponent + 1 - whole;
            if (count > whole)
            {
                text[at++] = point;
                significant[whole..].CopyTo(text[at..]);
                at += count - whole;
            }
        }
        return new string(text[..at]);
    }

    /// <summary>A Decimal or an amount as a text, without zeros at the end of its decimals.</summary>
    public static string Text(decimal value, char point)
    {
        Span<char> text = stackalloc char[40];
        value.TryFormat(text, out var written, default, CultureInfo.InvariantCulture);
        var all = text[..written];
        var dot = all.IndexOf('.');
        if (dot >= 0)
        {
            all = all.TrimEnd('0');
            if (all.Length == dot + 1)
                all = all[..dot];
            else
                all[dot] = point;
        }
        return all is "-0" ? "0" : new string(all);
    }

    public static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);
}
