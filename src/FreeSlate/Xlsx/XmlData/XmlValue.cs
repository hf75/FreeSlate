using System.Globalization;
using System.Numerics;
using System.Xml;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.XmlData;

/// <summary>
/// What becomes of a text of an XML document in a cell, by the type its schema gives it (measured against Excel 16,
/// tests/corpus/xlsx/questions/make/33-xml): numbers, days and times are values, where the text is one of its type; any
/// other text stays the text it is, whatever the type.
/// </summary>
static class XmlValue
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    /// <summary>The number format a cell gets with the type; null for the general one.</summary>
    public static string? Format(string? type) => type switch
    {
        "date" => "m/d/yyyy",
        "dateTime" => "m/d/yyyy h:mm",
        "time" => "h:mm:ss",
        "gYear" or "gDay" or "gMonth" => "0",
        "gYearMonth" => "mmm-yy",
        "gMonthDay" => "d-mmm",
        "boolean" or "ID" => null,
        _ when IsNumber(type) => null,
        _ => "@",
    };

    static bool IsNumber(string? type) => type is "decimal" or "float" or "double" || IsWhole(type);

    static bool IsWhole(string? type) => type is "byte" or "int" or "integer" or "long" or "negativeInteger" or "nonNegativeInteger" or "nonPositiveInteger" or "positiveInteger"
        or "short" or "unsignedByte" or "unsignedInt" or "unsignedLong" or "unsignedShort";

    /// <summary>The value of a text of a type, and whether the text is one of the type.</summary>
    public static (CellValue Value, bool Fits) Of(string? type, string text, bool date1904)
    {
        text = text.Trim();
        if (text.Length == 0)
            return (CellValue.Empty, Format(type) == "@");
        var asText = CellValue.From(text.Length <= 32767 ? text : text[..32767]);
        switch (type)
        {
            case "boolean":
                return text is "true" or "false" ? (text == "true", true) : text is "0" or "1" ? (CellValue.From(text == "1" ? 1.0 : 0), true) : (asText, false);
            case "date":
                return Day(text, out var day, out var zoned) ? zoned ? (asText, true) : (Serial(day.ToDateTime(TimeOnly.MinValue), date1904) ?? asText, true) : (asText, false);
            case "time":
                return Clock(text, out var fraction, out var plain) ? (plain ? CellValue.From(fraction) : asText, true) : (asText, false);
            // Days and months without a year are those of 1900 (measured: --04-15 is 106, the 15 April 1900); a month needs its two hyphens at the end.
            case "gDay":
                return text.Length == 5 && text.StartsWith("---", StringComparison.Ordinal) && int.TryParse(text.AsSpan(3), NumberStyles.None, Invariant, out var ofMonth) && ofMonth is >= 1 and <= 31
                    ? (CellValue.From((double)ofMonth), true) : (asText, false);
            case "gMonth":
                return text.Length == 6 && text.StartsWith("--", StringComparison.Ordinal) && text.EndsWith("--", StringComparison.Ordinal) && int.TryParse(text.AsSpan(2, 2), NumberStyles.None, Invariant, out var ofYear) && ofYear is >= 1 and <= 12
                    ? (CellValue.From((double)ofYear), true) : (asText, text.Length == 4 && text.StartsWith("--", StringComparison.Ordinal) && Digits(text.AsSpan(2)));
            case "gMonthDay":
                {
                    if (text.Length != 7 || !text.StartsWith("--", StringComparison.Ordinal) || !DateOnly.TryParseExact("2000" + text[1..], "yyyy-MM-dd", Invariant, DateTimeStyles.None, out var inYear))
                        return (asText, false);
                    var serial = date1904 ? new DateOnly(1904, inYear.Month, inYear.Day).DayNumber - new DateOnly(1904, 1, 1).DayNumber
                        // The 29 February 1900 is day 60 to Excel.
                        : inYear.DayNumber - new DateOnly(2000, 1, 1).DayNumber + 1;
                    return (CellValue.From((double)serial), true);
                }
            case "gYearMonth":
                return text.Length == 7 && Day(text + "-01", out var first, out var apart) && !apart ? (Serial(first.ToDateTime(TimeOnly.MinValue), date1904) ?? asText, true) : (asText, false);
            case "dateTime":
                {
                    var at = text.IndexOf('T');
                    if (at < 0 || !Day(text[..at], out var date, out var offset) || offset)
                        return (asText, false);
                    var (time, simple) = (1.0, true);
                    if (text[(at + 1)..] != "24:00:00" && !Clock(text[(at + 1)..], out time, out simple))
                        return (asText, false);
                    return (simple && Serial(date.ToDateTime(TimeOnly.MinValue), date1904) is { } serial ? CellValue.From(serial.Number + time) : asText, true);
                }
            case "gYear":
                return text.Length is >= 4 and <= 9 && int.TryParse(text, NumberStyles.None, Invariant, out var year) ? (CellValue.From((double)year), true) : (asText, false);
        }
        if (IsNumber(type))
        {
            if (Number(text, out var number))
                return (CellValue.From(number), !IsWhole(type) || Whole(text));
            return (asText, type is "double" or "float" && text is "INF" or "-INF" or "NaN");
        }
        return (asText, true);
    }

    // ---------------------------------------------------------------- what is of a type

    /// <summary>
    /// Whether a text is one of a type of the schema language. That of numbers, days and times is told by reading it (<see cref="Of"/>); the others are names,
    /// lists of them, bytes and spans of time.
    /// </summary>
    public static bool Fits(string type, string text)
    {
        var value = text.Trim();
        var parts = value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        switch (type)
        {
            case "string" or "normalizedString" or "token" or "anyURI" or "anyType" or "anySimpleType":
                return true;
            case "language":
                return value.Split('-') is { } words && words[0].All(char.IsAsciiLetter) && words.All(w => w.Length is >= 1 and <= 8 && w.All(char.IsAsciiLetterOrDigit));
            case "Name":
                return IsName(value, true);
            case "NCName" or "ID" or "IDREF" or "ENTITY":
                return IsName(value, false);
            case "IDREFS" or "ENTITIES":
                return parts.Length > 0 && parts.All(p => IsName(p, false));
            case "NMTOKEN":
                return parts.Length == 1 && IsToken(value);
            case "NMTOKENS":
                return parts.Length > 0 && parts.All(IsToken);
            // A prefix would have to be one the document declares: none is there for values (measured).
            case "QName" or "NOTATION":
                return IsName(value, false);
            case "float":
                return Of(type, text, false).Fits && (!double.TryParse(value, NumberStyles.Float, Invariant, out var single) || float.IsFinite((float)single));
            case "hexBinary":
                return value.Length % 2 == 0 && value.All(char.IsAsciiHexDigit);
            case "base64Binary":
                return string.Concat(parts) is var bytes && bytes.Length % 4 == 0 && Convert.TryFromBase64String(bytes, new byte[bytes.Length / 4 * 3], out _);
            case "duration":
                return IsSpan(value);
        }
        if (!Of(type, text, false).Fits || type == "decimal" && value.Contains('E', StringComparison.OrdinalIgnoreCase))
            return false;
        return Bounds(type) is not { } bounds || BigInteger.TryParse(value, NumberStyles.AllowLeadingSign, Invariant, out var whole) && whole >= bounds.Least && whole <= bounds.Most;
    }

    static (BigInteger Least, BigInteger Most)? Bounds(string type) => type switch
    {
        "byte" => (sbyte.MinValue, sbyte.MaxValue),
        "short" => (short.MinValue, short.MaxValue),
        "int" => (int.MinValue, int.MaxValue),
        "long" => (long.MinValue, long.MaxValue),
        "unsignedByte" => (0, byte.MaxValue),
        "unsignedShort" => (0, ushort.MaxValue),
        "unsignedInt" => (0, uint.MaxValue),
        "unsignedLong" => (0, ulong.MaxValue),
        "nonNegativeInteger" => (0, Endless),
        "positiveInteger" => (1, Endless),
        "nonPositiveInteger" => (-Endless, 0),
        "negativeInteger" => (-Endless, -1),
        _ => null,
    };

    /// <summary>More than any number of a cell.</summary>
    static readonly BigInteger Endless = BigInteger.Pow(10, 400);

    static bool IsName(string text, bool withColons) => text.Length > 0 && (XmlConvert.IsStartNCNameChar(text[0]) || withColons && text[0] == ':')
        && text.All(c => XmlConvert.IsNCNameChar(c) || withColons && c == ':');

    static bool IsToken(string text) => text.All(c => XmlConvert.IsNCNameChar(c) || c == ':');

    /// <summary>Whether a text is a span of time: P1Y2M3DT4H5M6.7S, with what is none left out, but never all of it, nor all behind the T.</summary>
    static bool IsSpan(string text)
    {
        var at = text.StartsWith('-') ? 1 : 0;
        if (at >= text.Length || text[at++] != 'P' || at == text.Length)
            return false;
        var (units, next) = ("YMD", 0);
        while (at < text.Length)
        {
            if (text[at] == 'T' && units == "YMD")
            {
                (units, next) = ("HMS", 0);
                if (++at == text.Length)
                    return false;
                continue;
            }
            var from = at;
            while (at < text.Length && char.IsAsciiDigit(text[at]))
                at++;
            var hasDigits = at > from;
            if (hasDigits && at < text.Length && text[at] == '.')
            {
                var point = at++;
                while (at < text.Length && char.IsAsciiDigit(text[at]))
                    at++;
                hasDigits = at > point + 1 && at < text.Length && text[at] == 'S';
            }
            if (!hasDigits || at == text.Length || units.IndexOf(text[at], next) is not (>= 0 and var unit))
                return false;
            next = unit + 1;
            at++;
        }
        return true;
    }

    // ---------------------------------------------------------------- the way back

    /// <summary>
    /// What a cell's value is in a document, by the type of its element (measured): numbers without the look the cell gives them, days and times as the
    /// schema language writes them. Null for an empty cell; an error has no letters.
    /// </summary>
    public static string? Text(string type, in CellValue value, bool date1904) => value.Kind switch
    {
        ValueKind.Empty => null,
        ValueKind.Error => "",
        ValueKind.Logical => value.Logical ? "true" : "false",
        ValueKind.Number => Text(type, value.Number, date1904),
        _ => value.Text,
    };

    static string Text(string type, double number, bool date1904)
    {
        var whole = number == Math.Truncate(number);
        switch (type)
        {
            case "gYear":
                return whole && Math.Abs(number) is >= 1 and <= 9999 ? ((int)number).ToString("0000;-0000", Invariant) : Exact(number);
            case "gMonth":
                return whole && number is >= 1 and <= 12 ? ((int)number).ToString("--00--", Invariant) : Exact(number);
            case "gDay":
                return whole && number is >= 1 and <= 31 ? ((int)number).ToString("---00", Invariant) : Exact(number);
            case "date" or "time" or "dateTime" or "gYearMonth" or "gMonthDay" when Moment(number, date1904) is { } at:
                var (year, month, day, time) = at;
                var clock = string.Create(Invariant, $"{time / 3600000:00}:{time / 60000 % 60:00}:{time / 1000 % 60:00}.{time % 1000:000}");
                return type switch
                {
                    "date" => string.Create(Invariant, $"{year:0000}-{month:00}-{day:00}"),
                    "time" => clock,
                    "dateTime" => string.Create(Invariant, $"{year:0000}-{month:00}-{day:00}T{clock}"),
                    "gYearMonth" => string.Create(Invariant, $"{year:0000}-{month:00}"),
                    _ => string.Create(Invariant, $"--{month:00}-{day:00}"),
                };
        }
        return type == "decimal" || IsWhole(type) ? Digits(number, 14, int.MaxValue) : Culture.EnUS.General(number, 21);
    }

    /// <summary>The first day Excel writes as one: the last of 1499, in the calendar of that time.</summary>
    const int FirstDay = -146087;

    /// <summary>The day and the thousandths of a second of a number; null for one that is no day. Before 15 October 1582 days are those of the old calendar.</summary>
    static (int Year, int Month, int Day, int Time)? Moment(double number, bool date1904)
    {
        var last = DateSerial.LastDay - (date1904 ? DateSerial.Shift1904 : 0);
        if (!(number >= FirstDay && number < last + 1))
            return null;
        var day = (int)Math.Floor(number);
        var time = (int)Math.Round((number - day) * 86400000, MidpointRounding.AwayFromZero);
        if (time == 86400000)
            (day, time) = day == last ? (day, 86399999) : (day + 1, 0);
        if (!date1904 && day == 60)
            return (1900, 2, 29, time);
        var date = (date1904 ? new DateTime(1904, 1, 1) : day > 60 ? new DateTime(1899, 12, 30) : new DateTime(1899, 12, 31)).AddDays(day);
        if (date >= new DateTime(1582, 10, 15))
            return (date.Year, date.Month, date.Day, time);
        var old = new JulianCalendar();
        return (old.GetYear(date), old.GetMonth(date), old.GetDayOfMonth(date), time);
    }

    /// <summary>A number with all it holds, as years, months and days that are none are written: 0.33333333333333331, 1E-10.</summary>
    static string Exact(double number) => Digits(number, 16, 16);

    /// <summary>A number with so many digits behind the first, with an exponent from ten to the power of <paramref name="most"/> on.</summary>
    static string Digits(double number, int digits, int most)
    {
        var text = number.ToString("E" + digits.ToString(Invariant), Invariant);
        var (sign, at) = (text[0] == '-' ? "-" : "", text.IndexOf('E'));
        var exponent = int.Parse(text.AsSpan(at + 1), NumberStyles.AllowLeadingSign, Invariant);
        text = text[sign.Length..at].Replace(".", "", StringComparison.Ordinal).TrimEnd('0');
        if (text.Length == 0)
            return "0";
        if (exponent >= most || exponent < -5 && most < int.MaxValue)
            return string.Create(Invariant, $"{sign}{text[0]}{(text.Length > 1 ? "." : "")}{text[1..]}E{exponent:+0;-0}");
        return sign + (exponent < 0 ? "0." + new string('0', -exponent - 1) + text : text.Length <= exponent + 1 ? text.PadRight(exponent + 1, '0') : $"{text[..(exponent + 1)]}.{text[(exponent + 1)..]}");
    }

    /// <summary>A day as the workbook counts it; null for one before its first.</summary>
    static CellValue? Serial(DateTime day, bool date1904)
    {
        if (day < (date1904 ? new DateTime(1904, 1, 1) : new DateTime(1900, 1, 1)))
            return null;
        return CellValue.From(DateSerial.FromDateTime(day, date1904));
    }

    static bool Digits(ReadOnlySpan<char> text) => text.Length > 0 && text.IndexOfAnyExceptInRange('0', '9') < 0;

    static bool Whole(ReadOnlySpan<char> text) => Digits(text.Length > 0 && text[0] is '+' or '-' ? text[1..] : text);

    /// <summary>A number as the schema language writes one: digits with a point and an exponent, nothing else.</summary>
    static bool Number(string text, out double number)
    {
        number = 0;
        return text.AsSpan().IndexOfAnyExcept("0123456789+-.eE") < 0 && double.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, Invariant, out number) && double.IsFinite(number);
    }

    /// <summary>2026-01-31, or with a time zone behind it.</summary>
    static bool Day(string text, out DateOnly day, out bool zoned)
    {
        zoned = false;
        if (text.Length > 10 && Zone(text.AsSpan(10)))
            (zoned, text) = (true, text[..10]);
        return DateOnly.TryParseExact(text, "yyyy-MM-dd", Invariant, DateTimeStyles.None, out day);
    }

    static bool Zone(ReadOnlySpan<char> text) => text is "Z" || text.Length == 6 && text[0] is '+' or '-' && text[3] == ':' && Digits(text[1..3]) && Digits(text[4..]);

    /// <summary>10:30:00 as the part of a day it is; not plain with fractions of a second or a time zone, which cells do not hold.</summary>
    static bool Clock(string text, out double fraction, out bool plain)
    {
        (fraction, plain) = (0, true);
        var end = text.AsSpan().IndexOfAny('Z', '+', '-');
        if (end >= 0)
        {
            if (!Zone(text.AsSpan(end)))
                return false;
            (plain, text) = (false, text[..end]);
        }
        if (text.Length > 8 && text[8] == '.' && Digits(text.AsSpan(9)))
            (plain, text) = (false, text[..8]);
        if (text.Length != 8 || text[2] != ':' || text[5] != ':' || !int.TryParse(text.AsSpan(0, 2), NumberStyles.None, Invariant, out var hours) || !int.TryParse(text.AsSpan(3, 2), NumberStyles.None, Invariant, out var minutes)
            || !int.TryParse(text.AsSpan(6, 2), NumberStyles.None, Invariant, out var seconds) || hours > 23 || minutes > 59 || seconds > 59)
            return false;
        fraction = (hours * 3600 + minutes * 60 + seconds) / 86400.0;
        return true;
    }

    /// <summary>The type of a value in a document without a schema.</summary>
    public static string TypeOf(string value)
    {
        value = value.Trim();
        if (value is "true" or "false")
            return "boolean";
        if (Whole(value))
            return "integer";
        if (value.Length > 0 && char.IsAsciiDigit(value[value[0] is '+' or '-' && value.Length > 1 ? 1 : 0]) && Number(value, out _) || value is "INF" or "-INF" or "NaN")
            return "double";
        if (Day(value, out _, out _))
            return "date";
        if (Clock(value, out _, out _) && !value.Contains('.'))
            return "time";
        return value.IndexOf('T') is > 0 and var at && !value.Contains('.') && Day(value[..at], out _, out var zoned) && !zoned && Clock(value[(at + 1)..], out _, out _) ? "dateTime" : "string";
    }
}
