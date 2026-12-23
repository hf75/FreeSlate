using System.Globalization;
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
