using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// Writes dates and times by a format: a letter for one of the patterns of a region ("d", "D", "g") or a picture of one's
/// own ("dd.MM.yyyy HH:mm"), as the pages on date formats of .NET describe them.
/// </summary>
static class MomentWriter
{
    /// <summary>A moment by a format.</summary>
    /// <param name="moment">The date and the time as they are told where the moment is.</param>
    /// <param name="offset">How far that place lies from universal time; null for a moment without a zone.</param>
    /// <param name="format">The format.</param>
    /// <param name="culture">The region.</param>
    /// <exception cref="FormatException">The format is none.</exception>
    public static string Write(DateTime moment, TimeSpan? offset, string format, MCulture culture)
    {
        if (format.Length == 1)
            return Standard(moment, offset, format[0], culture);
        // A percent sign in front makes a single letter a picture.
        return Picture(moment, offset, format, culture);
    }

    static string Standard(DateTime moment, TimeSpan? offset, char letter, MCulture culture)
    {
        var dates = culture.Dates;
        switch (letter)
        {
            case 'd':
                return Picture(moment, offset, dates.ShortDatePattern, culture);
            case 'D':
                return Picture(moment, offset, dates.LongDatePattern, culture);
            case 't':
                return Picture(moment, offset, dates.ShortTimePattern, culture);
            case 'T':
                return Picture(moment, offset, dates.LongTimePattern, culture);
            case 'f':
                return Picture(moment, offset, dates.LongDatePattern + " " + dates.ShortTimePattern, culture);
            case 'F':
                return Picture(moment, offset, dates.FullDateTimePattern, culture);
            case 'g':
                return Picture(moment, offset, dates.ShortDatePattern + " " + dates.ShortTimePattern, culture);
            case 'G':
                return Picture(moment, offset, dates.ShortDatePattern + " " + dates.LongTimePattern, culture);
            case 'M' or 'm':
                return Picture(moment, offset, dates.MonthDayPattern, culture);
            case 'Y' or 'y':
                return Picture(moment, offset, dates.YearMonthPattern, culture);
            case 'O' or 'o':
                return Picture(moment, offset, "yyyy-MM-ddTHH:mm:ss.fffffffK", MCulture.Invariant);
            case 'R' or 'r':
                return Picture(offset is { } from ? moment - from : moment, offset, "ddd, dd MMM yyyy HH':'mm':'ss 'GMT'", MCulture.Invariant);
            case 's':
                return Picture(moment, offset, "yyyy-MM-ddTHH:mm:ss", MCulture.Invariant);
            case 'u':
                return Picture(offset is { } zone ? moment - zone : moment, offset, "yyyy-MM-dd HH:mm:ss'Z'", MCulture.Invariant);
            default:
                throw new FormatException($"\"{letter}\" is no format of dates and times.");
        }
    }

    static string Picture(DateTime moment, TimeSpan? offset, string picture, MCulture culture)
    {
        var text = new StringBuilder();
        var dates = culture.Dates;
        for (var i = 0; i < picture.Length;)
        {
            var c = picture[i];
            var count = 1;
            while (i + count < picture.Length && picture[i + count] == c && c is not ('\'' or '"' or '\\' or '%' or ':' or '/'))
                count++;
            switch (c)
            {
                case 'd':
                    text.Append(count switch
                    {
                        1 or 2 => Number(culture.Day(moment), count),
                        3 => dates.AbbreviatedDayNames[(int)moment.DayOfWeek],
                        _ => dates.DayNames[(int)moment.DayOfWeek],
                    });
                    break;
                case 'M':
                    text.Append(count switch
                    {
                        1 or 2 => Number(culture.Month(moment), count),
                        3 => (HasDay(picture) ? dates.AbbreviatedMonthGenitiveNames : dates.AbbreviatedMonthNames)[culture.Month(moment) - 1],
                        _ => (HasDay(picture) ? dates.MonthGenitiveNames : dates.MonthNames)[culture.Month(moment) - 1],
                    });
                    break;
                case 'y':
                    var year = culture.Year(moment);
                    text.Append(count <= 2 ? Number(year % 100, count) : Number(year, count));
                    break;
                case 'g':
                    text.Append(culture.Era);
                    break;
                case 'H':
                    text.Append(Number(moment.Hour, Math.Min(count, 2)));
                    break;
                case 'h':
                    text.Append(Number(moment.Hour % 12 == 0 ? 12 : moment.Hour % 12, Math.Min(count, 2)));
                    break;
                case 'm':
                    text.Append(Number(moment.Minute, Math.Min(count, 2)));
                    break;
                case 's':
                    text.Append(Number(moment.Second, Math.Min(count, 2)));
                    break;
                case 'f' or 'F':
                {
                    if (count > 7)
                        throw new FormatException("There are no more than seven digits of a second.");
                    var fraction = (moment.Ticks % TimeSpan.TicksPerSecond).ToString("0000000", CultureInfo.InvariantCulture)[..count];
                    if (c == 'F')
                    {
                        fraction = fraction.TrimEnd('0');
                        // Without digits the point before them goes too.
                        if (fraction.Length == 0 && text.Length > 0 && text[^1] == '.')
                            text.Length--;
                    }
                    text.Append(fraction);
                    break;
                }
                case 't':
                {
                    var half = moment.Hour < 12 ? dates.AMDesignator : dates.PMDesignator;
                    text.Append(count == 1 ? half.Length > 0 ? half[..1] : "" : half);
                    break;
                }
                case 'z':
                    text.Append(Zone(offset ?? culture.LocalOffset(moment), count));
                    break;
                case 'K':
                    for (var n = 0; n < count; n++)
                        text.Append(offset is { } zone ? Zone(zone, 3) : "");
                    break;
                case ':':
                    text.Append(dates.TimeSeparator);
                    break;
                case '/':
                    text.Append(dates.DateSeparator);
                    break;
                case '\'' or '"':
                {
                    var end = i + 1;
                    while (end < picture.Length && picture[end] != c)
                    {
                        if (picture[end] == '\\' && end + 1 < picture.Length)
                            end++;
                        text.Append(picture[end++]);
                    }
                    if (end >= picture.Length)
                        throw new FormatException("A quote of the format does not end.");
                    count = end + 1 - i;
                    break;
                }
                case '\\':
                    if (i + 1 >= picture.Length)
                        throw new FormatException("The format ends with a backslash.");
                    text.Append(picture[i + 1]);
                    count = 2;
                    break;
                case '%':
                    if (i + 1 >= picture.Length || picture[i + 1] == '%')
                        throw new FormatException("A percent sign stands before a letter.");
                    break;
                default:
                    text.Append(c, count);
                    break;
            }
            i += count;
        }
        return text.ToString();
    }

    static string Number(int number, int digits) => number.ToString(CultureInfo.InvariantCulture).PadLeft(digits, '0');

    static string Zone(TimeSpan offset, int count)
    {
        var sign = offset < TimeSpan.Zero ? "-" : "+";
        offset = offset.Duration();
        return count switch
        {
            1 => sign + Number(offset.Hours, 1),
            2 => sign + Number(offset.Hours, 2),
            _ => sign + Number(offset.Hours, 2) + ":" + Number(offset.Minutes, 2),
        };
    }

    /// <summary>Whether a picture shows the number of the day: then some languages write the month otherwise (1 stycznia).</summary>
    static bool HasDay(string picture)
    {
        for (var i = 0; i < picture.Length; i++)
        {
            switch (picture[i])
            {
                case '\\':
                    i++;
                    break;
                case '\'' or '"':
                    i = picture.IndexOf(picture[i], i + 1);
                    if (i < 0)
                        return false;
                    break;
                case 'd':
                    var count = 1;
                    while (i + count < picture.Length && picture[i + count] == 'd')
                        count++;
                    if (count <= 2)
                        return true;
                    i += count - 1;
                    break;
            }
        }
        return false;
    }
}
