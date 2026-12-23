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
    /// <param name="local">The offset of the place the formula runs for, at a moment; formats that ask for a zone take it where the moment has none.</param>
    /// <exception cref="FormatException">The format is none.</exception>
    public static string Write(DateTime moment, TimeSpan? offset, string format, MCulture culture, Func<DateTime, TimeSpan>? local = null)
    {
        // A percent sign in front makes a single letter a picture.
        return format.Length == 1 ? Standard(moment, offset, format[0], culture, local) : Picture(moment, offset, format, culture, local);
    }

    /// <summary>
    /// The format a time is written by. One that shows no half of the day means the hours of the whole day where it has
    /// two letters h (measured: "hh:mm" writes 13:14, "h:mm" 1:14).
    /// </summary>
    public static string HoursOf(string format) => format.Length > 1 && !format.Contains('t') ? format.Replace("hh", "HH", StringComparison.Ordinal) : format;

    /// <summary>The same for a time that is read, where every h is meant, letters in quotes too (measured: "HH'h'mm" does not read 10h12).</summary>
    public static string HoursRead(string format) => format.Length > 1 && !format.Contains('t') ? format.Replace('h', 'H') : format;

    static string Standard(DateTime moment, TimeSpan? offset, char letter, MCulture culture, Func<DateTime, TimeSpan>? local)
    {
        var dates = culture.Dates;
        switch (letter)
        {
            case 'd':
                return Picture(moment, offset, dates.ShortDatePattern, culture, local);
            case 'D':
                return Picture(moment, offset, dates.LongDatePattern, culture, local);
            case 't':
                return Picture(moment, offset, dates.ShortTimePattern, culture, local);
            case 'T':
                return Picture(moment, offset, dates.LongTimePattern, culture, local);
            case 'f':
                return Picture(moment, offset, dates.LongDatePattern + " " + dates.ShortTimePattern, culture, local);
            case 'F':
                return Picture(moment, offset, dates.FullDateTimePattern, culture, local);
            case 'g':
                return Picture(moment, offset, dates.ShortDatePattern + " " + dates.ShortTimePattern, culture, local);
            case 'G':
                return Picture(moment, offset, dates.ShortDatePattern + " " + dates.LongTimePattern, culture, local);
            case 'M' or 'm':
                return Picture(moment, offset, dates.MonthDayPattern, culture, local);
            case 'Y' or 'y':
                return Picture(moment, offset, dates.YearMonthPattern, culture, local);
            case 'O' or 'o':
                return Picture(moment, offset, "yyyy-MM-ddTHH:mm:ss.fffffffK", MCulture.Invariant);
            case 'R' or 'r':
                return Picture(offset is { } from ? moment - from : moment, offset, "ddd, dd MMM yyyy HH':'mm':'ss 'GMT'", MCulture.Invariant);
            case 's':
                return Picture(moment, offset, "yyyy-MM-ddTHH:mm:ss", MCulture.Invariant);
            case 'u':
                return Picture(offset is { } zone ? moment - zone : moment, offset, "yyyy-MM-dd HH:mm:ss'Z'", MCulture.Invariant);
            case 'U' when offset == null && local != null:
                return Picture(moment - local(moment), offset, dates.FullDateTimePattern, culture, local);
            default:
                throw new FormatException($"\"{letter}\" is no format of dates and times.");
        }
    }

    static string Picture(DateTime moment, TimeSpan? offset, string picture, MCulture culture, Func<DateTime, TimeSpan>? local = null)
    {
        var text = new StringBuilder();
        var dates = culture.Dates;
        var (year, month, day) = culture.HasOtherYears && picture.AsSpan().IndexOfAny("dMy") >= 0 ? culture.Parts(moment) : (moment.Year, moment.Month, moment.Day);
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
                        1 or 2 => Number(day, count),
                        3 => dates.AbbreviatedDayNames[(int)moment.DayOfWeek],
                        _ => dates.DayNames[(int)moment.DayOfWeek],
                    });
                    break;
                case 'M':
                    text.Append(count switch
                    {
                        1 or 2 => Number(month, count),
                        3 => (HasDay(picture, i, count) ? dates.AbbreviatedMonthGenitiveNames : dates.AbbreviatedMonthNames)[month - 1],
                        _ => (HasDay(picture, i, count) ? dates.MonthGenitiveNames : dates.MonthNames)[month - 1],
                    });
                    break;
                case 'y':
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
                    text.Append(Zone(offset ?? local?.Invoke(moment) ?? throw new FormatException("There is no zone to write."), count));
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

    /// <summary>
    /// Whether a picture has the number of the day beside a month: then some languages write the month otherwise (2 stycznia).
    /// The nearest d counts, the one before the month first, and it does so in quotes too: Catalan's "MMMM 'de' yyyy"
    /// gives "d’abril de 2003" (measured), where a month alone is "abril".
    /// </summary>
    static bool HasDay(string picture, int at, int length)
    {
        if (at > 0 && picture.LastIndexOf('d', at - 1) is var before && before >= 0 && (before < 2 || picture[before - 1] != 'd' || picture[before - 2] != 'd'))
            return true;
        var behind = picture.IndexOf('d', at + length);
        return behind >= 0 && (behind + 2 >= picture.Length || picture[behind + 1] != 'd' || picture[behind + 2] != 'd');
    }
}
