using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>
/// Dates where a region counts its years otherwise than from Christ's birth (ar-SA, fa-IR, th-TH). .NET's reader has the
/// calendar only where the system knows the region, and without it refuses days the Gregorian month of the same number
/// lacks (31 Ordibehesht); so what a format asks for is taken from the text here.
/// </summary>
static partial class MomentReader
{
    /// <summary>
    /// A text by a picture ("dd/MM/yyyy HH:mm"); null where it does not fit. What the picture does not ask for is the first
    /// month and day, and the year it is now.
    /// </summary>
    /// <param name="engine">Whose host tells what year it is, where that is asked for.</param>
    /// <param name="text">The text.</param>
    /// <param name="picture">The picture.</param>
    /// <param name="culture">The region, whose calendar and names count.</param>
    /// <param name="loose">Whether every separator of dates stands for any other.</param>
    static Told? ByPicture(MashupEngine engine, string text, string picture, MCulture culture, bool loose = false)
    {
        var dates = culture.Dates;
        int? year = null, month = null, day = null, weekday = null, hour = null, half = null;
        var (at, minute, second, ticks, short12) = (0, 0, 0, 0L, false);
        (TimeSpan Offset, bool IsUniversal)? zone = null;
        for (var i = 0; i < picture.Length;)
        {
            var c = picture[i];
            var count = 1;
            while (i + count < picture.Length && picture[i + count] == c && char.IsAsciiLetter(c))
                count++;
            var fits = true;
            switch (c)
            {
                case 'd' when count <= 2:
                    fits = Digits(count, 2, out day);
                    break;
                case 'd':
                    fits = Named(count == 3 ? dates.AbbreviatedDayNames : dates.DayNames, out weekday);
                    break;
                case 'M' when count <= 2:
                    fits = Digits(count, 2, out month);
                    break;
                case 'M':
                    fits = Named(count == 3 ? [.. dates.AbbreviatedMonthNames, .. dates.AbbreviatedMonthGenitiveNames] : [.. dates.MonthNames, .. dates.MonthGenitiveNames], out month);
                    month = month % dates.MonthNames.Length + 1;
                    break;
                case 'y':
                    fits = Digits(count, Math.Max(count, 2), out year);
                    if (fits && count <= 2)
                        year = culture.FullYear(year!.Value);
                    break;
                case 'H' or 'h':
                    fits = Digits(Math.Min(count, 2), 2, out hour) && (c == 'H' || hour is >= 1 and <= 12);
                    short12 = c == 'h';
                    break;
                case 'm':
                    fits = Digits(Math.Min(count, 2), 2, out var m);
                    minute = m ?? 0;
                    break;
                case 's':
                    fits = Digits(Math.Min(count, 2), 2, out var s);
                    second = s ?? 0;
                    break;
                case 'f' or 'F':
                {
                    var start = at;
                    fits = Digits(c == 'f' ? count : 0, Math.Min(count, 7), out var fraction);
                    ticks = fraction ?? 0;
                    for (var n = at - start; n < 7; n++)
                        ticks *= 10;
                    break;
                }
                case 't':
                    fits = Named(count == 1 ? [First(dates.AMDesignator), First(dates.PMDesignator)] : [dates.AMDesignator, dates.PMDesignator], out half);
                    break;
                case 'K' or 'z':
                    fits = Zone(c == 'K');
                    break;
                case '/' when loose:
                    fits = at < text.Length && text[at++] is '/' or '-' or '.' or ' ';
                    break;
                case '/' or ':':
                    fits = Literal(c == '/' ? dates.DateSeparator : dates.TimeSeparator);
                    break;
                case '\'' or '"':
                {
                    var end = picture.IndexOf(c, i + 1);
                    if (end < 0)
                        return null;
                    fits = Literal(picture[(i + 1)..end]);
                    count = end + 1 - i;
                    break;
                }
                case '\\' when i + 1 < picture.Length:
                    fits = Literal(picture[(i + 1)..(i + 2)]);
                    count = 2;
                    break;
                case '%':
                    break;
                default:
                    fits = Literal(new string(c, count));
                    break;
            }
            if (!fits)
                return null;
            i += count;
        }
        if (at < text.Length || hour > 23 || minute > 59 || second > 59)
            return null;
        var hasDate = (year ?? month ?? day) != null;
        if ((hasDate ? culture.Moment(year ?? culture.Parts(Today(engine)).Year, month ?? 1, day ?? 1) : default(DateTime)) is not { } moment || hasDate && weekday != null && (int)moment.DayOfWeek != weekday)
            return null;
        var hours = (hour ?? 0) is var told && short12 && half != null ? told % 12 + 12 * half.Value : told;
        return new Told(moment + new TimeSpan(hours, minute, second) + new TimeSpan(ticks), hasDate, true, zone?.Offset, zone?.IsUniversal == true);

        static string First(string designator) => designator.Length == 0 ? "" : designator[..1];

        bool Digits(int least, int most, out int? number)
        {
            var start = at;
            var value = 0;
            while (at < text.Length && at - start < most && char.IsAsciiDigit(text[at]))
                value = value * 10 + text[at++] - '0';
            number = at == start ? null : value;
            return at - start >= least;
        }

        // The longest name that stands there: one may begin like another.
        bool Named(string[] names, out int? place)
        {
            (place, var longest) = (null, 0);
            for (var n = 0; n < names.Length; n++)
            {
                if (names[n].Length > longest && string.Compare(text, at, names[n], 0, names[n].Length, StringComparison.OrdinalIgnoreCase) == 0)
                    (place, longest) = (n, names[n].Length);
            }
            at += longest;
            return place != null;
        }

        bool Literal(string piece)
        {
            if (string.CompareOrdinal(text, at, piece, 0, piece.Length) != 0)
                return false;
            at += piece.Length;
            return true;
        }

        bool Zone(bool free)
        {
            if (free && at < text.Length && text[at] == 'Z')
            {
                at++;
                zone = (TimeSpan.Zero, true);
                return true;
            }
            if (at == text.Length || text[at] is not ('+' or '-'))
                return free;
            var sign = text[at++] == '-' ? -1 : 1;
            if (!Digits(1, 2, out var h) || h > 14)
                return false;
            int? m = 0;
            if (at < text.Length && text[at] == ':')
            {
                at++;
                if (!Digits(2, 2, out m) || m > 59)
                    return false;
            }
            zone = (TimeSpan.FromMinutes(sign * (h!.Value * 60 + m!.Value)), h == 0 && m == 0);
            return true;
        }
    }

    /// <summary>The ways a region writes a day, the numbers in the order of its short pattern; those with the year first are read everywhere.</summary>
    static Told? ByCalendar(MashupEngine engine, string text, MCulture culture)
    {
        var words = string.Join(' ', text.Split((char[])[' ', '\t', ','], StringSplitOptions.RemoveEmptyEntries));
        var pattern = culture.Dates.ShortDatePattern;
        string[] days = pattern.IndexOf('y') < pattern.IndexOf('d') ? ["yyyy/M/d", "y/M/d", "M/d"] : ["d/M/yyyy", "yyyy/M/d", "d/M/y", "d/M"];
        foreach (var picture in (string[])[.. days, "d/MMMM/yyyy", "d/MMM/yyyy", "d/MMMM/y", "d/MMM/y", "MMMM/d/yyyy", "MMM/d/yyyy", "yyyy/MMMM/d", "yyyy/MMM/d", "MMMM/yyyy", "MMM/yyyy", "d/MMMM", "d/MMM"])
        {
            foreach (var time in (string[])["", " H:m", " H:m:s", " H:m:s.FFFFFFF", " h:m tt", " h:m:s tt"])
            {
                foreach (var weekday in (string[])["", "dddd ", "ddd "])
                {
                    if (ByPicture(engine, words, weekday + picture + time, culture, true) is { } told)
                        return told with { HasTime = time.Length > 0 || culture.ShowsTime(text) };
                }
            }
        }
        return null;
    }
}
