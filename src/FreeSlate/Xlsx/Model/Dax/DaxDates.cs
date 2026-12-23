using System.Globalization;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// Days as the model counts them: 1 is 31 December 1899, and there is no 29 February 1900. The time of day is the fraction; before day 0 it still
/// counts forwards from midnight (-1.25 is 6 o'clock of the day before).
/// </summary>
static class DaxDates
{
    static readonly DateTime first = new(1899, 12, 30);

    /// <summary>The last day there is: 31 December 9999, and the first: 1 January of the year 100.</summary>
    public const double Last = 2958465, First = -657434;

    /// <summary>The number of a day; months and days beyond their range count on.</summary>
    public static double Of(int year, int month, int day) => (new DateTime(year, month, day) - first).Days;

    /// <summary>The day of a moment, without its time.</summary>
    public static double Day(double days) => days >= 0 ? Math.Floor(days) : Math.Ceiling(days);

    /// <summary>The time of day as a fraction, always counted forwards.</summary>
    public static double Time(double days) => Math.Abs(days - Math.Truncate(days));

    public static bool IsDate(double days) => days is > First - 1 and < Last + 1;

    /// <summary>Year, month and day of a moment.</summary>
    public static DateTime Date(double days) => IsDate(days) ? first.AddDays(Day(days))
        : throw new DaxException(DaxError.Value, "The date lies before the year 100 or after the year 9999.");

    /// <summary>A date and time as one; the time to the nearest second.</summary>
    public static (DateTime Date, int Seconds) Parts(double days)
    {
        var date = Date(days);
        var seconds = (int)Math.Round(Time(days) * 86400, MidpointRounding.AwayFromZero);
        return seconds < 86400 ? (date, seconds) : (date == DateTime.MaxValue.Date ? date : date.AddDays(1), 0);
    }

    /// <summary>A moment as its day and the seconds of it that have begun: HOUR and its kin cut off what is left of a second (measured with 45351.99999999).</summary>
    public static (DateTime Date, int Seconds) Begun(double days)
    {
        var date = Date(days);
        // Rounded to a thousandth first: 15:04:09 is a little less as a fraction of a day.
        var seconds = (int)Math.Round(Time(days) * 86400, 3, MidpointRounding.AwayFromZero);
        return seconds < 86400 ? (date, seconds) : (date == DateTime.MaxValue.Date ? date : date.AddDays(1), 0);
    }

    /// <summary>A moment to the nearest second: what lies less than half a second before midnight counts for the next day (measured with WEEKDAY).</summary>
    public static double Nearest(double days) => Number(Parts(days).Date);

    /// <summary>The last day of a month.</summary>
    public static DateTime MonthEnd(DateTime day) => new(day.Year, day.Month, DateTime.DaysInMonth(day.Year, day.Month));

    /// <summary>A day some months on or back: of a month that is shorter the last.</summary>
    public static DateTime AddMonths(DateTime day, long months)
    {
        var month = (day.Year - 1) * 12L + day.Month - 1 + months;
        if (month < 99 * 12 || month >= 9999 * 12)
            throw new DaxException(DaxError.Value, "The date lies before the year 100 or after the year 9999.");
        var (year, of) = ((int)(month / 12) + 1, (int)(month % 12) + 1);
        return new DateTime(year, of, Math.Min(day.Day, DateTime.DaysInMonth(year, of)));
    }

    public static double Number(DateTime day) => (day - first).TotalDays;

    // ---- Writing

    /// <summary>
    /// A moment as a text: the day as the language writes it short, the time behind it where there is one, and the time alone on day 0 (measured:
    /// 0.5 is "12:00:00" in German).
    /// </summary>
    public static string Text(double days, Culture culture)
    {
        var (date, seconds) = Parts(days);
        var time = Clock(seconds, culture);
        if (date == first)
            return time;
        var day = Short(date, culture);
        return seconds == 0 ? day : day + " " + time;
    }

    /// <summary>The short date of the region: 31.01.2024 or 1/31/2024.</summary>
    public static string Short(DateTime day, Culture culture) => culture.Region != null ? DaxFormat.Write(ModelValue.OfDate(Number(day)), culture.Words.BuiltIn[14], culture)
        : culture.DayFirst ? day.ToString("dd'.'MM'.'yyyy", CultureInfo.InvariantCulture) : day.ToString("M'/'d'/'yyyy", CultureInfo.InvariantCulture);

    /// <summary>The time of the language with its seconds: 12:30:00 or 12:30:00 PM.</summary>
    public static string Clock(int seconds, Culture culture)
    {
        if (culture.Region != null)
            return DaxFormat.Write(ModelValue.OfDate(seconds / 86400d), culture.Words.LongTime.Replace("AM/PM", "AMPM", StringComparison.Ordinal), culture);
        var (hour, minute, second) = (seconds / 3600, seconds / 60 % 60, seconds % 60);
        return culture.DayFirst ? string.Create(CultureInfo.InvariantCulture, $"{hour:00}:{minute:00}:{second:00}")
            : string.Create(CultureInfo.InvariantCulture, $"{(hour + 11) % 12 + 1}:{minute:00}:{second:00} {(hour < 12 ? "AM" : "PM")}");
    }

    // ---- Reading

    /// <summary>A date as formulas write it, whatever the language: 2024-01-31, with a time behind T or a blank. Null where the text is none.</summary>
    public static double? Literal(string text)
    {
        ReadOnlySpan<string> formats =
        [
            "yyyy'-'M'-'d", "yyyy'-'M'-'d'T'H':'m", "yyyy'-'M'-'d'T'H':'m':'s", "yyyy'-'M'-'d'T'H':'m':'s'.'FFFFFFF",
            "yyyy'-'M'-'d' 'H':'m", "yyyy'-'M'-'d' 'H':'m':'s", "yyyy'-'M'-'d' 'H':'m':'s'.'FFFFFFF",
        ];
        foreach (var format in formats)
        {
            if (DateTime.TryParseExact(text, format, CultureInfo.InvariantCulture, DateTimeStyles.None, out var moment) && moment.Year >= 100)
                return Number(moment);
        }
        return null;
    }

    /// <summary>
    /// A text read as a date, a time or both, as the language writes them and as others do: numbers with points, commas, slashes, hyphens or blanks
    /// between them, the name of a month. The order is the language's where it gives a date, else another that does; without a year it is this one,
    /// without a day the first. The name of a day, a T before the time, parts of seconds and a separator at the end are no dates (measured,
    /// tests/corpus/xlsx/questions/dax/24).
    /// </summary>
    public static bool TryRead(string text, Culture culture, DateTime now, out double days)
    {
        days = 0;
        text = text.Trim(' ');
        if (text.Length is 0 or > 100 || text[0] is '.' or ',' or '/' or '-' || text[^1] is '.' or ',' or '/' or '-')
            return false;
        Span<int> numbers = stackalloc int[3];
        Span<int> widths = stackalloc int[3];
        var (count, month, nameAt) = (0, 0, 0);
        double? time = null;
        var at = 0;
        while (at < text.Length)
        {
            var c = text[at];
            if (c is ' ' or '\t' or '.' or ',' or '/' or '-')
            {
                at++;
                continue;
            }
            if (char.IsAsciiDigit(c))
            {
                var start = at;
                while (at < text.Length && char.IsAsciiDigit(text[at]))
                    at++;
                if (at - start > 9)
                    return false;
                var number = int.Parse(text.AsSpan(start, at - start), CultureInfo.InvariantCulture);
                if (time == null && TryTime(text, number, ref at) is { } read)
                {
                    if (read < 0)
                        return false;
                    time = read;
                    continue;
                }
                if (count == 3)
                    return false;
                (numbers[count], widths[count]) = (number, at - start);
                count++;
                continue;
            }
            if (!char.IsLetter(c))
                return false;
            var word = at;
            while (at < text.Length && char.IsLetter(text[at]))
                at++;
            var name = text.AsSpan(word, at - word);
            if (month != 0 || (month = Month(name, culture)) == 0)
                return false;
            nameAt = count;
        }
        if (count == 0 && month == 0)
        {
            days = time ?? 0;
            return time != null;
        }
        if (!TryDay(numbers[..count], widths[..count], month, nameAt, culture, now, out var day))
            return false;
        var whole = Number(day);
        days = whole >= 0 ? whole + (time ?? 0) : whole - (time ?? 0);
        return true;
    }

    /// <summary>The time that starts with a number just read: null where it is none, below zero where it is wrong.</summary>
    static double? TryTime(string text, int hour, ref int at)
    {
        var next = at;
        var (minute, second) = (0, 0);
        var isTime = false;
        if (next + 1 < text.Length && text[next] == ':' && char.IsAsciiDigit(text[next + 1]))
        {
            isTime = true;
            next++;
            minute = Digits(text, ref next);
            if (next + 1 < text.Length && text[next] == ':' && char.IsAsciiDigit(text[next + 1]))
            {
                next++;
                second = Digits(text, ref next);
                if (next < text.Length && text[next] is '.' or ',')
                    return -1;
            }
        }
        // AM and PM, or A and P alone, right behind or after a blank.
        var word = next;
        while (word < text.Length && text[word] == ' ')
            word++;
        if (word < text.Length && text[word] is 'a' or 'A' or 'p' or 'P')
        {
            var length = word + 1 < text.Length && text[word + 1] is 'm' or 'M' ? 2 : 1;
            if (word + length == text.Length || !char.IsLetterOrDigit(text[word + length]))
            {
                if (hour is < 0 or > 12)
                    return isTime ? -1 : null;
                hour = hour % 12 + (text[word] is 'p' or 'P' ? 12 : 0);
                (isTime, next) = (true, word + length);
            }
        }
        if (!isTime)
            return null;
        at = next;
        return hour > 23 || minute > 59 || second > 59 ? -1 : (hour * 3600 + minute * 60 + second) / 86400.0;
    }

    static int Digits(string text, ref int at)
    {
        var number = 0;
        for (; at < text.Length && char.IsAsciiDigit(text[at]); at++)
            number = Math.Min(number * 10 + text[at] - '0', 1000);
        return number;
    }

    static bool TryDay(ReadOnlySpan<int> numbers, ReadOnlySpan<int> widths, int month, int nameAt, Culture culture, DateTime now, out DateTime day)
    {
        day = default;
        if (month != 0)
        {
            switch (numbers.Length)
            {
                case 1:
                    // The first of a month of a year, or a day of it this year.
                    return widths[0] <= 2 && IsDay(now.Year, month, numbers[0], out day) || IsDay(Year(numbers[0], widths[0]), month, 1, out day);
                case 2:
                    return IsDay(Year(numbers[1], widths[1]), month, numbers[0], out day) || IsDay(Year(numbers[0], widths[0]), month, numbers[1], out day);
                default:
                    return false;
            }
        }
        switch (numbers.Length)
        {
            case 2:
                var (a, b) = (numbers[0], numbers[1]);
                if (culture.DayFirst ? IsDay(now.Year, b, a, out day) || IsDay(now.Year, a, b, out day) : IsDay(now.Year, a, b, out day) || IsDay(now.Year, b, a, out day))
                    return true;
                return IsDay(Year(b, widths[1]), a, 1, out day) || IsDay(Year(a, widths[0]), b, 1, out day);
            case 3:
                var (x, y, z) = (numbers[0], numbers[1], numbers[2]);
                if (widths[0] > 2)
                    return IsDay(Year(x, widths[0]), y, z, out day) || IsDay(Year(x, widths[0]), z, y, out day);
                var year = Year(z, widths[2]);
                if (culture.DayFirst ? IsDay(year, y, x, out day) || IsDay(year, x, y, out day) : IsDay(year, x, y, out day) || IsDay(year, y, x, out day))
                    return true;
                return IsDay(Year(x, widths[0]), y, z, out day);
            default:
                return false;
        }
    }

    /// <summary>Two digits mean the years from 1950 to 2049.</summary>
    static int Year(int number, int width) => width > 3 || number > 99 ? number : number < 50 ? 2000 + number : 1900 + number;

    static bool IsDay(int year, int month, int day, out DateTime date)
    {
        date = default;
        if (year is < 100 or > 9999 || month is < 1 or > 12 || day < 1 || day > DateTime.DaysInMonth(year, month))
            return false;
        date = new DateTime(year, month, day);
        return true;
    }

    /// <summary>
    /// The month of a word in the model's language: its name or at least the first three letters of it. Names of other languages are none (measured:
    /// "5 March 2024" is no date in German).
    /// </summary>
    static int Month(ReadOnlySpan<char> word, Culture culture)
    {
        var names = culture.Words.Names;
        for (var month = 1; month <= 12; month++)
        {
            if (word.Equals(names.Months[month - 1], StringComparison.OrdinalIgnoreCase) || word.Equals(names.ShortMonths[month - 1], StringComparison.OrdinalIgnoreCase)
                || word.Length >= 3 && names.Months[month - 1].AsSpan().StartsWith(word, StringComparison.OrdinalIgnoreCase))
                return month;
        }
        return 0;
    }
}
