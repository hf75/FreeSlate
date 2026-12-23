using System.Globalization;

namespace FreeSlate.Vba;

/// <summary>
/// Dates as programs hold them: days since December 30, 1899, the time as the fraction. Before that day the fraction still counts
/// forward: -1.25 is December 29 at six in the morning. All parts of a date come from the whole second nearest to it.
/// </summary>
static partial class VbaDates
{
    const int Epoch = 693593; // The days from January 1, 1, to December 30, 1899.

    public static double FromDateTime(DateTime date)
    {
        var day = (int)(date.Ticks / TimeSpan.TicksPerDay) - Epoch;
        var time = date.Ticks % TimeSpan.TicksPerDay / (double)TimeSpan.TicksPerDay;
        return day < 0 ? day - time : day + time;
    }

    public static DateTime ToDateTime(double date)
    {
        var (day, second) = Split(date);
        return new DateTime(Math.Clamp(day + Epoch, 0, 3652058) * TimeSpan.TicksPerDay + second * TimeSpan.TicksPerSecond);
    }

    /// <summary>The day of a date, and the second of that day.</summary>
    public static (int Day, int Second) Split(double date)
    {
        var day = Math.Truncate(date);
        var second = (int)Math.Floor(Math.Abs(date - day) * 86400 + 0.5);
        // The very last second of the last day there is stays in it.
        return second < 86400 ? ((int)day, second) : day < VbaRegion.LastDay ? ((int)day + 1, 0) : ((int)day, 86399);
    }

    /// <summary>A date from its parts, which exist.</summary>
    public static double Of(int year, int month, int day) => new DateTime(year, month, day).Ticks / TimeSpan.TicksPerDay - Epoch;

    /// <summary>A day with a time of it.</summary>
    public static double With(double day, double time) => day < 0 ? day - time : day + time;

    public static (int Year, int Month, int Day) Parts(int day)
    {
        var date = new DateTime(Math.Clamp(day + Epoch, 0, 3652058) * TimeSpan.TicksPerDay);
        return (date.Year, date.Month, date.Day);
    }

    /// <summary>The day of the week of a day, Sunday 0.</summary>
    public static int Weekday(int day) => ((day + 6) % 7 + 7) % 7;

    static bool IsMonth(int month) => month is >= 1 and <= 12;

    static bool IsDay(int year, int month, int day) => year is >= 100 and <= 9999 && day >= 1 && day <= DateTime.DaysInMonth(year, month);

    // ---- Literals

    static readonly string[] EnglishMonths = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];

    /// <summary>
    /// A date as it stands in a program between two signs "#": always in English, the month first ([MS-VBAL] 3.3.3): "1/2/2000", "2 Jan 2000",
    /// "1/2/2000 3:04:05 PM", "14:30".
    /// </summary>
    public static bool TryParseLiteral(ReadOnlySpan<char> text, out double date)
    {
        date = 0;
        Span<int> numbers = stackalloc int[3];
        var (count, named) = (0, -1);
        var at = 0;
        var time = double.NaN;
        while (true)
        {
            Skip(text, ref at);
            if (at >= text.Length)
                break;
            if (char.IsAsciiDigit(text[at]))
            {
                var from = at;
                if (!Digits(text, ref at, out var number))
                    return false;
                var behind = at;
                Skip(text, ref behind);
                if (behind < text.Length && (text[behind] == ':' || text[behind] == '.' || IsAmPm(text[behind..], out _, out _)))
                {
                    at = from;
                    if (!ReadTime(text, ref at, out time))
                        return false;
                    Skip(text, ref at);
                    if (at < text.Length)
                        return false;
                    break;
                }
                if (count == 3)
                    return false;
                numbers[count++] = number;
            }
            else if (char.IsAsciiLetter(text[at]))
            {
                var from = at;
                while (at < text.Length && char.IsAsciiLetter(text[at]))
                    at++;
                var month = Month(text[from..at]);
                if (month == 0 || named >= 0 || count == 3)
                    return false;
                named = count;
                numbers[count++] = month;
            }
            else
                return false;
            Skip(text, ref at);
            if (at < text.Length && text[at] is '/' or '-' or ',')
            {
                at++;
                Skip(text, ref at);
                if (at >= text.Length || !char.IsAsciiLetterOrDigit(text[at]))
                    return false;
            }
        }
        if (count == 0)
        {
            date = time;
            return !double.IsNaN(time);
        }
        if (count == 1 || !TryDay(numbers[..count], named, DateTime.Now.Year, LiteralYear, "MDY", out var day))
            return false;
        date = double.IsNaN(time) ? day : With(day, time);
        return true;
    }

    static int LiteralYear(int year) => year < 30 ? year + 2000 : year < 100 ? year + 1900 : year;

    static void Skip(ReadOnlySpan<char> text, ref int at)
    {
        while (at < text.Length && text[at] is ' ' or '\t' or '\xA0')
            at++;
    }

    static bool Digits(ReadOnlySpan<char> text, ref int at, out int number)
    {
        var from = at;
        while (at < text.Length && char.IsAsciiDigit(text[at]))
            at++;
        return int.TryParse(text[from..at], NumberStyles.None, CultureInfo.InvariantCulture, out number);
    }

    static int Month(ReadOnlySpan<char> name)
    {
        for (var i = 0; i < 12; i++)
        {
            if (name.Equals(EnglishMonths[i], StringComparison.OrdinalIgnoreCase) || name.Equals(EnglishMonths[i].AsSpan(0, 3), StringComparison.OrdinalIgnoreCase))
                return i + 1;
        }
        return 0;
    }

    static bool IsAmPm(ReadOnlySpan<char> text, out bool afternoon, out int length)
    {
        (afternoon, length) = (false, 0);
        if (text.Length == 0 || text[0] is not ('a' or 'A' or 'p' or 'P'))
            return false;
        length = text.Length > 1 && text[1] is 'm' or 'M' ? 2 : 1;
        afternoon = text[0] is 'p' or 'P';
        return text.Length == length || !char.IsLetterOrDigit(text[length]);
    }

    static bool ReadTime(ReadOnlySpan<char> text, ref int at, out double time)
    {
        time = 0;
        Span<int> parts = [0, 0, 0];
        for (var i = 0; ; i++)
        {
            if (i == 3 || !Digits(text, ref at, out parts[i]))
                return false;
            var next = at;
            Skip(text, ref next);
            if (next >= text.Length || text[next] is not (':' or '.'))
                break;
            at = next + 1;
            Skip(text, ref at);
        }
        Skip(text, ref at);
        if (IsAmPm(text[at..], out var afternoon, out var length))
        {
            at += length;
            parts[0] = parts[0] == 12 ? afternoon ? 12 : 0 : parts[0] < 12 && afternoon ? parts[0] + 12 : parts[0];
        }
        if (parts[0] > 23 || parts[1] > 59 || parts[2] > 59)
            return false;
        time = OfTime(parts[0], parts[1], parts[2]);
        return true;
    }

    /// <summary>A time of day as the fraction of it: the nearest double to its seconds over all of the day's.</summary>
    public static double OfTime(int hour, int minute, int second) => (hour * 3600 + minute * 60 + second) / 86400.0;

    /// <summary>
    /// Two or three numbers as a date: the order of the region is tried first, then the others a date can stand in; one that is a
    /// month's name is the month. A date without a year is one of this year, "2/30" a month and its year.
    /// </summary>
    static bool TryDay(ReadOnlySpan<int> numbers, int named, int thisYear, Func<int, int> yearOf, string order, out double day)
    {
        day = 0;
        var (l, m) = (numbers[0], numbers[1]);
        if (numbers.Length == 2)
        {
            if (named >= 0)
            {
                var (month, other) = named == 0 ? (l, m) : (m, l);
                return Try(thisYear, month, other, out day) || Try(yearOf(other), month, 1, out day);
            }
            if (order == "MDY" || order == "YMD")
                return Try(thisYear, l, m, out day) || Try(thisYear, m, l, out day) || Try(yearOf(m), l, 1, out day) || Try(yearOf(l), m, 1, out day);
            return Try(thisYear, m, l, out day) || Try(thisYear, l, m, out day) || Try(yearOf(l), m, 1, out day) || Try(yearOf(m), l, 1, out day);
        }
        var r = numbers[2];
        if (named >= 0)
        {
            var month = numbers[named];
            var (first, second) = named switch { 0 => (m, r), 1 => (l, r), _ => (l, m) };
            return Try(yearOf(second), month, first, out day) || Try(yearOf(first), month, second, out day);
        }
        return order switch
        {
            "MDY" => Try(yearOf(r), l, m, out day) || Try(yearOf(l), m, r, out day) || Try(yearOf(r), m, l, out day),
            "YMD" => Try(yearOf(l), m, r, out day) || Try(yearOf(r), l, m, out day) || Try(yearOf(r), m, l, out day),
            _ => Try(yearOf(r), m, l, out day) || Try(yearOf(l), m, r, out day) || Try(yearOf(r), l, m, out day),
        };

        static bool Try(int year, int month, int number, out double day)
        {
            day = 0;
            if (!IsMonth(month) || !IsDay(year, month, number))
                return false;
            day = Of(year, month, number);
            return true;
        }
    }
}
