using System.Globalization;

namespace FreeSlate.Vba;

// Dates as texts of the region, and texts read as dates; the days and weeks of a year. Measured: tests/corpus/xlsx/questions/vba/05-dates.
static partial class VbaDates
{
    // ---- Writing

    /// <summary>
    /// A date as CStr writes it: the day alone at midnight, the time alone on the day dates count from, else both: "02.01.2000 15:04:05" in German, "1/2/2000 3:04:05 PM" in
    /// English (not measured there: the formats of the system for the United States).
    /// </summary>
    public static string Text(double date, VbaRegion region)
    {
        var (day, second) = Split(date);
        return day == 0 ? TimeText(second, region) : second == 0 ? DayText(day, region) : DayText(day, region) + " " + TimeText(second, region);
    }

    /// <summary>A day in the region's short form; a year has as many digits as it needs ("01.01.100").</summary>
    public static string DayText(int day, VbaRegion region)
    {
        var (year, month, number) = Parts(day);
        return region.IsGerman ? string.Create(CultureInfo.InvariantCulture, $"{number:00}.{month:00}.{year}") : string.Create(CultureInfo.InvariantCulture, $"{month}/{number}/{year}");
    }

    /// <summary>A time of day in the region's form: "15:04:05", "3:04:05 PM".</summary>
    public static string TimeText(int second, VbaRegion region)
    {
        var (hour, minute, last) = (second / 3600, second / 60 % 60, second % 60);
        return region.IsGerman
            ? string.Create(CultureInfo.InvariantCulture, $"{hour:00}:{minute:00}:{last:00}")
            : string.Create(CultureInfo.InvariantCulture, $"{(hour + 11) % 12 + 1}:{minute:00}:{last:00} {(hour < 12 ? "AM" : "PM")}");
    }

    // ---- Days and weeks

    /// <summary>A first day of the week as programs give it, 1 for Sunday; 0 is the system's.</summary>
    public static int FirstDay(int number, VbaRegion region) => number switch { 0 => region.IsGerman ? 2 : 1, >= 1 and <= 7 => number, _ => throw VbaErrors.Invalid() };

    /// <summary>The rule for the first week of a year: 1 for that of January 1, 2 for the first with four days, 3 for the first whole one; 0 is the system's.</summary>
    public static int FirstWeek(int number, VbaRegion region) => number switch { 0 => region.IsGerman ? 2 : 1, >= 1 and <= 3 => number, _ => throw VbaErrors.Invalid() };

    /// <summary>The number of a day in its week, 1 for the one weeks begin with.</summary>
    public static int Weekday(int day, int firstDay) => (Weekday(day) - firstDay + 8) % 7 + 1;

    /// <summary>
    /// The number of a day's week in its year. Days before the first week belong to the last of the year before; with the rule of four days the last days of a
    /// year may stand in the first week of the next.
    /// </summary>
    public static int Week(int day, int firstDay, int firstWeek)
    {
        var year = Parts(day).Year;
        var start = Start(year);
        if (day < start && year > 100)
            start = Start(year - 1);
        else if (firstWeek == 2 && year < 9999 && Start(year + 1) is var next && day >= next)
            start = next;
        return (day - start) / 7 + 1;

        int Start(int year)
        {
            var first = (int)Of(year, 1, 1);
            var before = Weekday(first, firstDay) - 1;
            return first - before + (firstWeek switch { 1 => 0, 2 => before <= 3 ? 0 : 7, _ => before == 0 ? 0 : 7 });
        }
    }

    // ---- Reading

    /// <summary>A text as CDate reads it: as a date, a time or both, else as the number of a date (infinite where it is too large for any number).</summary>
    public static bool TryParse(string text, VbaRegion region, out double date) =>
        TryRead(text, region, out date) || region.TryParseDouble(text, out date) && date > VbaRegion.FirstDay - 1 && date < VbaRegion.LastDay + 1;

    /// <summary>
    /// A text as a date, a time or both, in either order with blanks between, as DateValue and IsDate read it. The parts of a date stand between any of ". / - ,"
    /// and blanks, in the order of the region or any other that makes a date of them ("2.13.2003" is February 13); months may have their names in the region's
    /// language, whole or from three letters on ("1. Dez 2003"). A time has colons, or AM or PM behind or before it. In English a point is as good as a colon and stands in no date.
    /// </summary>
    public static bool TryRead(string text, VbaRegion region, out double date)
    {
        date = 0;
        var span = text.AsSpan();
        if (span.IndexOf('\0') is >= 0 and var zero)
            span = span[..zero];
        Span<int> numbers = stackalloc int[3];
        var (count, named, time, at) = (0, -1, double.NaN, 0);
        var hasPoints = !region.Culture.DayFirst;
        while (true)
        {
            Skip(span, ref at);
            if (at >= span.Length)
                break;
            if (IsTime(span, at, hasPoints))
            {
                if (!double.IsNaN(time) || !ReadTimeOfDay(span, ref at, hasPoints, out time) || at < span.Length && !char.IsWhiteSpace(span[at]))
                    return false;
                if (count == 0)
                    continue;
                // Behind the date the time is the last.
                Skip(span, ref at);
                if (at < span.Length)
                    return false;
                break;
            }
            if (count == 3)
                return false;
            if (char.IsAsciiDigit(span[at]))
            {
                if (!Digits(span, ref at, out numbers[count]) || at < span.Length && char.IsLetter(span[at]))
                    return false;
            }
            else if (char.IsLetter(span[at]) && named < 0)
            {
                var from = at;
                while (at < span.Length && char.IsLetter(span[at]))
                    at++;
                if (at < span.Length && char.IsAsciiDigit(span[at]) || !IsMonth(numbers[count] = Month(span[from..at], region)))
                    return false;
                named = count;
            }
            else
                return false;
            count++;
            Skip(span, ref at);
            if (at < span.Length && span[at] is '.' or '/' or '-' or ',')
            {
                if (span[at++] == '.' && hasPoints)
                    return false;
                Skip(span, ref at);
                if (at >= span.Length || !char.IsLetterOrDigit(span[at]) || IsTime(span, at, hasPoints))
                    return false;
            }
        }
        if (count == 0)
        {
            date = double.IsNaN(time) ? 0 : time;
            return !double.IsNaN(time);
        }
        if (count == 1 || !TryDay(numbers[..count], named, region.Now().Year, count == 2 ? YearOfTwo : YearOf, region.Culture.DayFirst ? "DMY" : "MDY", out var day))
            return false;
        date = double.IsNaN(time) ? day : With(day, time);
        return true;
    }

    /// <summary>A year of two digits: up to 49 one of this century, from 50 on of the last.</summary>
    static int YearOf(int year) => year < 50 ? year + 2000 : year < 100 ? year + 1900 : year;

    /// <summary>
    /// The year beside a month alone: of a large number the last sixteen bits, and one that is negative then counts from 2000 back ("65535,5" is May 1999). Measured; what
    /// makes no year of it reads as a number.
    /// </summary>
    static int YearOfTwo(int year) => (short)year is < 0 and var low ? 2000 + low : YearOf((short)year);

    /// <summary>The number of a month by its name, or by three letters and more of its beginning; 0 for none.</summary>
    static int Month(ReadOnlySpan<char> name, VbaRegion region)
    {
        var names = region.Words.Names;
        for (var i = 0; i < 12; i++)
        {
            if (name.Equals(names.ShortMonths[i], StringComparison.OrdinalIgnoreCase) || name.Length >= 3 && names.Months[i].AsSpan().StartsWith(name, StringComparison.OrdinalIgnoreCase))
                return i + 1;
        }
        return 0;
    }

    /// <summary>Whether a time begins here: digits with a colon behind them, or with AM or PM, or one of these before digits.</summary>
    static bool IsTime(ReadOnlySpan<char> text, int at, bool hasPoints)
    {
        if (IsAmPm(text[at..], out _, out var length))
        {
            at += length;
            Skip(text, ref at);
            // "PM 3" is a time in German, not in English (measured).
            return at < text.Length && char.IsAsciiDigit(text[at]) && (!hasPoints || IsTime(text, at, hasPoints));
        }
        var from = at;
        while (at < text.Length && char.IsAsciiDigit(text[at]))
            at++;
        if (at == from)
            return false;
        Skip(text, ref at);
        return at < text.Length && (text[at] == ':' || hasPoints && text[at] == '.' || IsAmPm(text[at..], out _, out _));
    }

    static bool ReadTimeOfDay(ReadOnlySpan<char> text, ref int at, bool hasPoints, out double time)
    {
        time = 0;
        var named = IsAmPm(text[at..], out var afternoon, out var length);
        if (named)
        {
            at += length;
            Skip(text, ref at);
        }
        Span<int> parts = [0, 0, 0];
        for (var i = 0; ; i++)
        {
            if (i == 3 || !Digits(text, ref at, out parts[i]))
                return false;
            var next = at;
            Skip(text, ref next);
            if (next >= text.Length || text[next] != ':' && !(hasPoints && text[next] == '.'))
                break;
            at = next + 1;
            Skip(text, ref at);
        }
        var behind = at;
        Skip(text, ref behind);
        if (!named && IsAmPm(text[behind..], out afternoon, out length))
        {
            named = true;
            at = behind + length;
        }
        // "13:00 AM" is one o'clock in the afternoon all the same.
        if (named)
            parts[0] = parts[0] == 12 ? afternoon ? 12 : 0 : parts[0] < 12 && afternoon ? parts[0] + 12 : parts[0];
        if (parts[0] > 23 || parts[1] > 59 || parts[2] > 59)
            return false;
        time = OfTime(parts[0], parts[1], parts[2]);
        return true;
    }
}
