namespace FreeSlate.Xlsx;

// What texts read as to Excel's error checks (measured in German with some hundred texts, tests/corpus/xlsx/questions/errorchecks).
public sealed partial class Culture
{
    /// <summary>
    /// Whether a text is a number stored as a text to Excel's error checks: one that is a number where it is typed, or
    /// a whole number with a fraction; dates and times are none (in German 5, 1.500, 5 %, € 5, 1E5, (5) and 1 1/2 are,
    /// 1.5, 1/2, 10:30 and 1e400 are not).
    /// </summary>
    internal bool IsNumberText(string text)
    {
        var span = OwnDigits(text.AsSpan().Trim(' '));
        return span.Length is > 0 and <= 255 && (TryParsePlain(span, out _) || TryParseFraction(span, out _));
    }

    /// <summary>
    /// Whether a text is a date with a year of one or two digits to Excel's error checks, which read stricter than a
    /// cell does where one is typed: no time beside it, blanks before a separator but none after it, a comma only with
    /// one blank behind it, a month's name not directly beside digits. Two numbers, or a month's name and a number, are
    /// a day and a month where they can be one in the year given and else a month and a year other than 0 ("1.13" and
    /// "Feb 29" are, the latter outside of leap years; "1.12", "13.1" and "1.0" are not); three are a day, a month and
    /// a year in the culture's order ("12.12.0" is, "29.2.29" is no day). Behind a month's name the first number is the
    /// day where the month of the year given has it, and the second a year other than 0; else the first is the year:
    /// "Jan 32, 05" and "Feb 29, 01" are the fifth of January 1932 and the first of February 2029.
    /// </summary>
    internal bool IsShortYearDate(string written, int currentYear)
    {
        var text = OwnDigits(written);
        if (text.IndexOfAnyInRange('0', '9') < 0)
            return false;
        Span<int> parts = stackalloc int[3];
        var (count, word, i) = (0, -1, 0);
        while (i < text.Length && text[i] == ' ')
            i++;
        while (true)
        {
            var start = i;
            if (count == 3)
                return false;
            while (i < text.Length && char.IsAsciiDigit(text[i]))
                i++;
            if (i > start)
            {
                if (i - start > 2)
                    return false;
                parts[count++] = int.Parse(text[start..i], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture);
            }
            else
            {
                while (i < text.Length && char.IsLetter(text[i]))
                    i++;
                if (i < text.Length && char.IsAsciiDigit(text[i]))
                    return false;
                if (word >= 0 || Month(text[start..i]) is not (> 0 and var month))
                    return false;
                word = count;
                parts[count++] = month;
            }
            if (i == text.Length)
                break;
            var blanks = i;
            while (i < text.Length && text[i] == ' ')
                i++;
            if (i == text.Length)
                return false;
            if (text[i] is '/' or '-' || text[i] == '.' && Words.DateSeparator == '.')
                i++;
            else if (text[i] == ',')
            {
                if (++i == text.Length || text[i++] != ' ')
                    return false;
            }
            else if (i == blanks)
                return false;
        }
        if (count == 2)
        {
            // The day and month of this year first, then a month and a year.
            var (day, of) = word == 1 || word < 0 && DayFirst ? (parts[0], parts[1]) : (parts[1], parts[0]);
            var (first, second) = word == 1 ? (parts[1], parts[0]) : (parts[0], parts[1]);
            return !(of is >= 1 and <= 12 && day >= 1 && day <= DateTime.DaysInMonth(currentYear, of)) && first is >= 1 and <= 12 && second > 0;
        }
        if (count != 3 || word == 2)
            return false;
        if (word == 0)
            return parts[1] >= 1 && parts[1] <= DateTime.DaysInMonth(currentYear, parts[0])
                ? parts[2] > 0 && IsDay(parts[1], parts[0], parts[2])
                : parts[1] > 0 && IsDay(parts[2], parts[0], parts[1]);
        return word == 1 || DayFirst ? IsDay(parts[0], parts[1], parts[2])
            // Regions that write the year first read it first (not measured).
            : YearFirst ? IsDay(parts[2], parts[1], parts[0])
            : IsDay(parts[1], parts[0], parts[2]);

        // Whether there is such a day; a year of two digits is one between 1930 and 2029.
        static bool IsDay(int day, int month, int year) =>
            month is >= 1 and <= 12 && day >= 1 && day <= DateTime.DaysInMonth(year + (year < 30 ? 2000 : 1900), month);
    }
}
