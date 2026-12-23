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
        var span = text.AsSpan().Trim(' ');
        return span.Length is > 0 and <= 255 && (TryParsePlain(span, out _) || TryParseFraction(span, out _));
    }

    /// <summary>
    /// Whether a text is a date with a year of one or two digits to Excel's error checks, which read stricter than a
    /// cell does where one is typed: no time beside it, blanks before a separator but none after it, a comma only with a
    /// blank behind it. Two numbers, or a month's name and a number, are a day and a month where they can be one in the
    /// year given and else a month and a year other than 0 ("1.13" and "Feb 29" are, the latter outside of leap years;
    /// "1.12", "13.1" and "1.0" are not); three are a day, a month and a year in the culture's order.
    /// </summary>
    internal bool IsShortYearDate(string text, int currentYear)
    {
        Span<int> parts = stackalloc int[3];
        var (count, word, i, year) = (0, -1, 0, false);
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
                // A year stands last, and before a month's name where there are two parts; days and months may have a zero more or less.
                if (i - start > 2)
                    return false;
                parts[count++] = int.Parse(text.AsSpan(start, i - start), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture);
            }
            else
            {
                while (i < text.Length && char.IsLetter(text[i]))
                    i++;
                if (word >= 0 || Month(text.AsSpan(start, i - start)) is not (> 0 and var month))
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
            if (text[i] is '/' or '-' || text[i] == '.' && Words.DateSeparator == ".")
                i++;
            else if (text[i] == ',')
            {
                i++;
                var behind = i;
                while (i < text.Length && text[i] == ' ')
                    i++;
                if (i == behind)
                    return false;
            }
            else if (i == blanks)
                return false;
        }
        _ = year;
        if (count == 2)
        {
            // The day and month of this year first, then a month and a year.
            var (day, of) = word == 1 || word < 0 && DayFirst ? (parts[0], parts[1]) : (parts[1], parts[0]);
            var (first, second) = word == 1 ? (parts[1], parts[0]) : (parts[0], parts[1]);
            return !(of is >= 1 and <= 12 && day >= 1 && day <= DateTime.DaysInMonth(currentYear, of)) && first is >= 1 and <= 12 && second > 0;
        }
        if (count != 3 || word == 2)
            return false;
        var (d, m) = word == 1 || word < 0 && DayFirst ? (parts[0], parts[1]) : (parts[1], parts[0]);
        var full = parts[2] + (parts[2] < 30 ? 2000 : 1900);
        return m is >= 1 and <= 12 && d >= 1 && d <= DateTime.DaysInMonth(full, m);
    }
}
