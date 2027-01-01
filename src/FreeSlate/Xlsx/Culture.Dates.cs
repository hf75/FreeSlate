using System.Globalization;

namespace FreeSlate.Xlsx;

// How texts read as dates and times, measured from Excel 16 in German ("1.5" is the first of May of the year it is read in,
// "5.13" May 2013, "Jan 20" January 2020, "12:30,5" twelve and a half minutes). Other regions follow the same rules with
// what Windows says of them, which is not measured: their names of months, also in the form beside a day ("15 января"),
// their words for the halves of the day, the year before month and day where they write it first, what ends a date
// ("25.5.2026 г." in Bulgarian), and the point between hours and minutes where they have it ("18.00" in Finnish). What a
// region shows of a date and a time, and what its formula bar does, reads as the same again (XlsxCheck languages).
public sealed partial class Culture
{
    /// <summary>Whether a date's day stands before its month ("1.5." is the first of May), not after it (5/1).</summary>
    public bool DayFirst { get; }

    /// <summary>Whether the region writes the year of a date first ("26-05-01" is the first of May there).</summary>
    bool YearFirst => Region?.YearFirst == true;

    /// <summary>The months' names.</summary>
    internal string[] Months { get; }

    /// <summary>The months' names as Excel shortens them ("Mrz" in German).</summary>
    internal string[] ShortMonths { get; }

    bool IsMonthStart(char c)
    {
        c = char.ToUpperInvariant(c);
        foreach (var month in Months)
        {
            if (char.ToUpperInvariant(month[0]) == c)
                return true;
        }
        return false;
    }

    /// <summary>The month a word names, 1 to 12: its short name, or three or more letters its name begins with; 0 for other words.</summary>
    internal int Month(ReadOnlySpan<char> word)
    {
        if (word.Length < 3)
            return 0;
        var (ofDay, shortOfDay) = Region is { } region ? (region.Names.MonthsOfDay, region.Names.ShortMonthsOfDay) : (Months, ShortMonths);
        for (var m = 0; m < 12; m++)
        {
            if (Short(word, ShortMonths[m]) || Months[m].AsSpan().StartsWith(word, StringComparison.OrdinalIgnoreCase)
                || Short(word, shortOfDay[m]) || ofDay[m].AsSpan().StartsWith(word, StringComparison.OrdinalIgnoreCase))
                return m + 1;
        }
        return 0;

        // The point of a shortened name ("févr.") is read as what stands between the parts of a date.
        static bool Short(ReadOnlySpan<char> word, string name) => word.Equals(name.AsSpan().TrimEnd('.'), StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// The month a text begins with the name of, signs in the name and all: "may." in Spanish, "พ.ค." in Thai, "5-р сар" in
    /// Mongolian; 1 to 12, and how long the name is. 0 where it begins with none, or in a region whose short names are
    /// numbers.
    /// </summary>
    int MonthAt(ReadOnlySpan<char> text, out int length)
    {
        length = 0;
        if (Region is not { Names: var names })
            return 0;
        var (month, longest) = (0, 0);
        Look(names.ShortMonths, text);
        Look(names.Months, text);
        Look(names.ShortMonthsOfDay, text);
        Look(names.MonthsOfDay, text);
        length = longest;
        return month;

        void Look(string[] own, ReadOnlySpan<char> text)
        {
            for (var m = 0; m < 12; m++)
            {
                var name = own[m];
                if (name.Length > longest && !(char.IsAsciiDigit(name[0]) && char.IsAsciiDigit(name[^1])) && Begins(text, name)
                    && !(name.Length < text.Length && (IsWord(name[^1]) && IsWord(text[name.Length]) || char.IsAsciiDigit(name[^1]) && char.IsAsciiDigit(text[name.Length]))))
                    (month, longest) = (m + 1, name.Length);
            }
        }

        // The blanks of a name that do not break are plain ones in the text by now.
        static bool Begins(ReadOnlySpan<char> text, string name)
        {
            if (text.Length < name.Length)
                return false;
            for (var i = 0; i < name.Length; i++)
            {
                if (!(IsBlank(name[i]) ? text[i] == ' ' : char.ToUpperInvariant(name[i]) == char.ToUpperInvariant(text[i])))
                    return false;
            }
            return true;
        }
    }

    /// <summary>Whether a character is a letter or one of the marks that make a syllable with it, as the vowels of Hindi do.</summary>
    static bool IsWord(char c) => char.IsLetter(c) || c > 0x7F && char.GetUnicodeCategory(c) is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark;

    /// <summary>Whether a word is one for a half of the day: the region's own, AM or PM, A or P; and whether for the second.</summary>
    bool IsHalf(ReadOnlySpan<char> word, out bool second)
    {
        second = word.Length > 0 && word[0] is 'P' or 'p';
        if (Region is { } region)
        {
            if (Same(word, region.Names.Am))
            {
                second = false;
                return true;
            }
            if (Same(word, region.Names.Pm))
            {
                second = true;
                return true;
            }
        }
        return word.Equals("AM", StringComparison.OrdinalIgnoreCase) || word.Equals("PM", StringComparison.OrdinalIgnoreCase)
               || word.Equals("A", StringComparison.OrdinalIgnoreCase) || word.Equals("P", StringComparison.OrdinalIgnoreCase);

        // The blanks in "a. m." count for nothing: those around a point are gone when the word is read.
        static bool Same(ReadOnlySpan<char> word, string own)
        {
            var i = 0;
            foreach (var c in own)
            {
                if (IsBlank(c))
                    continue;
                while (i < word.Length && IsBlank(word[i]))
                    i++;
                if (i >= word.Length || char.ToUpperInvariant(word[i++]) != char.ToUpperInvariant(c))
                    return false;
            }
            return i == word.Length;
        }
    }

    /// <summary>Where the word for a half of the day begins that a text ends with, two words in some regions ("po podne" in Bosnia); 0 where it ends with none.</summary>
    int HalfEnd(ReadOnlySpan<char> text, out bool second)
    {
        var last = text.LastIndexOf(' ');
        if (last > 0 && IsHalf(text[(last + 1)..], out second))
            return last + 1;
        second = false;
        return last > 0 && text[..last].LastIndexOf(' ') is > 0 and var before && IsHalf(text[(before + 1)..], out second) ? before + 1 : 0;
    }

    /// <summary>Whether the region writes the half of the day before the time ("오후 2:05"), so that a time may begin with its word.</summary>
    bool HalfFirst => Region?.ShortTime.StartsWith('t') == true;

    /// <summary>How long the word for a half of the day is that a time begins with, no blank behind it ("下午6:00"); 0 where it begins with none.</summary>
    int HalfAt(ReadOnlySpan<char> time)
    {
        foreach (var word in (ReadOnlySpan<string>)[Region!.Names.Am, Region.Names.Pm])
        {
            if (time.Length > word.Length && char.IsAsciiDigit(time[word.Length]) && time.StartsWith(word, StringComparison.OrdinalIgnoreCase))
                return word.Length;
        }
        return 0;
    }

    /// <summary>
    /// The first of the hundred years a year written with one or two digits may be: typed into a cell from 1930 to
    /// 2029 (0 is 1930); read from a text file as Windows' settings have it, from 1950 to 2049 (measured). Set for
    /// the reading of a file on its thread; 0 for the typed years.
    /// </summary>
    [ThreadStatic]
    internal static int EarliestYear;

    /// <summary>A year as written: four digits as they stand, one or two as a year of the hundred years from <see cref="EarliestYear"/> on.</summary>
    static bool Year(ReadOnlySpan<char> digits, out int year)
    {
        year = 0;
        if (digits.Length is 0 or 3 or > 4 || digits.ContainsAnyExceptInRange('0', '9'))
            return false;
        year = int.Parse(digits, NumberStyles.None, CultureInfo.InvariantCulture);
        if (digits.Length <= 2)
        {
            var first = EarliestYear == 0 ? 1930 : EarliestYear;
            year += first - first % 100;
            if (year < first)
                year += 100;
        }
        return true;
    }

    static bool Small(ReadOnlySpan<char> digits, out int value)
    {
        value = 0;
        if (digits.Length is 0 or > 2 || digits.ContainsAnyExceptInRange('0', '9'))
            return false;
        value = int.Parse(digits, NumberStyles.None, CultureInfo.InvariantCulture);
        return true;
    }

    /// <summary>A day of the calendar as its number, false for days that are none or lie outside what the workbook counts.</summary>
    static bool Day(int year, int month, int day, bool date1904, out double serial)
    {
        serial = 0;
        if (month is < 1 or > 12 || day < 1 || year is < 1900 or > 9999 || day > DateSerial.DaysInMonth(year, month, date1904))
            return false;
        if (DateSerial.FromDate(year, month, day, date1904) is not { } number || number < (date1904 ? 0 : 1))
            return false;
        serial = number;
        return true;
    }

    bool TryParseDate(ReadOnlySpan<char> text, bool date1904, int currentYear, out double number) =>
        TryParseDate(text, date1904, currentYear, out number, out _);

    /// <summary>
    /// What reads as a date, a time, or a date with a time before or after it. A date without a year is one of the
    /// given year; two numbers that are no day and month are a month and a year ("5.13" is May 2013). Typed into a
    /// cell it brings the format of what it names: a day, a day and month, a month and year, a time with seconds or
    /// without, the twelve hours of AM and PM, more than a day's hours, tenths of a second; a date with a time.
    /// </summary>
    bool TryParseDate(ReadOnlySpan<char> text, bool date1904, int currentYear, out double number, out EntryShape shape)
    {
        if (TryParseSigned(text, date1904, currentYear, out number, out shape))
            return true;
        if (Region != null && text.IndexOfAny('\u00A0', '\u202F') >= 0)
        {
            // Regions that write a blank before AM and PM that does not break read it like any other.
            Span<char> plain = stackalloc char[text.Length];
            text.Replace(plain, '\u00A0', ' ');
            plain.Replace('\u202F', ' ');
            return TryParseDate(plain, date1904, currentYear, out number, out shape);
        }
        if (!text.Contains(' '))
            return TryParseTight(text, date1904, currentYear, out number, out shape);
        // Blanks around a separator do not count: "1 . 2 . 2026" is a date, "4 : 35" a time and "12:30 , 5" one with half a second.
        Span<char> tight = stackalloc char[text.Length];
        var length = 0;
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c == ' ')
            {
                var end = i;
                while (end < text.Length && text[end] == ' ')
                    end++;
                // The point that ends a region's dates stands apart from the time behind it: "25.5.2026. 18:00".
                if (length > 0 && Separates(tight[length - 1]) && !(tight[length - 1] == '.' && Region?.DateEnd.EndsWith('.') == true && BeginsTime(text[end..]))
                    || end < text.Length && Separates(text[end]))
                {
                    i = end - 1;
                    continue;
                }
            }
            tight[length++] = c;
        }
        return TryParseTight(tight[..length], date1904, currentYear, out number, out shape);

        bool Separates(char c) => c is ':' or '.' or '-' or '/' || c == DecimalSeparator;

        bool BeginsTime(ReadOnlySpan<char> rest)
        {
            var next = rest.IndexOf(' ');
            var first = next < 0 ? rest : rest[..next];
            return first.Contains(':') || HalfFirst && IsHalf(first, out _);
        }
    }

    /// <summary>
    /// Reads a date or a time without blanks around its separators. Where the region writes a point between hours and
    /// minutes, that is read like the colon behind a date and beside a word for the half of the day; alone, what is a day
    /// ("10.12") stays one, and what else could only be a month and a year is a time where it can be one ("5.30"). Not
    /// measured.
    /// </summary>
    bool TryParseTight(ReadOnlySpan<char> text, bool date1904, int currentYear, out double number, out EntryShape shape)
    {
        if (Region is { TimeSeparator: not ':' and var point } && !text.Contains(':') && Clock(text, point, out var from, out var length))
        {
            if (length == text.Length && TryParseColons(text, date1904, currentYear, out number, out shape) && (shape != EntryShape.MonthYear || text[^2] > '5'))
                return true;
            Span<char> colons = stackalloc char[text.Length];
            text.CopyTo(colons);
            colons.Slice(from, length).Replace(point, ':');
            return TryParseColons(colons, date1904, currentYear, out number, out shape);
        }
        return TryParseColons(text, date1904, currentYear, out number, out shape);

        // The last word of the text that is no half of the day: one or two digits, then once or twice the sign with two.
        bool Clock(ReadOnlySpan<char> text, char point, out int from, out int length)
        {
            var end = HalfEnd(text, out _) is > 0 and var half ? half - 1 : text.Length;
            from = text[..end].LastIndexOf(' ') + 1;
            length = end - from;
            var word = text.Slice(from, length);
            var hours = word.IndexOf(point);
            if (hours is not (1 or 2))
                return false;
            for (var i = 0; i < word.Length; i++)
            {
                if (!char.IsAsciiDigit(word[i]) && !(word[i] == point && i > 0 && (i - hours) % 3 == 0))
                    return i > hours && word[i] == DecimalSeparator && (i - hours) % 3 == 0;
            }
            return word.Length - hours is 3 or 6;
        }
    }

    bool TryParseColons(ReadOnlySpan<char> text, bool date1904, int currentYear, out double number, out EntryShape shape)
    {
        number = 0;
        shape = EntryShape.None;
        // The time is what holds a colon, or a number before AM or PM; it stands first or last.
        var date = text;
        ReadOnlySpan<char> time = default, half = default;
        var lastBlank = text.LastIndexOf(' ');
        var second = false;
        if (HalfFirst && lastBlank > 0 && text[..lastBlank] is var before && before.LastIndexOf(' ') is var next && IsHalf(before[(next + 1)..], out second))
        {
            // "2026-05-01 오후 2:05"
            half = before[(next + 1)..];
            time = text[(lastBlank + 1)..];
            date = next < 0 ? default : before[..next].TrimEnd(' ');
        }
        else if (HalfFirst && HalfAt(text[(lastBlank + 1)..]) is > 0 and var word)
        {
            half = text.Slice(lastBlank + 1, word);
            IsHalf(half, out second);
            time = text[(lastBlank + 1 + word)..];
            date = lastBlank < 0 ? default : text[..lastBlank].TrimEnd(' ');
        }
        else if (HalfEnd(text, out second) is > 0 and var begins)
        {
            half = text[begins..];
            text = text[..begins].TrimEnd(' ');
            lastBlank = text.LastIndexOf(' ');
            // With AM or PM the last part is the time, colon or not.
            if (lastBlank < 0)
            {
                date = default;
                time = text;
            }
            else
            {
                date = text[..lastBlank].TrimEnd(' ');
                time = text[(lastBlank + 1)..];
            }
        }
        else if (text.Contains(':'))
        {
            var firstBlank = text.IndexOf(' ');
            if (firstBlank < 0)
            {
                date = default;
                time = text;
            }
            else if (text[(lastBlank + 1)..].Contains(':'))
            {
                date = text[..lastBlank].TrimEnd(' ');
                time = text[(lastBlank + 1)..];
            }
            else if (text[..firstBlank].Contains(':'))
            {
                date = text[(firstBlank + 1)..].TrimStart(' ');
                time = text[..firstBlank];
            }
            else
                return false;
        }
        double fraction = 0;
        var clock = EntryShape.None;
        if (time.Length > 0 && !TryParseTime(time, half, second, out fraction, out clock))
            return false;
        if (date.Length == 0)
        {
            number = fraction;
            shape = clock;
            return time.Length > 0;
        }
        if (!TryParseDay(date, date1904, currentYear, out var serial, out var day))
            return false;
        number = serial + fraction;
        // A date with a time has the format of both; with tenths of a second the time's alone, with more than a day's
        // hours or a minute's or second's beyond its range none (measured).
        shape = time.Length == 0 ? day : clock switch
        {
            EntryShape.Tenths => EntryShape.Tenths,
            EntryShape.None or EntryShape.Hours => EntryShape.None,
            _ => EntryShape.DateTime,
        };
        return true;
    }

    /// <summary>
    /// A time: hours, then minutes, then seconds, colons between ("12:", "12:30", "12:30:15"), the seconds with a
    /// fraction ("12:30,5" is minutes and seconds). One of the three may run beyond its range, up to 9999 (25:00 is a
    /// day and an hour); with AM or PM the hour is one of a clock's twelve.
    /// </summary>
    /// <param name="half">The word for a half of the day beside the time, if one stands there, and whether it is the second.</param>
    bool TryParseTime(ReadOnlySpan<char> text, ReadOnlySpan<char> half, bool afternoon, out double fraction, out EntryShape shape)
    {
        fraction = 0;
        shape = EntryShape.None;
        Span<int> parts = stackalloc int[3];
        var (count, thousandths, hasFraction) = (0, 0, false);
        while (true)
        {
            var colon = text.IndexOf(':');
            var part = colon < 0 ? text : text[..colon];
            if (colon < 0 && part.IndexOf(DecimalSeparator) is >= 0 and var point)
            {
                // The last part with a decimal separator: seconds and their fraction, which may be left out ("1:00:00,").
                // The fraction counts in thousandths, a five behind them rounding up ("0:00:00,0005" is a thousandth of a second).
                var behind = part[(point + 1)..];
                if (behind.Length > 15 || behind.ContainsAnyExceptInRange('0', '9'))
                    return false;
                for (var i = 0; i < 3; i++)
                    thousandths = thousandths * 10 + (i < behind.Length ? behind[i] - '0' : 0);
                if (behind.Length > 3 && behind[3] >= '5')
                    thousandths++;
                hasFraction = true;
                part = part[..point];
            }
            if (part.Length == 0)
            {
                // Nothing after the last colon: "12:" is twelve o'clock and "12:30:" half past. Not before AM or PM, and
                // nothing elsewhere is no time.
                if (colon >= 0 || count == 0 || hasFraction || half.Length > 0)
                    return false;
                break;
            }
            if (count == 3 || part.Length > 4 || part.ContainsAnyExceptInRange('0', '9'))
                return false;
            parts[count++] = int.Parse(part, NumberStyles.None, CultureInfo.InvariantCulture);
            if (colon < 0)
                break;
            text = text[(colon + 1)..];
        }
        int hours, minutes, whole;
        if (hasFraction && count == 2)
            (hours, minutes, whole) = (0, parts[0], parts[1]);
        else if (hasFraction && count != 3)
            return false;
        else
            (hours, minutes, whole) = (parts[0], count > 1 ? parts[1] : 0, count > 2 ? parts[2] : 0);
        if ((hours >= 24 ? 1 : 0) + (minutes >= 60 ? 1 : 0) + (whole >= 60 ? 1 : 0) > 1)
            return false;
        if (half.Length > 0)
        {
            if (hours > 12)
                return false;
            hours = hours == 12 ? (afternoon ? 12 : 0) : afternoon ? hours + 12 : hours;
        }
        fraction = (hours * 3600000.0 + minutes * 60000.0 + whole * 1000.0 + thousandths) / 86400000;
        shape = hasFraction ? EntryShape.Tenths
            : half.Length > 0 ? (count == 3 ? EntryShape.TimeHalfSeconds : EntryShape.TimeHalf)
            : minutes >= 60 || whole >= 60 ? EntryShape.None
            : hours >= 24 ? EntryShape.Hours
            : count == 3 ? EntryShape.TimeSeconds : EntryShape.Time;
        return true;
    }

    /// <summary>A date without a time, and the format it brings; behind a whole date what ends one in the region ("2026. 05. 01.", "1.5.2026 г.").</summary>
    bool TryParseDay(ReadOnlySpan<char> text, bool date1904, int currentYear, out double serial, out EntryShape shape)
    {
        if (TryParseParts(text, date1904, currentYear, out serial, out shape))
            return true;
        return Region is { DateEnd: { Length: > 0 } end } && text.EndsWith(end.AsSpan().Trim(' '), StringComparison.OrdinalIgnoreCase)
               && TryParseParts(text[..^end.AsSpan().Trim(' ').Length].TrimEnd(' '), date1904, currentYear, out serial, out shape)
               && shape is EntryShape.Date or EntryShape.DayMonthYear;
    }

    bool TryParseParts(ReadOnlySpan<char> text, bool date1904, int currentYear, out double serial, out EntryShape shape)
    {
        serial = 0;
        shape = EntryShape.None;
        // The parts: numbers and at most one word, with a point, a hyphen, a slash or blanks between them.
        Span<Range> places = stackalloc Range[3];
        var (count, word, month, i, comma) = (0, -1, 0, 0, false);
        var points = Words.DateSeparator == '.';
        while (i < text.Length)
        {
            var start = i;
            if (word < 0 && MonthAt(text[i..], out var length) is > 0 and var named)
            {
                i += length;
                (month, word) = (named, count);
            }
            else if (char.IsAsciiDigit(text[i]))
            {
                while (i < text.Length && char.IsAsciiDigit(text[i]))
                    i++;
            }
            else if (char.IsLetter(text[i]))
            {
                if (word >= 0)
                    return false;
                while (i < text.Length && IsWord(text[i]))
                    i++;
                word = count;
            }
            else
                return false;
            if (count == 3)
                return false;
            places[count++] = start..i;
            if (i == text.Length)
                break;
            // Between two parts: one separator. Around a month's name a point may stand with blanks after it; numbers alone take no blanks.
            var separator = text[i];
            // In English the year after a month's name and a day follows a comma and a blank, blanks before the comma
            // too: "May 1, 2026" (measured: "May 1 2026", "May 1,2026", "1 May, 2026" and "Jan-1-2026" are no dates).
            var after = i;
            while (after < text.Length && text[after] == ' ')
                after++;
            if (after < text.Length && text[after] == ',')
            {
                if (DayFirst || word != 0 || count != 2 || after + 1 >= text.Length || text[after + 1] != ' ')
                    return false;
                i = after + 1;
                while (i < text.Length && text[i] == ' ')
                    i++;
                if (i == text.Length)
                    return false;
                comma = true;
                continue;
            }
            // A point separates the parts of a date only where the culture writes dates with points ("1.5.2026" is text in English).
            if (separator is '-' or '/' || separator == '.' && points)
            {
                i++;
                if (separator == '.' && i < text.Length && text[i] == ' ' && (word >= 0 || NextIsWord(text[i..])))
                {
                    while (i < text.Length && text[i] == ' ')
                        i++;
                }
            }
            else if (separator == ' ' && (word >= 0 || NextIsWord(text[i..])))
            {
                while (i < text.Length && text[i] == ' ')
                    i++;
            }
            else if (char.IsLetter(separator) ? char.IsAsciiDigit(text[start]) : char.IsAsciiDigit(separator) && word == count - 1)
            {
                // A number and a month's name need nothing between them: "1Feb2026".
                continue;
            }
            else
                return false;
            if (i == text.Length)
            {
                // A separator at the end: only the point after a month's short name ("1. Jan.").
                if (!(separator == '.' && word == count - 1))
                    return false;
            }
        }
        if (word >= 0)
        {
            if (month == 0 && (month = Month(text[places[word]])) == 0)
                return false;
            if (count == 2 && word == 1)
            {
                // Day and month: of this year.
                shape = EntryShape.DayMonth;
                return Small(text[places[0]], out var day) && Day(currentYear, month, day, date1904, out serial);
            }
            if (count == 2 && word == 0)
            {
                // Month and a number: in German the year ("Jan 20" is January 2020); in English the day where it can be one.
                if (!DayFirst && Small(text[places[1]], out var day) && Day(currentYear, month, day, date1904, out serial))
                {
                    shape = EntryShape.DayMonth;
                    return true;
                }
                shape = EntryShape.MonthYear;
                return Year(text[places[1]], out var year) && Day(year, month, 1, date1904, out serial);
            }
            shape = EntryShape.DayMonthYear;
            if (count == 3 && word == 1)
                return Small(text[places[0]], out var day) && Year(text[places[2]], out var year) && Day(year, month, day, date1904, out serial);
            if (count == 3 && word == 0 && !DayFirst)
                return comma && Small(text[places[1]], out var day) && Year(text[places[2]], out var year) && Day(year, month, day, date1904, out serial);
            return false;
        }
        if (count == 3)
        {
            var first = text[places[0]];
            var second = text[places[1]];
            var third = text[places[2]];
            shape = EntryShape.Date;
            if (first.Length == 4 || YearFirst && third.Length <= 2)
                return Year(first, out var y) && Small(second, out var m) && Small(third, out var d) && Day(y, m, d, date1904, out serial);
            if (!Small(first, out var a) || !Small(second, out var b) || !Year(third, out var year))
                return false;
            return DayFirst ? Day(year, b, a, date1904, out serial) : Day(year, a, b, date1904, out serial);
        }
        if (count == 2)
        {
            var first = text[places[0]];
            var second = text[places[1]];
            // Day and month of this year; if they are none, month and year.
            shape = EntryShape.DayMonth;
            if (Small(first, out var a) && Small(second, out var b)
                && (DayFirst ? Day(currentYear, b, a, date1904, out serial) : Day(currentYear, a, b, date1904, out serial)))
                return true;
            // A year written as nothing but zeros is none where the day comes first ("1.00" is no date in German, "Jan 00"
            // is January 2000, and so is "1/0" in English).
            shape = EntryShape.MonthYear;
            return (!DayFirst || second.ContainsAnyExcept('0')) && Small(first, out month) && Year(second, out var year) && Day(year, month, 1, date1904, out serial);
        }
        return false;

        static bool NextIsWord(ReadOnlySpan<char> rest)
        {
            rest = rest.TrimStart(' ');
            return rest.Length > 0 && char.IsLetter(rest[0]);
        }
    }
}
