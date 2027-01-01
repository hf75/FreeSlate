using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace FreeSlate.Pptx;

/// <summary>
/// The date and time fields of slides (catalog: text.fields) as PowerPoint writes them in the language of their text. datetime1 to
/// datetime13 name the entries of its list of formats in that language: most languages have one and the same list, filled with the patterns
/// Windows has for the region, the others one of their own, and where a language has fewer entries the field keeps its saved text. Measured
/// with PowerPoint 365 under German regional settings, whose saved files hold what it shows: all kinds in 79 languages. What else stands
/// behind "datetime" is a picture of a date as Word's fields have them: datetime'Jan'yy, as some add-ins write it.
/// </summary>
static partial class SlideDates
{
    /// <summary>
    /// Where a region or a language has other entries than the common list: kind and pattern, nothing behind the colon where it has none.
    /// Before a pattern stands the calendar it goes by, and the digits: {H} Hijri, {E} Hebrew, {I} India's, {B} Buddhist, {K} the years of
    /// Dangun, {J} those of Japan's emperors; {S} are the patterns and names of the system, which PowerPoint takes in languages of East Asia
    /// it is not set up for.
    /// </summary>
    static readonly Dictionary<string, string> Own = new(StringComparer.OrdinalIgnoreCase)
    {
        ["en-GB"] = "3:d MMMM, yyyy",
        ["en-AU"] = "3:d MMMM, yyyy",
        ["en"] = "3:d MMMM yyyy",
        ["de"] = "5:yy-MM-dd",
        ["es"] = "6:MMMM 'de' yyyy",
        ["it"] = "3:MMM. ’yy|5:d-MM.-yy|6:MMMM ’yy",
        ["nl"] = "6:MMMM ’yy",
        ["cs"] = "6:MMMM ’yy",
        ["pt"] = "6:MMMM 'de' yy",
        ["ca"] = "6:MMMM 'de' yy",
        ["gl"] = "6:MMMM 'de' yy",
        ["eu"] = "6:yy'(e)ko' MMMM",
        ["lv"] = "6:yy MMMM",
        ["kk"] = "6:yy MMMM",
        ["lt"] = "6:yy 'm.' MMMM",
        ["bg"] = "6:MMMM yy г",
        ["uk"] = "6:MMMM yy р",
        ["hu"] = "3:’yy MMM|6:’yy MMMM|12:tt h:mm|13:tt h:mm:ss",
        ["nb"] = "3:yyyy.MM.dd|5:d. MMM. yyyy|7:d. MMM.",
        ["da"] = "2:d. MMMM yyyy|3:dd.MM.yyyy|4:yy-MM-dd|5:MMMM yyyy|6:d.M.yyyy|7:dd/MM yyyy",
        ["sv"] = "2:dddd 'den' d MMMM yyyy|3:yy-MM-dd|4:d MMMM yyyy|5:d MMM -yy|6:MMMM yyyy|7:'den' d MMMM yyyy|9:yy-MM-dd HH:mm|12:h.mm tt|13:h.mm",
        ["vi"] = "3:dd MMMM yyyy|4:dd/MM/yy|6:d-MMMM-yy|10:h:mm tt|11:h:mm:ss tt|12:HH:mm|13:HH:mm:ss",
        ["ja"] = "0:{S}|2:{S}|3:{J}gy年M月d日|4:yyyy年M月d日|5:|6:|7:{J一}gy年M月d日|8:yy/M/d H時mm分|9:|10:|12:{S}|13:H時mm分s秒",
        ["zh-CN"] = "0:{S}|2:yyyy年M月d日|3:|4:|5:|6:|7:|8:|9:|11:HH:mm:ss|12:ttH时mm分|13:ttH时mm分s秒",
        ["zh-TW"] = "0:{S}|2:yyyy年M月d日|3:|4:|5:|6:|7:|8:|9:|11:HH:mm:ss|12:{S}|13:",
        ["zh"] = "0:{S}|2:yyyy年M月d日|3:|4:|5:|6:|7:|8:|9:|11:|12:{S}|13:",
        ["ko"] = "0:{S}|2:yyyy년 M월 d일 dddd|3:|4:|5:|6:|7:{K}단기 yyyy년 M월|8:{S}|9:|12:tt h시 mm분|13:tt h시 mm분 s초",
        ["th"] = "0:{B}dd/MM/yy|2:{B}วันddddที่ d MMMM พ.ศ. yyyy|3:{B}d MMMM yyyy|4:{B}dd MMM yy|5:{B}MMMM yy|6:{B}dd/MM/yy HH:mm น.|7:{B}dd/MM/yy HH:mm:ss น.|"
            + "8:{B๐}dd/MM/yy|9:{B๐}วันddddที่ d MMMM พ.ศ. yyyy|10:{B๐}d MMMM yyyy|11:{B๐}d MMM yy|12:{B๐}dd/MM/yy HH:mm น.|13:{B๐}dd/MM/yyyy HH:mm:ss น.",
        ["ar"] = "0:{H}dd/MM/yyyy|2:{H}dddd، dd MMMM، yyyy|3:{H}dd MMMM، yyyy|4:{H}dd/MM/yy|5:{H}yyyy-MM-dd|6:{H}dd-MMMM-yy|7:{H}dd MMMM yyyy|"
            + "8:dd MMMM، yy|9:d MMMM yyyy|10:dddd، dd MMMM، yyyy|11:MMMM-yy|12:dd/MM/yyyy hh:mm tt|13:d-MMMM-yy",
        ["fa"] = "0:{H}dd/MM/yyyy|2:{H}dddd، dd MMMM yyyy|3:{H}dd MMMM yyyy|4:{H}dd/MM/yy|5:{H}yyyy-MM-dd|6:{H}dd-MMMM-yy|7:{H}dd،MM،yy|"
            + "8:dd MMMM yy|9:dd،MM،yy|10:dddd، dd MMMM yyyy|11:MMMM-yy|12:dd/MM/yyyy hh:mm tt|13:d-MMMM-yy",
        ["ur"] = "0:{H}dd/MM/yyyy|2:{H}dddd، dd MMMM، yyyy|3:{H}dd MMMM، yyyy|4:{H}dd/MM/yy|5:{H}yyyy-MM-dd|6:{H}dd-MMMM-yy|7:{H}dd،MM،yy|"
            + "8:dd MMMM، yy|9:dd،MM،yy|10:dddd، dd MMMM، yyyy|11:MMMM-yy|12:dd/MM/yyyy h:mm tt|13:d-MMMM-yy",
        ["he"] = "0:{E}d/MMMM/yyyy|2:{E}dddd d MMMM yyyy|3:{E}d MMMM yyyy|4:{E}d.MMMM.yyyy|5:{E}d/MMMM/yyyy HH:mm|6:{E}d-MMMM-yyyy|7:{E}d/MMMM/yyyy HH:mm:ss|"
            + "8:dd MMMM yy|9:d MMMM, yyyy|10:MMMM yy|11:dddd dd MMMM yyyy|12:dd/MM/yyyy HH:mm|13:dd.MM.yyyy",
        ["hi"] = "0:{I}dddd, d MMMM yyyy|2:{I}d MMMM yyyy|3:{I०}dd/MM/yyyy|4:{I}d-MMMM-yyyy|5:{I०}d MMMM. yyyy|6:{I०}dd/MM/yy h:mm|7:{G०}h:mm tt|"
            + "8:{G०}dd/MM/yy|9:dddd, d MMMM yyyy|10:d-MMMM-yyyy|11:{G०}MMMM-yy|12:{G०}dd/MM/yy h:mm|13:{G०}h:mm:ss tt",
    };

    /// <summary>The entry of the list a type of a date names ("datetime5"), 0 for the short date; null where a picture of its own stands there.</summary>
    public static int? Listed(string type) => type["datetime".Length..] is var entry && entry is "" or "FigureOut" or "1" ? 0
        : int.TryParse(entry, NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number is > 1 and <= 13 && entry[0] != '0' ? number : null;

    /// <summary>What a field of a type ("datetime5") shows in a language at a time; null where it keeps its saved text.</summary>
    public static string? Text(string type, string? language, DateTime time, CultureInfo system)
    {
        if (OfficeDates.Of(language) is not { } names)
            (names, language) = (OfficeDates.Of("en-US")!, "en-US");
        // A language without a region is that of the region its patterns are from; what the list does not know, such as the date of an
        // outline's page, shows the short date.
        var (kind, pictured) = (Listed(type) ?? 0, Listed(type) == null);
        var plain = language!.Split('-', '_')[0];
        var pattern = Entry(language, kind) ?? Entry(plain is "no" ? "nb" : plain, kind) ?? Common(kind, names);
        if (pattern.StartsWith("{S}", StringComparison.Ordinal))
            (names, pattern) = (OfficeDates.Of(system.Name) ?? system.DateTimeFormat, Common(kind, OfficeDates.Of(system.Name) ?? system.DateTimeFormat));
        if (pictured)
            pattern = Picture(type["datetime".Length..]) ?? "";
        return pattern.Length == 0 ? null : Write(pattern, names, language, time);
    }

    /// <summary>
    /// The pattern of a picture: D, Y and S say what d, y and s do, a letter repeated more often than it has forms begins anew, and what has no
    /// meaning is shown, quotes and backslashes too; 'words' stand between apostrophes. Null where the saved text stays: a word without an end,
    /// three letters for a year, and the letters for the years, months, days and hours of East Asia (measured with PowerPoint on 130 pictures).
    /// </summary>
    static string? Picture(string picture)
    {
        var pattern = new StringBuilder();
        for (var i = 0; i < picture.Length; i++)
        {
            var c = picture[i];
            if (c == '\'')
            {
                if (picture.IndexOf('\'', i + 1) is var end && end < 0)
                    return null;
                pattern.Append(picture, i, end - i + 1);
                i = end;
                continue;
            }
            if (picture.AsSpan(i).StartsWith("am/pm", StringComparison.OrdinalIgnoreCase) || picture.AsSpan(i).StartsWith("a/p", StringComparison.Ordinal))
            {
                i += picture[i + 1] == '/' ? 2 : 4;
                pattern.Append("tt");
                continue;
            }
            var (letter, most) = c switch
            {
                'd' or 'D' => ('d', 4), 'M' => ('M', 4), 'y' or 'Y' => ('y', 4), 'h' or 'H' or 'm' => (c, 2), 's' or 'S' => ('s', 2), _ => (default(char), 1),
            };
            if (letter == 0)
            {
                if (c is 'A' or 'b' or 'B' or 'e' or 'E' or 'g' or 'G' or 'n' or 'N' or 'O' or 'r' or 'R' || picture.AsSpan(i).StartsWith("aa", StringComparison.Ordinal))
                    return null;
                (c == ' ' ? pattern : pattern.Append('\\')).Append(c);
                continue;
            }
            var count = 1;
            while (count < most && i + 1 < picture.Length && (picture[i + 1] == c || letter is 'd' or 'y' or 's' && char.ToLowerInvariant(picture[i + 1]) == letter))
                (count, i) = (count + 1, i + 1);
            if (letter == 'y' && count == 3)
                return null;
            pattern.Append(letter, letter == 'y' && count == 1 ? 2 : count);
            // One more of the same letter is a part of its own.
            if (i + 1 < picture.Length && char.ToLowerInvariant(picture[i + 1]) == char.ToLowerInvariant(c))
                pattern.Append("''");
        }
        return pattern.ToString() is var written && written.Replace("''", "", StringComparison.Ordinal).Length == 0 ? null : written;
    }

    static string? Entry(string language, int kind) => Own.TryGetValue(language, out var list)
        && list.Split('|').FirstOrDefault(e => e.StartsWith(kind + ":", StringComparison.Ordinal)) is { } entry ? entry[(entry.IndexOf(':') + 1)..] : null;

    /// <summary>The common list, with the patterns of a region.</summary>
    static string Common(int kind, DateTimeFormatInfo region)
    {
        var (date, spoken, point) = (region.ShortDatePattern, region.LongDatePattern, region.ShortTimePattern.Contains('.') ? "." : ":");
        return kind switch
        {
            // Windows leaves the name of the day out of some long dates; PowerPoint does not.
            2 => spoken.Contains("dddd", StringComparison.Ordinal) ? spoken : "dddd, " + spoken,
            3 => Otherwise(date),
            4 => DayName().Replace(spoken, ""),
            5 => date.StartsWith('y') ? "yy-MMM-d" : "d-MMM-yy",
            6 => "MMMM yy",
            7 => "MMM-yy",
            8 => date + " " + region.ShortTimePattern,
            9 => date + " " + region.LongTimePattern,
            10 => $"HH{point}mm",
            11 => $"HH{point}mm{point}ss",
            12 => $"h{point}mm tt",
            13 => $"h{point}mm{point}ss tt",
            _ => date,
        };
    }

    /// <summary>
    /// The short date with the other sign between its numbers (points for strokes, strokes for everything else), no words and nothing at its
    /// end, and the year with two digits where it has four, with four where it has two.
    /// </summary>
    static string Otherwise(string date)
    {
        var sign = date.Contains('/') ? "." : "/";
        date = Between().Replace(Words().Replace(date, "").Trim().TrimEnd('.'), sign);
        return date.Contains("yyyy", StringComparison.Ordinal) ? date.Replace("yyyy", "yy") : date.Replace("yy", "yyyy");
    }

    [GeneratedRegex("^dddd,? ?|,? ?dddd$")]
    private static partial Regex DayName();

    [GeneratedRegex("'[^']*'")]
    private static partial Regex Words();

    [GeneratedRegex(@"[-./]\s*")]
    private static partial Regex Between();

    [GeneratedRegex(@"'(?<word>[^']*)'|\\(?<word>.)|y+|M+|d+|H+|h+|m+|s+|tt|g")]
    private static partial Regex Parts();

    static string Write(string pattern, DateTimeFormatInfo names, string language, DateTime time)
    {
        var (calendar, digits) = ('G', ' ');
        if (pattern[0] == '{')
        {
            (calendar, digits) = (pattern[1], pattern[2] == '}' ? ' ' : pattern[2]);
            pattern = pattern[(pattern.IndexOf('}') + 1)..];
        }
        var (year, month, day) = (time.Year, time.Month, time.Day);
        IReadOnlyList<string> months = names.MonthNames;
        switch (calendar)
        {
            case 'H':
                var hijri = new HijriCalendar();
                (year, month, day) = (hijri.GetYear(time), hijri.GetMonth(time), hijri.GetDayOfMonth(time));
                months = OfficeDates.HijriMonths;
                break;
            case 'E':
                var hebrew = new HebrewCalendar();
                (year, month, day) = (hebrew.GetYear(time), hebrew.GetMonth(time), hebrew.GetDayOfMonth(time));
                months = OfficeDates.HebrewMonths(hebrew.IsLeapYear(year));
                break;
            case 'I':
                // The year begins on 22 March, in leap years a day before with a first month that is a day longer; five of 31 days and six of 30 follow.
                var begins = Spring(time.Year) <= time.Date ? Spring(time.Year) : Spring(time.Year - 1);
                (year, month, day) = (begins.Year - 78, 1, (time.Date - begins).Days + 1);
                for (int length; day > (length = month == 1 ? DateTime.IsLeapYear(begins.Year) ? 31 : 30 : month < 7 ? 31 : 30); day -= length)
                    month++;
                months = OfficeDates.IndianMonths;
                break;
            case 'B': year += 543; break;
            case 'K': year += 2333; break;
        }
        var era = "";
        if (calendar == 'J')
            (era, year) = time >= new DateTime(2019, 5, 1) ? ("令和", year - 2018) : time >= new DateTime(1989, 1, 8) ? ("平成", year - 1988) : ("昭和", year - 1925);
        // A month beside the number of a day stands in the case for it.
        var dated = Parts().Matches(pattern).Any(m => m.Value is "d" or "dd");
        if (dated && calendar is not ('H' or 'E' or 'I'))
            months = names.MonthGenitiveNames;
        return Parts().Replace(pattern, part => part.Groups["word"].Success ? part.Groups["word"].Value : part.Value switch
        {
            "g" => era,
            "yy" when calendar != 'J' => Number(year % 100, 2),
            ['y', ..] => Number(year, 1),
            ['M', 'M', 'M', 'M', ..] => months[month - 1],
            "MMM" => language.StartsWith("fi", StringComparison.OrdinalIgnoreCase) ? months[month - 1][..^2] : names.AbbreviatedMonthNames[month - 1],
            ['M', ..] => Number(month, part.Length),
            ['d', 'd', 'd', 'd', ..] => names.DayNames[(int)time.DayOfWeek],
            "ddd" => names.AbbreviatedDayNames[(int)time.DayOfWeek],
            "d" when OfficeDates.First(language, day) && pattern.AsSpan(part.Index + 1).StartsWith(" MMMM") => "1er",
            ['d', ..] => Number(day, part.Length),
            ['H', ..] => Number(time.Hour, part.Length),
            ['h', ..] => Number(time.Hour % 12 == 0 ? 12 : time.Hour % 12, part.Length),
            ['m', ..] => Number(time.Minute, part.Length),
            ['s', ..] => Number(time.Second, part.Length),
            _ => time.Hour < 12 ? names.AMDesignator : names.PMDesignator,
        });

        static DateTime Spring(int year) => new(year, 3, DateTime.IsLeapYear(year) ? 21 : 22);

        string Number(int value, int least)
        {
            // Days and years of the Hebrew calendar are written with letters, not the time beside them.
            if (calendar == 'E' && value == year || calendar == 'E' && value == day && least == 1)
                return Lettered(value % 1000);
            if (digits == '一')
                return Spoken(value);
            var number = value.ToString(CultureInfo.InvariantCulture).PadLeft(least, '0');
            return digits == ' ' ? number : string.Concat(number.Select(c => (char)(digits + c - '0')));
        }

        // 1 to 999 in Hebrew letters: the greatest first, 15 and 16 as 9 + 6 and 9 + 7; the last of several stands behind two strokes, a
        // single one before one.
        static string Lettered(int value)
        {
            var text = new StringBuilder();
            foreach (var (letter, worth) in (ReadOnlySpan<(char, int)>)[('ת', 400), ('ש', 300), ('ר', 200), ('ק', 100), ('צ', 90), ('פ', 80), ('ע', 70), ('ס', 60), ('נ', 50),
                ('מ', 40), ('ל', 30), ('כ', 20), ('י', 10), ('ט', 9), ('ח', 8), ('ז', 7), ('ו', 6), ('ה', 5), ('ד', 4), ('ג', 3), ('ב', 2), ('א', 1)])
                for (; value >= worth && !(worth == 10 && value is 15 or 16); value -= worth)
                    text.Append(letter);
            return text.Length == 1 ? text.Append('\'').ToString() : text.Insert(text.Length - 1, '"').ToString();
        }

        // 1 to 99 in the characters of China and Japan: 九, 十, 二十三.
        static string Spoken(int value)
        {
            const string ones = "〇一二三四五六七八九";
            var (ten, one) = (value / 10 % 10, value % 10);
            return (ten > 1 ? ones[ten].ToString() : "") + (ten > 0 ? "十" : "") + (one > 0 || value == 0 ? ones[one].ToString() : "");
        }
    }
}
