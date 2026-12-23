using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Formats;

/// <summary>A day as a calendar counts it.</summary>
/// <param name="Month">The month's number: in a year with a month more, those behind it count on (the Hebrew Adar II is the 7th).</param>
/// <param name="Leap">Whether the year has a month more than others.</param>
readonly record struct CalendarDay(int Year, int Month, int Day, bool Leap = false);

/// <summary>
/// The calendars a format code can show a date in: the byte before the language in a tag's number ([$-60401] is the
/// Hijri calendar, [$-107041E] that of Buddha), and B2 at a code's beginning. Which number is which calendar and what it
/// shows is measured from Excel 16; the calendars themselves are calculated after their own rules.
/// </summary>
static class Calendars
{
    /// <summary>The calendars that count the days of the common one, by their numbers.</summary>
    public const int English = 2, Japanese = 3, Taiwan = 4, Korean = 5, Hijri = 6, Thai = 7, Hebrew = 8, French = 9,
        Levant = 0xA, Arabic = 0xB, ArabicFrench = 0xC, Saka = 0x10, Persian = 0x16, UmAlQura = 0x17;

    /// <summary>Whether a calendar has days of its own, and none for the 29th of February 1900, which Excel alone has.</summary>
    public static bool HasOwnDays(int calendar) => calendar is Hijri or Hebrew or 0xE or 0xF or Saka or 0x11 or 0x12 or 0x13 or Persian or UmAlQura;

    /// <summary>Whether a calendar refuses the 29th of February 1900: those with days of their own and the French and Arabic forms of the common one (measured).</summary>
    public static bool RefusesLeapDay(int calendar) => HasOwnDays(calendar) || calendar is French or Levant or Arabic or ArabicFrench;

    /// <summary>A day in one of the calendars with days of their own; null where the calendar does not reach it.</summary>
    public static CalendarDay? Find(int calendar, DateTime day)
    {
        try
        {
            return calendar switch
            {
                Hijri => InHijri(day),
                // The calendar of Mecca follows tables, which end; Excel counts on by the rule of the other.
                UmAlQura => day < MeccaFrom || day > MeccaTo ? InHijri(day) : new(mecca.GetYear(day), mecca.GetMonth(day), mecca.GetDayOfMonth(day)),
                Hebrew => InHebrew(day),
                Saka => InSaka(day),
                Persian => new(persian.GetYear(day), persian.GetMonth(day), persian.GetDayOfMonth(day)),
                // The East Asian calendars of the moon as Japan, China and Korea have them, which differ by the hour of
                // the new moon; where Japan's table ends China's goes on. Excel's own days are half a month off before
                // 1960 and after 2050 (measured: "[$-E0411]d/m" shows the 4th of April 1911 as the 21st of the second
                // month, which was the 6th of the third), which is not repeated here.
                0xE or 0x13 => InMoons(day < japan.Value.MinSupportedDateTime || day > japan.Value.MaxSupportedDateTime ? china.Value : japan.Value, day),
                0xF or 0x11 => InMoons(china.Value, day),
                0x12 => InMoons(korea.Value, day),
                _ => null,
            };
        }
        catch (ArgumentOutOfRangeException)
        {
            return null;
        }
    }

    static readonly UmAlQuraCalendar mecca = new();
    /// <summary>What Excel has tables for: the end of the year 1450, though .NET's go on for fifty years (measured by a date in every month until 2064).</summary>
    static readonly DateTime MeccaFrom = mecca.MinSupportedDateTime, MeccaTo = new(2029, 5, 13);
    static readonly PersianCalendar persian = new();
    static readonly Lazy<EastAsianLunisolarCalendar> japan = new(() => new JapaneseLunisolarCalendar()), china = new(() => new ChineseLunisolarCalendar()), korea = new(() => new KoreanLunisolarCalendar());

    /// <summary>The days since the first of January of the year 1.</summary>
    static int Count(DateTime day) => (int)(day.Ticks / TimeSpan.TicksPerDay);

    /// <summary>
    /// The calendar of the Hijra by its rule: months of 30 and 29 days in turn, and in cycles of 30 years eleven with a
    /// day more at the end: the 2nd, 5th, 7th, 10th, 13th, 15th, 18th, 21st, 24th, 26th and 29th (measured: the 16th,
    /// which others count for the 15th, begins a day later in 1456 and 1486). Its first day is the 15th of July 622 of
    /// the Julian calendar, as astronomers count, which is the 18th of the common one (measured).
    /// </summary>
    static CalendarDay InHijri(DateTime day)
    {
        var days = Count(day) - Count(new DateTime(622, 7, 18));
        var (cycles, rest) = Math.DivRem(days, 10631);
        // The year whose first day is the last not behind the day.
        var year = 1;
        while (year < 30 && Before(year + 1) <= rest)
            year++;
        rest -= Before(year);
        var month = Math.Min(12, rest * 2 / 59 + 1);
        return new(cycles * 30 + year, month, rest - (29 * (month - 1) + month / 2) + 1);

        static int Before(int year) => 354 * (year - 1) + (11 * (year - 1) + 15) / 30;
    }

    /// <summary>
    /// The Hebrew calendar by its rules: the year begins with the new moon of Tishrei, reckoned from the first one on by
    /// months of 29 days, 12 hours and 793 parts of 1080, and put off by a day or two where it falls on a Sunday,
    /// Wednesday or Friday, after noon, or where a year would get a length none has; 7 of 19 years have a month more.
    /// </summary>
    static CalendarDay InHebrew(DateTime day)
    {
        // The first day of Tishrei of the year 1, the 7th of October 3761 BC of the Julian calendar, has the number 1.
        var days = Count(day) + 1373429;
        var year = (int)(days / 365.2468) + 2;
        while (NewYear(year) > days)
            year--;
        var rest = days - NewYear(year);
        var length = NewYear(year + 1) - NewYear(year);
        var leap = Leap(year);
        // Heshvan has a day more in a year of 355 or 385 days, Kislev one less in one of 353 or 383.
        var month = 1;
        while (true)
        {
            var name = leap || month < 6 ? month : month + 1;
            var count = name switch
            {
                2 => length % 10 == 5 ? 30 : 29,
                3 => length % 10 == 3 ? 29 : 30,
                // The month that comes in is Adar I with 30 days; the other Adar has 29.
                6 => 30,
                _ => name is 1 or 5 or 8 or 10 or 12 ? 30 : 29,
            };
            if (rest < count)
                return new(year, month, rest + 1, leap);
            rest -= count;
            month++;
        }

        static bool Leap(int year) => (7 * year + 1) % 19 < 7;

        static int NewYear(int year)
        {
            var months = (235L * year - 234) / 19;
            // The parts since the beginning of the first new moon's day, a Monday, 5 hours and 204 parts into it.
            var parts = 5 * 1080 + 204 + months * (12 * 1080 + 793);
            var day = 1 + 29 * months + parts / 25920;
            var rest = parts % 25920;
            // After noon; a Tuesday at 9 hours and 204 parts in a common year; a Monday at 15 hours and 589 parts after a longer one.
            if (rest >= 19440 || day % 7 == 2 && rest >= 9924 && !Leap(year) || day % 7 == 1 && rest >= 16789 && Leap(year - 1))
                day++;
            // Never a Sunday, a Wednesday or a Friday.
            return (int)(day % 7 is 0 or 3 or 5 ? day + 1 : day);
        }
    }

    /// <summary>
    /// The national calendar of India: the year begins on the 22nd of March, on the 21st in a leap year of the common
    /// calendar; its first month has 30 days, 31 in such a year, the next five have 31 and the others 30.
    /// </summary>
    static CalendarDay InSaka(DateTime day)
    {
        var year = day.Year;
        var start = Start(year);
        if (day < start)
            start = Start(--year);
        var days = (day - start).Days;
        var first = DateTime.IsLeapYear(year) ? 31 : 30;
        if (days < first)
            return new(year - 78, 1, days + 1);
        days -= first;
        return days < 5 * 31 ? new(year - 78, days / 31 + 2, days % 31 + 1) : new(year - 78, (days - 155) / 30 + 7, (days - 155) % 30 + 1);

        static DateTime Start(int year) => new(year, 3, DateTime.IsLeapYear(year) ? 21 : 22);
    }

    static CalendarDay InMoons(EastAsianLunisolarCalendar calendar, DateTime day)
    {
        // The year by the common count: it begins between the 20th of January and the 21st of February.
        var month = calendar.GetMonth(day);
        return new(day.Month <= 2 && month >= 11 ? day.Year - 1 : day.Year, month, calendar.GetDayOfMonth(day));
    }

    /// <summary>The names of a calendar in a language, and in all the others under the language 0.</summary>
    static readonly Lazy<Dictionary<(int Calendar, int Language), DateNames>> names = new(() =>
    {
        var found = new Dictionary<(int, int), DateNames>();
        using var stream = typeof(Calendars).Assembly.GetManifestResourceStream("xlsx-calendars.txt") ?? throw new InvalidOperationException("The engine was built without its names of months.");
        using var reader = new StreamReader(stream, Encoding.UTF8);
        while (reader.ReadLine() is { } line)
        {
            if (line.Length == 0 || line[0] == '#')
                continue;
            var parts = line.Split('\t');
            var months = parts[2].Split('|');
            var days = parts.Length > 3 && parts[3].Length > 0 ? parts[3].Split('|') : [];
            var read = new DateNames(months, months, days, parts.Length > 4 ? parts[4].Split('|') : days);
            foreach (var language in parts[1].Split(' '))
                found[(int.Parse(parts[0], NumberStyles.HexNumber, CultureInfo.InvariantCulture), int.Parse(language, NumberStyles.HexNumber, CultureInfo.InvariantCulture))] = read;
        }
        return found;
    });

    /// <summary>
    /// The names a section shows in a calendar (measured). The French, English, Thai and Arabic calendars speak their
    /// language whatever the tag says; the era calendars of Japan and Korea speak theirs beside it and else the user's; those
    /// with months of their own have names for them where the tag has a language, and show the user's by the months'
    /// numbers where it has none (but the Hijri calendars, which are Arabic then).
    /// </summary>
    /// <param name="language">The tag's language, 0 for none.</param>
    /// <param name="own">The names of that language, or the user's.</param>
    public static DateNames Names(int calendar, int language, DateNames own, DateNames user)
    {
        switch (calendar)
        {
            case English:
                return With(DateNames.English, own);
            case French:
                return With(LanguageDates.Of(0x40C)!, own);
            case Levant:
                return With(LanguageDates.Of(0x801)!, own);
            case Arabic or ArabicFrench:
                return With(LanguageDates.Of(0x401)!, own);
            case Thai:
                return With(LanguageDates.Of(0x41E)!, own);
            case Japanese:
                return language == 0x411 ? own : With(user, own);
            case Korean:
                return language == 0x412 ? own : With(user, own);
            case Taiwan:
                return language == 0 ? own : With(LanguageDates.Of(0x404)!, own);
            case 0 or 1:
                return own;
        }
        if (language == 0 && calendar is not (Hijri or UmAlQura))
            return own;
        var table = names.Value;
        // The two Hijri calendars have the same names, and so have the two of China's moon.
        var key = calendar == UmAlQura ? Hijri : calendar == 0x11 ? 0xF : calendar;
        if (language == 0)
        {
            language = 0x401;
            own = With(LanguageDates.Of(0x401)!, own);
        }
        // The second number of China's calendar has the names of the mainland for all.
        if (calendar == 0x11)
            language = 0;
        // The language with its country, the language alone, and what stands for all the others; the user's names in
        // the calendars of the moon Excel has none for.
        if (!table.TryGetValue((key, language), out var found) && !table.TryGetValue((key, language & 0x3FF), out found) && !table.TryGetValue((key, 0), out found))
            return With(user, own);
        return found.Days.Length > 0 ? With(found, own) : new DateNames(found.Months, found.Months, own.Days, own.ShortDays, own.Am, own.Pm);

        // The halves of the day stay those of the tag's language.
        static DateNames With(DateNames names, DateNames own) => new(names.Months, names.ShortMonths, names.Days, names.ShortDays, own.Am, own.Pm);
    }

    /// <summary>
    /// The place of a month's name among a calendar's: the Hebrew ones are fourteen, with Adar, Adar I and Adar II from
    /// the sixth on; a thirteenth month of the calendars of the moon is a twelfth once more beside a language, and has no
    /// name without one (measured).
    /// </summary>
    public static int NameOf(in CalendarDay day, DateNames names, int language) =>
        names.Months.Length != 14 ? (language != 0 ? Math.Min(day.Month, 12) : day.Month) - 1 : day.Month < 6 || !day.Leap && day.Month == 6 ? day.Month - 1 : day.Leap ? day.Month : day.Month + 1;

    /// <summary>
    /// The era of a day in Japan: its letter, its sign, its name, and the year of the era. Meiji is counted for all days
    /// before the 30th of July 1912.
    /// </summary>
    public static (char Letter, string Name, int Year) Era(int year, int month, int day)
    {
        var date = (year, month, day);
        if (date.CompareTo((2019, 5, 1)) >= 0)
            return ('R', "令和", year - 2018);
        if (date.CompareTo((1989, 1, 8)) >= 0)
            return ('H', "平成", year - 1988);
        if (date.CompareTo((1926, 12, 25)) >= 0)
            return ('S', "昭和", year - 1925);
        return date.CompareTo((1912, 7, 30)) >= 0 ? ('T', "大正", year - 1911) : ('M', "明治", year - 1867);
    }
}
