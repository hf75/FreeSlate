using System.Collections.Concurrent;
using System.Globalization;

namespace FreeSlate.Xlsx.Formats;

/// <summary>The names of days and months in the languages format codes name ([$-40C] is French).</summary>
static class LanguageDates
{
    static readonly ConcurrentDictionary<int, DateNames?> Known = new();

    static readonly DateNames Austrian = new(
        ["Jänner", .. DateNames.German.Months[1..]], ["Jän", .. DateNames.German.ShortMonths[1..]], DateNames.German.Days, DateNames.German.ShortDays);

    /// <summary>The names of a language by its number; null for a language the engine and the system have no names for.</summary>
    public static DateNames? Of(int language) => Known.GetOrAdd(language, Find);

    static DateNames? Find(int language)
    {
        switch (language & 0x3FF)
        {
            case 0x09:
                return DateNames.English;
            case 0x07:
                return language == 0xC07 ? Austrian : DateNames.German;
        }
        try
        {
            var dates = CultureInfo.GetCultureInfo(language).DateTimeFormat;
            return new DateNames(dates.MonthNames[..12], dates.AbbreviatedMonthNames[..12], dates.DayNames, dates.AbbreviatedDayNames,
                dates.AMDesignator.Length > 0 ? dates.AMDesignator : "AM", dates.PMDesignator.Length > 0 ? dates.PMDesignator : "PM");
        }
        catch (Exception e) when (e is CultureNotFoundException or ArgumentException)
        {
            // A system without the language's data: the names of the user's own language stand in.
            return null;
        }
    }
}
