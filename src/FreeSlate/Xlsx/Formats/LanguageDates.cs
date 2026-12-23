using System.Collections.Concurrent;

namespace FreeSlate.Xlsx.Formats;

/// <summary>
/// The names of days and months in the languages format codes name ([$-40C] is French), as Excel 16 shows them: those of
/// Windows' region with that number, but where the table of regions says that Excel shows others. Measured for all regions
/// with a number and for the numbers of all languages.
/// </summary>
static class LanguageDates
{
    static readonly ConcurrentDictionary<int, DateNames?> Known = new();

    /// <summary>
    /// The names by the low sixteen bits of a tag's number; null for the numbers Excel shows the user's own names for:
    /// those of no language, of the "default" languages (400, 800) and, by themselves, of Arabic and Bulgarian (1 and 2).
    /// </summary>
    public static DateNames? Of(int number) => Known.GetOrAdd(number, Find);

    static DateNames? Find(int number)
    {
        var language = number & 0x3FF;
        switch (number & 0xFC00)
        {
            // The number of no language is English; a language's alone is its main region's.
            case 0:
                return language == 0x7F ? DateNames.English : language is 1 or 2 ? null : Region.OfLanguage(language);
            // The names in the form they have beside a day, wherever the month stands (measured: "[$-FC19]mmmm" is
            // "января", "[$-FC15]d mmmm" "15 styczeń", as Excel has the form for some languages alone).
            case 0xFC00:
                return Region.OfLanguage(language) is { MonthsOfDay.Length: > 0 } beside ? Months(beside, beside.MonthsOfDay) : null;
            // The names in small letters, for Russian: "[$-F419]yyyy, mmmm". Excel adds 32 to the number of the first
            // letter whatever it was, which turns the small letters of three neighbours into others (measured: "ѡічень").
            case 0xF400:
                var names = Region.OfLanguage(language);
                return names != null && language is 0x19 or 0x22 or 0x23 or 0x27 ? Months(names!, Array.ConvertAll(names!.Months, m => (char)(m[0] + 32) + m[1..])) : names;
            // A region without data stands for its language where that has names of its own.
            default:
                return Region.Of(number)?.Tagged ?? ((number & 0xFC00) == 0x400 ? Region.OfLanguage(language) : null);
        }
    }

    static DateNames Months(DateNames names, string[] months) => new(months, names.ShortMonths, names.Days, names.ShortDays, names.Am, names.Pm);

    /// <summary>
    /// The number of a language by its name, as newer files name it: "en-US" is 409; a language without a country has its
    /// own number ("fr" is C), but where Excel takes that for none the number of its main region ("ar" is 401). 0 for
    /// names the engine does not know.
    /// </summary>
    public static int Number(string name)
    {
        if (Region.Of(name) is { } region)
            return region.Number;
        if (name.Equals("zh-Hans", StringComparison.OrdinalIgnoreCase))
            return 0x4;
        if (name.Equals("zh-Hant", StringComparison.OrdinalIgnoreCase))
            return 0x7C04;
        var number = name.Contains('-') || name.Length is < 2 or > 3 ? 0 : Region.Main(name)?.Number ?? 0;
        return (number & 0x3FF) is 1 or 2 ? number : number & 0x3FF;
    }
}
