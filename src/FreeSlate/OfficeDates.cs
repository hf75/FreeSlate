using System.Collections.Concurrent;
using System.Globalization;
using FreeSlate.Mashup;

namespace FreeSlate;

/// <summary>
/// The names of months and days, the patterns and the halves of the day Word and PowerPoint write dates with in the languages of texts:
/// those Windows has for the region, whatever the system (<see cref="MCulture"/> holds them), but for the few both write otherwise
/// (measured in 79 languages: Word's QUOTE fields with \@ on the first of all twelve months, PowerPoint's date fields).
/// </summary>
static class OfficeDates
{
    static readonly ConcurrentDictionary<string, DateTimeFormatInfo?> Known = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What a language ("de-AT", "de") writes dates with, or null for a name that is none.</summary>
    public static DateTimeFormatInfo? Of(string? language) => string.IsNullOrEmpty(language) ? null : Known.GetOrAdd(language, name =>
    {
        var plain = name.Split('-', '_')[0].ToLowerInvariant();
        if ((MCulture.Find(name) ?? MCulture.Find(plain)) is not { Name.Length: > 0 } region)
            return null;
        var dates = (DateTimeFormatInfo)region.Dates.Clone();
        switch (plain)
        {
            // The day and the month without the case the language would have.
            case "fi" or "hy":
                dates.MonthGenitiveNames = plain == "hy" ? Begun(dates.MonthNames) : dates.MonthNames;
                dates.MonthNames = dates.MonthGenitiveNames;
                break;
            // Months by themselves, too, in the case they have beside a day.
            case "hr":
                dates.MonthNames = dates.MonthGenitiveNames;
                dates.AbbreviatedMonthNames = dates.AbbreviatedMonthGenitiveNames = [.. dates.AbbreviatedMonthNames.Select(n => n.Length > 0 ? n + "." : n)];
                break;
            case "ru":
                dates.MonthNames = [.. dates.MonthNames.Select(n => n.ToLowerInvariant())];
                break;
            case "uk":
                dates.AbbreviatedMonthNames = dates.AbbreviatedMonthGenitiveNames = [.. dates.AbbreviatedMonthNames.Select(n => n.ToLowerInvariant())];
                break;
            case "gl" or "kk":
                dates.MonthNames = dates.MonthGenitiveNames = Begun(dates.MonthNames);
                break;
            case "ca":
                dates.MonthGenitiveNames = dates.MonthNames;
                break;
            // The Gregorian months, where Windows names those of the region's own calendar or others.
            case "ar":
                dates.MonthNames = dates.MonthGenitiveNames = dates.AbbreviatedMonthNames = dates.AbbreviatedMonthGenitiveNames = MCulture.Find("ar-SY")!.Dates.MonthNames;
                break;
            case "fa":
                dates.MonthNames = dates.MonthGenitiveNames = dates.AbbreviatedMonthNames = dates.AbbreviatedMonthGenitiveNames =
                    ["ژانويه", "فوريه", "مارس", "آوريل", "مه", "ژوئن", "ژوئيه", "اوت", "سپتامبر", "اُكتبر", "نوامبر", "دسامبر", ""];
                (dates.AMDesignator, dates.PMDesignator) = (dates.AMDesignator.Replace('.', '،'), dates.PMDesignator.Replace('.', '،'));
                break;
            case "ur":
                (dates.AMDesignator, dates.PMDesignator) = ("صبح", "شام");
                break;
        }
        return DateTimeFormatInfo.ReadOnly(dates);

        static string[] Begun(string[] names) => [.. names.Select(n => n.Length > 0 ? char.ToUpperInvariant(n[0]) + n[1..] : n)];
    });

    /// <summary>The twelve months of the Hijri calendar, as Arabic writes them.</summary>
    public static string[] HijriMonths => MCulture.Find("ar-SA")!.Dates.MonthNames;

    /// <summary>The months of India's national calendar, which begins with the spring.</summary>
    public static IReadOnlyList<string> IndianMonths { get; } =
        ["चैत्र", "वैशाख", "ज्येष्ठ", "आषाढ़", "श्रावण", "भाद्रपद", "आश्विन", "कार्तिक", "अग्रहायण", "पौसा", "माघ", "फाल्गुन"];

    /// <summary>The months of the Hebrew calendar; a leap year has two of Adar.</summary>
    public static IReadOnlyList<string> HebrewMonths(bool leap) => leap
        ? ["תשרי", "חשון", "כסלו", "טבת", "שבט", "אדר א", "אדר ב", "ניסן", "אייר", "סיון", "תמוז", "אב", "אלול"]
        : ["תשרי", "חשון", "כסלו", "טבת", "שבט", "אדר", "ניסן", "אייר", "סיון", "תמוז", "אב", "אלול"];

    /// <summary>The first of a month beside its name is "1er" in French (of Word's and PowerPoint's own, Windows has no such thing).</summary>
    public static bool First(string? language, int day) => day == 1 && language != null && language.StartsWith("fr", StringComparison.OrdinalIgnoreCase);
}
