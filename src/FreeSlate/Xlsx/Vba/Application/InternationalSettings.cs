using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What Application.International says of the language and the country: 46 values, by the numbers of XlApplicationInternational.</summary>
static class InternationalSettings
{
    public const int Count = 46;

    /// <summary>One of the values. All measured in a German Excel; for others they come from what the engine knows of the region.</summary>
    /// <param name="culture">The language and the region.</param>
    /// <param name="index">Its number, from 1.</param>
    public static VbaValue Of(Culture culture, int index)
    {
        var region = culture.Region ?? Region.Of(culture.RegionName)!;
        var language = culture.Language;
        return index switch
        {
            1 => Calling(culture.Name),
            2 => Calling(culture.RegionName),
            3 => Text(culture.DecimalSeparator),
            4 => Text(culture.GroupSeparator),
            5 => Text(culture.ListSeparator),
            // The letters of a row and a column where cells are named by numbers, large and small, and what stands around those counted from a cell.
            6 => Text(language.RowLetter),
            7 => Text(language.ColumnLetter),
            8 => Text(char.ToLowerInvariant(language.RowLetter)),
            9 => Text(char.ToLowerInvariant(language.ColumnLetter)),
            10 => Text(language.OffsetOpen),
            11 => Text(language.OffsetClose),
            12 => "{",
            13 => "}",
            14 => Text(culture.ArrayColumnSeparator),
            15 => Text(language.ArrayRows),
            // What separates the columns of an array where the usual sign is the decimal separator already.
            16 => "@",
            17 => Text(region.DateSeparator),
            18 => Text(region.TimeSeparator),
            // The letters of dates in number formats: "J", "M", "T" and "h", "m", "s" in German, whose month is told from the minute by its size.
            19 or 20 or 21 => Text(char.IsUpper(language.DateLetters[1]) ? char.ToUpperInvariant(language.DateLetters[index - 19]) : language.DateLetters[index - 19]),
            22 or 23 or 24 => Text(language.DateLetters[index - 19]),
            25 => culture.CurrencySymbol,
            26 => language.Generals[0],
            27 => Number(HasNoCents(culture.RegionName) ? 0 : 2),
            // How a negative amount is written: in parentheses (0), the sign before all (1), before the number or the symbol (2), behind (3).
            28 => Number(region.Negative switch { 0 or 4 or 14 or 15 => 0, 1 or 5 or 8 or 9 => 1, 2 or 6 or 12 or 13 => 2, _ => 3 }),
            29 => Number(2),
            30 or 31 => Number(3),
            32 => Number(region.YearFirst ? 2 : culture.DayFirst ? 1 : 0),
            33 => !region.ShortTime.Contains('t'),
            34 => language.Name != "en",
            35 => !IsAmerican(culture.RegionName),
            36 => region.Positive is 2 or 3,
            37 => region.Positive is 0 or 2,
            38 => region.Negative is not (0 or 4 or 14 or 15),
            39 or 40 => true,
            41 => region.ShortDate.Contains("MM", StringComparison.Ordinal),
            42 => region.TwoDigitDay,
            43 => region.ShortDate.Contains("yyyy", StringComparison.Ordinal),
            44 => !region.YearFirst && !culture.DayFirst,
            45 => region.TwoDigitHour,
            46 => culture.Name,
            _ => throw ExcelErrors.CannotGet("International", "Application"),
        };

        static VbaValue Text(char c) => c.ToString();

        static VbaValue Number(int number) => VbaValue.Double(number);
    }

    /// <summary>Whether the region measures in inches.</summary>
    public static bool IsAmerican(string region) => region.EndsWith("-US", StringComparison.OrdinalIgnoreCase);

    static bool HasNoCents(string region) => region[(region.LastIndexOf('-') + 1)..] is "JP" or "KR" or "VN" or "CL" or "PY" or "IS";

    /// <summary>The number of a country, by which it is called on the telephone (ITU-T E.164).</summary>
    static VbaValue Calling(string name) => VbaValue.Double(name[(name.LastIndexOf('-') + 1)..].ToUpperInvariant() switch
    {
        "AE" => 971, "AR" => 54, "AT" => 43, "AU" => 61, "BA" => 387, "BE" => 32, "BG" => 359, "BR" => 55, "BY" => 375, "CH" => 41, "CL" => 56, "CN" => 86, "CO" => 57, "CY" => 357, "CZ" => 420,
        "DE" => 49, "DK" => 45, "DZ" => 213, "EE" => 372, "EG" => 20, "ES" => 34, "FI" => 358, "FR" => 33, "GB" => 44, "GR" => 30, "HK" => 852, "HR" => 385, "HU" => 36, "ID" => 62, "IE" => 353,
        "IL" => 972, "IN" => 91, "IQ" => 964, "IR" => 98, "IS" => 354, "IT" => 39, "JO" => 962, "JP" => 81, "KR" => 82, "KW" => 965, "KZ" => 7, "LB" => 961, "LI" => 423, "LT" => 370, "LU" => 352,
        "LV" => 371, "MA" => 212, "MC" => 377, "MD" => 373, "ME" => 382, "MK" => 389, "MT" => 356, "MX" => 52, "MY" => 60, "NL" => 31, "NO" => 47, "NZ" => 64, "PE" => 51, "PH" => 63, "PK" => 92,
        "PL" => 48, "PT" => 351, "PY" => 595, "QA" => 974, "RO" => 40, "RS" => 381, "RU" => 7, "SA" => 966, "SE" => 46, "SG" => 65, "SI" => 386, "SK" => 421, "TH" => 66, "TN" => 216, "TR" => 90,
        "TW" => 886, "UA" => 380, "UY" => 598, "VE" => 58, "VN" => 84, "ZA" => 27, _ => 1,
    });
}
