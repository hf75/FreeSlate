using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx;

// What number formats take from the user's language: the names of days and months, the date separator, the formats
// behind the built-in format numbers, the words format codes are written with. Measured from Excel 16 in German; English
// (United States) is the notation of files.
public sealed partial class Culture
{
    FormatWords? words;

    /// <summary>What the culture gives number formats.</summary>
    internal FormatWords Words => words ??= RegionName switch
    {
        "en-US" => FormatWords.American(Language),
        "de-DE" => FormatWords.German(Language),
        _ => FormatWords.Of(Region!, Language),
    };
}

/// <summary>The names a language writes dates with.</summary>
sealed class DateNames(string[] months, string[] shortMonths, string[] days, string[] shortDays, string am = "AM", string pm = "PM",
    string[]? monthsOfDay = null, string[]? shortMonthsOfDay = null)
{
    public readonly string[] Months = months, ShortMonths = shortMonths;

    /// <summary>The months' names beside a day, where the language has another form for them: "15 января", not "январь".</summary>
    public readonly string[] MonthsOfDay = monthsOfDay ?? months, ShortMonthsOfDay = shortMonthsOfDay ?? shortMonths;

    /// <summary>The days of the week from Sunday on.</summary>
    public readonly string[] Days = days, ShortDays = shortDays;

    public readonly string Am = am, Pm = pm;

    public static readonly DateNames English = new(
        ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
        ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
        ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
        ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]);

    public static readonly DateNames German = new(
        ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Dezember"],
        ["Jan", "Feb", "Mrz", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"],
        ["Sonntag", "Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag"],
        ["So", "Mo", "Di", "Mi", "Do", "Fr", "Sa"]);
}

/// <summary>
/// What a culture gives number formats: how its Excel shows dates, which formats stand behind the built-in format
/// numbers, and the notation its users write format codes in ("TT.MM.JJJJ", "#.##0,00", "Standard", "[Rot]").
/// </summary>
sealed partial class FormatWords
{
    public DateNames Names = DateNames.English;

    /// <summary>What a date code's slash shows, and what a colon shows.</summary>
    public char DateSeparator = '/', TimeSeparator = ':';

    /// <summary>The system's long date and time, in the notation of files: what [$-F800] and [$-F400] show; and its short time, which stands in the headers of pages.</summary>
    public string LongDate = "dddd, mmmm d, yyyy", LongTime = "h:mm:ss AM/PM", ShortTime = "h:mm AM/PM";

    /// <summary>
    /// The formats behind the built-in format numbers, in the notation of files; a dollar sign stands for the currency
    /// sign of the user's country.
    /// </summary>
    public readonly Dictionary<int, string> BuiltIn = new()
    {
        [0] = "General", [1] = "0", [2] = "0.00", [3] = "#,##0", [4] = "#,##0.00",
        [5] = "$#,##0_);($#,##0)", [6] = "$#,##0_);[Red]($#,##0)",
        [7] = "$#,##0.00_);($#,##0.00)", [8] = "$#,##0.00_);[Red]($#,##0.00)",
        [9] = "0%", [10] = "0.00%", [11] = "0.00E+00", [12] = "# ?/?", [13] = "# ??/??",
        [14] = "m/d/yyyy", [15] = "d-mmm-yy", [16] = "d-mmm", [17] = "mmm-yy", [18] = "h:mm AM/PM", [19] = "h:mm:ss AM/PM",
        [20] = "h:mm", [21] = "h:mm:ss", [22] = "m/d/yyyy h:mm",
        [37] = "#,##0_);(#,##0)", [38] = "#,##0_);[Red](#,##0)", [39] = "#,##0.00_);(#,##0.00)", [40] = "#,##0.00_);[Red](#,##0.00)",
        [41] = "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)", [42] = "_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)",
        [43] = "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)", [44] = "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
        [45] = "mm:ss", [46] = "[h]:mm:ss", [47] = "mm:ss.0", [48] = "##0.0E+0", [49] = "@",
    };

    /// <summary>
    /// The code behind a built-in format number, null where none stands. The numbers 27 to 36 and 50 to 81 have formats of their
    /// own in East Asia and Thailand alone (ECMA-376, 18.8.30), and files from there name them without a code; elsewhere they
    /// stand for the short date, a time or one of the common numbers (measured in German with all numbers up to 200).
    /// </summary>
    public string? Code(int id) => BuiltIn.TryGetValue(id, out var code) || BuiltIn.TryGetValue(id switch
    {
        >= 27 and <= 31 or 36 or >= 50 and <= 58 or 71 or 72 => 14,
        >= 32 and <= 35 => 21,
        >= 59 and <= 68 or >= 73 and <= 75 => id - 58,
        69 or 70 => id - 57,
        >= 76 and <= 78 => id - 56,
        >= 79 and <= 81 => id - 34,
        _ => id,
    }, out code) ? code : null;

    /// <summary>Whether e, g, gg and ggg count the years and name the era since 1912, as they do in Taiwan alone (ECMA-376, 18.8.31; not measured).</summary>
    public bool Republic;

    /// <summary>The notation the culture's users write format codes in.</summary>
    public Notation Notation = Notation.English;

    /// <summary>Whether the currency sign follows the number ("5 €"), not stands before it ("$5"); typed on the other side it brings no format.</summary>
    public bool CurrencyAfter;

    /// <summary>
    /// The formats an amount of money typed into a cell brings, without decimals and with two, in the notation of
    /// files. Not measured for English: the built-in currency formats with red negative numbers, as German Excel takes.
    /// </summary>
    public string EntryCurrency = "$#,##0_);[Red]($#,##0)", EntryCurrencyDecimals = "$#,##0.00_);[Red]($#,##0.00)";

    /// <summary>
    /// The built-in formats the culture's Excel writes into files by codes of their own, not by their numbers: German
    /// Excel its currency and accounting formats (measured), which an Excel of another language shows with its own
    /// currency where it reads the number.
    /// </summary>
    public HashSet<int> SpelledOut = [];

    /// <summary>
    /// How many digits wide the columns of a sheet are that says nothing about its columns: the language's Excel gives
    /// its new sheets columns of so many digits, the German one 10, the American 8.
    /// </summary>
    public int ColumnDigits = 8;

    /// <summary>The top and bottom margins in inches of a sheet that names none: three quarters, in German Excel two centimeters.</summary>
    public double PageMargin = 0.75;

    Dictionary<string, string>? american;

    /// <summary>
    /// The American code of the built-in format a code in the culture's notation is ("TT.MM.JJJJ" is the German short
    /// date, which files and macros know as "m/d/yyyy"); null for a code that is no built-in format of the culture.
    /// The code is given as the engine writes it in that notation.
    /// </summary>
    public string? BuiltInCode(string localCode)
    {
        if (american == null)
        {
            var codes = new Dictionary<string, string>(StringComparer.Ordinal);
            var english = FormatWords.English.BuiltIn;
            foreach (var (id, own) in BuiltIn.OrderByDescending(b => b.Key))
            {
                if (id > 0 && english.TryGetValue(id, out var known) && FormatLexer.Read(own, Notation.English) is { } sections)
                    codes[FormatTranslator.Write(sections, Notation.English, Notation)] = known;
            }
            american = codes;
        }
        return american.GetValueOrDefault(localCode);
    }

    /// <summary>The words of English (United States), the language of files.</summary>
    public static readonly FormatWords English = new();

    /// <summary>The formats of the United States; the width of columns and the margins are the language's Excel's (whether they go by the region is not measured).</summary>
    public static FormatWords American(Language language) =>
        language.Name == "en" ? English : new FormatWords { ColumnDigits = language.ColumnDigits, PageMargin = language.PageMargin };

    /// <summary>The formats of Germany, measured.</summary>
    public static FormatWords German(Language language)
    {
        const string currency = "€";
        var words = new FormatWords();
        words.Names = DateNames.German;
        words.DateSeparator = '.';
        words.ColumnDigits = language.ColumnDigits;
        words.PageMargin = language.PageMargin;
        words.LongDate = "dddd, d. mmmm yyyy";
        words.LongTime = "hh:mm:ss";
        words.ShortTime = "hh:mm";
        // Measured: "5 €" brings the currency format with red negative numbers, as Excel writes it into the file.
        words.CurrencyAfter = true;
        words.EntryCurrency = $"#,##0\\ \"{currency}\";[Red]\\-#,##0\\ \"{currency}\"";
        words.EntryCurrencyDecimals = $"#,##0.00\\ \"{currency}\";[Red]\\-#,##0.00\\ \"{currency}\"";
        words.SpelledOut = [5, 6, 7, 8, 41, 42, 43, 44];
        foreach (var (id, code) in new (int, string)[]
                 {
                     (5, "#,##0 $;-#,##0 $"), (6, "#,##0 $;[Red]-#,##0 $"),
                     (7, "#,##0.00 $;-#,##0.00 $"), (8, "#,##0.00 $;[Red]-#,##0.00 $"),
                     (14, "dd/mm/yyyy"), (15, "dd/ mmm yy"), (16, "dd/ mmm"), (17, "mmm yy"),
                     (20, "hh:mm"), (21, "hh:mm:ss"), (22, "dd/mm/yyyy hh:mm"),
                     (37, "#,##0;-#,##0"), (38, "#,##0;[Red]-#,##0"), (39, "#,##0.00;-#,##0.00"), (40, "#,##0.00;[Red]-#,##0.00"),
                     (41, "_-* #,##0_-;-* #,##0_-;_-* \"-\"_-;_-@_-"),
                     (42, "_-* #,##0 $_-;-* #,##0 $_-;_-* \"-\" $_-;_-@_-"),
                     (43, "_-* #,##0.00_-;-* #,##0.00_-;_-* \"-\"??_-;_-@_-"),
                     (44, "_-* #,##0.00 $_-;-* #,##0.00 $_-;_-* \"-\"?? $_-;_-@_-"),
                 })
            words.BuiltIn[id] = code;
        words.Notation = new Notation(',', '.', '.', Language.German, currency);
        return words;
    }
}
