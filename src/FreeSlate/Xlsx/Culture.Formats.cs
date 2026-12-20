using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx;

// What number formats take from the user's language: the names of days and months, the date separator, the formats
// behind the built-in format numbers, the words format codes are written with. Measured from Excel 16 in German; English
// (United States) is the notation of files.
public sealed partial class Culture
{
    FormatWords? words;

    /// <summary>What the culture gives number formats.</summary>
    internal FormatWords Words => words ??= FormatWords.Of(this);

    /// <summary>An error value's text as a cell shows it ("#NV" in German for #N/A).</summary>
    internal string ErrorText(CellError error) => Words.Errors.TryGetValue(error, out var text) ? text : error.Text();
}

/// <summary>The names a language writes dates with.</summary>
sealed class DateNames(string[] months, string[] shortMonths, string[] days, string[] shortDays, string am = "AM", string pm = "PM")
{
    public readonly string[] Months = months, ShortMonths = shortMonths;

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
sealed class FormatWords
{
    public DateNames Names = DateNames.English;

    /// <summary>What a date code's slash shows.</summary>
    public string DateSeparator = "/";

    /// <summary>The system's long date and time, in the notation of files: what [$-F800] and [$-F400] show.</summary>
    public string LongDate = "dddd, mmmm d, yyyy", LongTime = "h:mm:ss AM/PM";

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

    /// <summary>The error values' texts where the language has its own.</summary>
    public readonly Dictionary<CellError, string> Errors = [];

    /// <summary>The notation the culture's users write format codes in.</summary>
    public Notation Notation = Notation.English;

    /// <summary>
    /// How many digits wide the columns of a sheet are that says nothing about its columns: the language's Excel gives
    /// its new sheets columns of so many digits, the German one 10, the American 8.
    /// </summary>
    public int ColumnDigits = 8;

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

    public static FormatWords Of(Culture culture)
    {
        if (!culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase))
            return English;
        var words = new FormatWords();
        words.Names = DateNames.German;
        words.DateSeparator = ".";
        words.ColumnDigits = 10;
        words.LongDate = "dddd, d. mmmm yyyy";
        words.LongTime = "hh:mm:ss";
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
        foreach (var (error, text) in new (CellError, string)[]
                 {
                     (CellError.Value, "#WERT!"), (CellError.Reference, "#BEZUG!"), (CellError.Number, "#ZAHL!"), (CellError.NotAvailable, "#NV"),
                     // Measured as far as Excel lets a cell have them: #CALC! keeps its English name. Not measured: field, blocked, connect, unknown, busy.
                     (CellError.Spill, "#ÜBERLAUF!"), (CellError.Field, "#FELD!"),
                     (CellError.Blocked, "#BLOCKIERT!"), (CellError.Connect, "#VERBINDEN!"), (CellError.Unknown, "#UNBEKANNT!"),
                     (CellError.GettingData, "#DATEN_ABRUFEN"), (CellError.Busy, "#BESCHÄFTIGT!"),
                 })
            words.Errors[error] = text;
        words.Notation = new Notation(',', '.', '.', "Standard", ["Schwarz", "Weiß", "Rot", "Grün", "Blau", "Gelb", "Magenta", "Zyan"], "Farbe",
            year: 'j', month: 'm', day: 't', hour: 'h', minute: 'm', second: 's', monthIsUpper: true, currency: culture.CurrencySymbol);
        return words;
    }
}
