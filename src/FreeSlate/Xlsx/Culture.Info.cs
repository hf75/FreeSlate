namespace FreeSlate.Xlsx;

public sealed partial class Culture
{
    InfoWords? info;

    /// <summary>What CELL and INFO say in the culture's language, and the words of it they take.</summary>
    internal InfoWords Info => info ??= InfoWords.Of(Language);
}

/// <summary>
/// What CELL and INFO say in a language and the words of the language they take beside the English ones (measured from
/// a German Excel: tests/corpus/xlsx/questions/info).
/// </summary>
sealed class InfoWords
{
    /// <summary>
    /// The letters of CELL("format"): General (and fractions, texts and what has no class), a number with a fixed count of
    /// decimals, a currency, grouped thousands, a percentage, a scientific number, a date, a time, and a format that
    /// shows nothing at all. The English letters are those Excel's help names; the one for a format that shows nothing
    /// is not measured (a German Excel says "V", for verborgen; H is Lotus's letter for hidden).
    /// </summary>
    public string General = "G", Fixed = "F", Currency = "C", Grouped = ",", Percent = "P", Scientific = "S", Date = "D", Time = "D", Hidden = "H";

    /// <summary>The number of the first of the four kinds of time: D6 to D9 in English, U1 to U4 in German.</summary>
    public int FirstTime = 6;

    /// <summary>What CELL("type") says of a cell with a value that is no text: "v" for value, a German Excel "w" for Wert.</summary>
    public string Value = "v";

    /// <summary>What INFO("recalc") says of a workbook that is calculated when it changes, and of one that is calculated when asked.</summary>
    public string Automatic = "Automatic", Manual = "Manual";

    /// <summary>The name a new workbook has before its number ("Book1").</summary>
    public string NewBook = "Book";

    /// <summary>The words of the language for what CELL and INFO tell, to the English ones; the English ones are taken in every language.</summary>
    public required Dictionary<string, string> CellKinds { get; init; }

    public required Dictionary<string, string> InfoKinds { get; init; }

    /// <summary>
    /// The words of a language. The letters of CELL("format") and what CELL("type") says of a value are known of German
    /// alone: the help of other languages gives letters that are not Excel's (in German it does), so they stay English.
    /// </summary>
    public static InfoWords Of(Language language)
    {
        var words = new InfoWords
        {
            Automatic = language.Automatic, Manual = language.Manual, NewBook = language.Book,
            CellKinds = language.CellKinds, InfoKinds = language.InfoKinds,
        };
        if (language.Name == "de")
        {
            (words.General, words.Currency, words.Grouped, words.Scientific, words.Hidden) = ("S", "W", ".", "E", "V");
            (words.Time, words.FirstTime, words.Value) = ("U", 1, "w");
        }
        return words;
    }
}
