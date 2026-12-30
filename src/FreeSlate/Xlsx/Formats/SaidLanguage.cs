namespace FreeSlate.Xlsx.Formats;

/// <summary>
/// What the language of a number format decides in files of OpenDocument that neither Excel nor this engine wrote: Excel takes only the
/// names of days and months from it, LibreOffice the separators and the words for true and false as well (measured with 26.8 for the
/// regions Windows has a number for).
/// </summary>
static class SaidLanguage
{
    /// <summary>The separators of a language, by its number ($-407), and whether the digits before the last three stand in pairs. Mostly they are those of Windows' region.</summary>
    public static (char Decimal, char Group, bool Pairs) Signs(int language) => language switch
    {
        0x1401 => ('\u066B', '\u00A0', false),
        0x2001 => ('.', ',', false),
        0x429 => ('\u066B', '\u066C', false),
        0x439 or 0x445 or 0x446 or 0x447 or 0x449 or 0x44A or 0x44B or 0x44C or 0x44E or 0x4009 => ('.', ',', true),
        0x436 or 0x454 or 0x83E or 0x1C09 or 0x300A or 0x3809 => ('.', ',', false),
        0x427 or 0x453 or 0x46E or 0xC07 or 0x540A or 0x5C0A => (',', '.', false),
        0x42C or 0x450 or 0x140C or 0x380C => (',', '\u00A0', false),
        0x807 or 0x810 or 0x100C or 0x1407 => ('.', '\'', false),
        0x42B or 0x437 => ('.', '\u00A0', false),
        _ when (language & 0x3FF) == 1 => ('\u066B', '\u066C', false),
        _ => Region(language) is { } region ? (region.Decimal, region.Group == '\u202F' ? '\u00A0' : region.Group, false) : ('.', ',', false),
    };

    /// <summary>The names of days and months, also of regions Excel shows the user's own for.</summary>
    public static DateNames? Names(int language) => Region(language)?.Names;

    /// <summary>
    /// The short name of a month, by Excel's short and whole one: LibreOffice shortens March otherwise in German, all months to three letters in Spanish and September
    /// in most English of the world, and counts them in Czech, Polish and Slovak (measured in the languages whose dates stand in real files).
    /// </summary>
    public static string ShortMonth(string name, string whole, int language, int month) => (language & 0x3FF) switch
    {
        0x05 or 0x15 or 0x1B => (string[])["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"] is var numbers && month < numbers.Length ? numbers[month] : name,
        0x0A => month == 8 ? "sep" : Three(whole),
        0x09 when name == "Sept" && language is not (0x809 or 0xC09) => "Sep",
        _ => name == "Mrz" ? "Mär" : name,
    };

    /// <summary>The short name of a day of the week, by Excel's short and whole one: three letters in Spanish and Danish.</summary>
    public static string ShortDay(string name, string whole, int language) => (language & 0x3FF) is 0x06 or 0x0A ? Three(whole) : name;

    static string Three(string name) => name.Length > 3 ? name[..3].ToLowerInvariant() : name;

    /// <summary>The word for true or false; English for a language the engine has no words of.</summary>
    public static string Logical(int language, bool value) => (Region(language) is { } region ? Language.Of(region.Name) : Language.English) is var words && value ? words.True : words.False;

    static Region? Region(int language) => Xlsx.Region.Of(language) ?? (language < 0x400 ? Xlsx.Region.Of(language | 0x400) : null);

    /// <summary>
    /// Whether the month stands in the form it has beside a day ("5 března"): with a day of one or two digits, but not right behind a slash (measured in
    /// twelve languages). In Czech, Finnish, Slovak and Ukrainian the day has to stand before it, and in Armenian and Catalan there is no such form.
    /// </summary>
    public static bool Beside(FormatToken[] tokens, int language)
    {
        var month = Array.FindIndex(tokens, token => token is { Kind: TokenKind.Month, Count: 4 });
        var day = Array.FindIndex(tokens, token => token is { Kind: TokenKind.Day, Count: <= 2 });
        return month >= 0 && day >= 0 && (month == 0 || tokens[month - 1].Raw.TrimStart('\\') != "/") && (language & 0x3FF) switch
        {
            0x05 or 0x0B or 0x1B or 0x22 => day < month,
            0x03 or 0x2B => false,
            _ => true,
        };
    }
}
