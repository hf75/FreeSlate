namespace FreeSlate.Text;

/// <summary>
/// Where lines under, through and above letters lie in files of LibreOffice and other programs, as LibreOffice prints them (measured with 38 fonts at 40 pt, five of
/// them at eight sizes from 9 pt on): the middle of a single line above the baseline (negative below it) and how thick it is, in parts of the letters' size.
/// </summary>
static class OpenRules
{
    /// <summary>The line under the letters: as the font says it. A wave swings about the lower edge of that line, but in the three fonts about its middle.</summary>
    public static (double Middle, double Thick) Under(FontData font, bool wave = false) =>
        Liberation(font) ? (-Table(font).Descent / 2, Quarter(font)) : (-font.UnderlinePosition - font.UnderlineThickness / (wave ? 1 : 2), font.UnderlineThickness);

    /// <summary>The line through the letters: as the font says it.</summary>
    public static (double Middle, double Thick) Through(FontData font) =>
        Liberation(font) ? ((1 - Table(font).Descent) / 3, Quarter(font)) : (font.StrikeoutPosition - font.StrikeoutThickness / 2, font.StrikeoutThickness);

    /// <summary>
    /// The line above the letters, which fonts say nothing of: as thick as the one under them, and half of what the font's ascent and descent have more than the
    /// letters' size below that ascent; in fonts with nothing more a little below it.
    /// </summary>
    public static (double Middle, double Thick) Above(FontData font)
    {
        var (ascent, descent) = Table(font);
        var more = ascent + descent - 1;
        return (ascent - (more > 0.001 ? more : 0.11) / 2, Under(font).Thick);
    }

    /// <summary>The dashes of a line and the gaps between them, as many times as long as the line is thick; null for a line without gaps.</summary>
    public static double[]? Pattern(string kind) => kind switch
    {
        "dotted" or "dottedHeavy" => [1, 1],
        "dash" or "dashedHeavy" => [4, 2],
        "dashLong" or "dashLongHeavy" => [8, 2],
        "dotDash" or "dashDotHeavy" => [4, 2, 1, 2],
        "dotDotDash" or "dashDotDotHeavy" => [4, 2, 1, 2, 1, 2],
        _ => null,
    };

    /// <summary>Whether a font is one of the three whose own words for these lines LibreOffice passes over: their lines go by their ascent and descent.</summary>
    static bool Liberation(FontData font) => font.Family is "Liberation Serif" or "Liberation Sans" or "Liberation Mono";

    /// <summary>A quarter of the descent, which counts as a third of the ascent at most.</summary>
    static double Quarter(FontData font) => Math.Min(Table(font).Descent, Table(font).Ascent / 3) / 4;

    static (double Ascent, double Descent) Table(FontData font) => font.Typo is { Use: true } typo && typo.Ascender + typo.Descender != 0 ? (typo.Ascender, typo.Descender)
        : font.Hhea is var (ascent, descent, _) && ascent + descent != 0 ? (ascent, descent) : (font.WinAscent, font.WinDescent);
}
