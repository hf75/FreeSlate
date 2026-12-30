namespace FreeSlate.Odf;

/// <summary>The signs OpenOffice's symbol fonts (StarSymbol, OpenSymbol) keep at places of their own, as the characters other fonts have.</summary>
static class OdfSymbols
{
    /// <summary>How far a line of the symbol fonts reaches above and below the baseline, in em (measured with LibreOffice).</summary>
    public const double Above = 0.843, Below = 0.216;

    static bool Symbols(string? font) => font != null
        && (font.StartsWith("StarSymbol", StringComparison.OrdinalIgnoreCase) || font.StartsWith("OpenSymbol", StringComparison.OrdinalIgnoreCase) || font.StartsWith("StarBats", StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// A bullet as the one of a common font that looks like it, and how much larger that one is set. The usual disk of the
    /// symbol fonts, at the 45 % OpenOffice gives it, is as large as Arial's bullet at 110 %, and stands as high over the line
    /// (measured by the ink in the pictures of pages LibreOffice's files carry: 0.272 of the text's size across, its middle
    /// 0.382 over the line; Arial's is 0.248 and 0.350).
    /// </summary>
    public static (string Text, string? Font, double Scale) Bullet(string text, string? font)
    {
        if (text == "\u25CF" && Symbols(font))
            return ("\u2022", "Arial", 0.272 / 0.45 / 0.248);
        var (common, other) = Common(text, font);
        return (common, other, 1);
    }

    /// <summary>
    /// A bullet or letter of a symbol font as one of common fonts: the text, and the font to take ("" for the text's own);
    /// null for the font where the sign stays as it is.
    /// </summary>
    public static (string Text, string? Font) Common(string text, string? font)
    {
        var symbol = Symbols(font);
        if (text.Length != 1 || !symbol && (font != null || text[0] is < '\uE000' or > '\uEFFF'))
            return (text, null);
        var sign = text[0] switch
        {
            '\uE00A' => '■',
            '\uE00C' => '◆',
            '\uF095' when font?.StartsWith("StarBats", StringComparison.OrdinalIgnoreCase) == true => '•',
            var other => other,
        };
        return (sign.ToString(), sign is >= '\uE000' and <= '\uEFFF' ? null : "");
    }
}
