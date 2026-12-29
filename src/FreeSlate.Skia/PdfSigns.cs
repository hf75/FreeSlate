using FreeSlate.Fonts;

namespace FreeSlate.Skia;

/// <summary>
/// What signs of Symbol and Wingdings are in the text of a PDF file. These fonts have codes of their own for them (U+F020 to U+F0FF), which stay but
/// for those here, the usual bullets among them: they read as the characters other fonts have, as in Word's own files (measured with all signs of
/// Symbol, Wingdings, Wingdings 2, Wingdings 3 and Webdings; the last three have none).
/// </summary>
static class PdfSigns
{
    static readonly Dictionary<char, char> Symbol = new()
    {
        ['\uF020'] = '\u0020', ['\uF028'] = '\u0028', ['\uF029'] = '\u0029', ['\uF02B'] = '\u002B',
        ['\uF02D'] = '\u2212', ['\uF03D'] = '\u003D', ['\uF05E'] = '\u22A5', ['\uF0AE'] = '\u2192',
        ['\uF0B7'] = '\u2022', ['\uF0BE'] = '\u23AF', ['\uF0D3'] = '\u00A9', ['\uF0E3'] = '\u00A9',
    };

    static readonly Dictionary<char, char> Wingdings = new()
    {
        ['\uF020'] = '\u0020', ['\uF04A'] = '\u263A', ['\uF06C'] = '\u26AB', ['\uF06E'] = '\u25FC',
        ['\uF071'] = '\u2751', ['\uF073'] = '\u2B27', ['\uF074'] = '\u29EB', ['\uF075'] = '\u25C6',
        ['\uF076'] = '\u2756', ['\uF0A7'] = '\u25AA', ['\uF0D8'] = '\u27A2', ['\uF0E0'] = '\u2192',
        ['\uF0E8'] = '\u2794', ['\uF0FC'] = '\u2713',
    };

    /// <summary>The characters some codes of a font of signs, or of its metric twin, are besides; null for other fonts.</summary>
    public static IReadOnlyDictionary<char, char>? Of(string? family) => (family == null ? null : MetricTwins.OriginalOf(family) ?? family) switch
    {
        "Symbol" => Symbol,
        "Wingdings" => Wingdings,
        _ => null,
    };

    /// <summary>A text of such a font with these characters, one for one; a document may have the code or its last byte alone.</summary>
    public static string Read(string text, IReadOnlyDictionary<char, char> signs) =>
        string.Create(text.Length, (text, signs), static (read, given) =>
        {
            for (var i = 0; i < read.Length; i++)
            {
                var c = given.text[i];
                read[i] = given.signs.TryGetValue(c <= '\u00FF' ? (char)('\uF000' + c) : c, out var sign) ? sign : c;
            }
        });
}
