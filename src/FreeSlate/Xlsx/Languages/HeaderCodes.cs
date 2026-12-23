using System.Text;

namespace FreeSlate.Xlsx;

// The codes of headers and footers in the letters of Excel's own language, as its users see and type them. Files hold the
// English ones whatever language Excel speaks.
public sealed partial record PageText
{
    /// <summary>
    /// The texts with their codes in the letters of a culture's language, as Excel tells them when it is asked in it:
    /// "&amp;P von &amp;N" is "&amp;S von &amp;A" in German (measured, all letters). Of other languages the letters are not
    /// known here; they get the English ones. Names of fonts and their styles stay as they are, as in Excel.
    /// </summary>
    public PageText ToLocal(Culture culture)
    {
        ArgumentNullException.ThrowIfNull(culture);
        return Translate(English, culture.Language.HeaderLetters);
    }

    /// <summary>The texts with the codes files have, out of ones whose codes are in the letters of a culture's language (see <see cref="ToLocal"/>).</summary>
    public PageText FromLocal(Culture culture)
    {
        ArgumentNullException.ThrowIfNull(culture);
        return Translate(culture.Language.HeaderLetters, English);
    }

    const string English = Language.EnglishHeaderLetters;

    PageText Translate(string from, string to) => from == to ? this : new PageText(Translate(Left, from, to), Translate(Center, from, to), Translate(Right, from, to));

    static string Translate(string text, string from, string to)
    {
        var result = new StringBuilder(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            result.Append(text[i]);
            if (text[i] != '&' || ++i == text.Length)
                continue;
            if (text[i] == '"')
            {
                // The name of a font.
                var end = text.IndexOf('"', i + 1);
                end = end < 0 ? text.Length - 1 : end;
                result.Append(text, i, end - i + 1);
                i = end;
            }
            else
                result.Append(from.IndexOf(char.ToUpperInvariant(text[i])) is >= 0 and var letter ? to[letter] : text[i]);
        }
        return result.ToString();
    }
}
