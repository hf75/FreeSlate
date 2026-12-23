using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// What the engine behind a model makes of texts when it loads them: which it takes for one value and in what order they stand (measured:
/// questions/model/texts and letters).
/// </summary>
static class ModelTexts
{
    /// <summary>
    /// The text as the engine keeps it: without blanks at its end and without characters XML does not know ("alpha " becomes "alpha").
    /// </summary>
    public static string Kept(string text)
    {
        text = text.TrimEnd(' ');
        for (var i = 0; i < text.Length; i++)
        {
            if (!IsKept(text, i))
                return Without(text);
        }
        return text;
    }

    static string Without(string text)
    {
        var result = new StringBuilder(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            if (IsKept(text, i))
                result.Append(text[i]);
        }
        return result.ToString().TrimEnd(' ');
    }

    static bool IsKept(string text, int at)
    {
        var c = text[at];
        if (char.IsSurrogate(c))
            return char.IsHighSurrogate(c) ? at + 1 < text.Length && char.IsLowSurrogate(text[at + 1]) : at > 0 && char.IsHighSurrogate(text[at - 1]);
        return c >= ' ' && c < '\uFFFE' || c is '\t' or '\n' or '\r';
    }

    /// <summary>What two texts have in common that are one value: "abc" and "ABC" are, "ß" and "ss" are not, nor a letter and its wide form.</summary>
    /// <remarks>
    /// The engine takes some more for one value, those with characters its tables do not know or give the same weight (small capitals and capitals).
    /// They are kept apart here: two values too many do no harm, one too few would change a text.
    /// </remarks>
    public static string Key(string text)
    {
        foreach (var c in text)
        {
            if (IsApart(c))
                return string.Concat(text.Select(c => IsApart(c) ? c.ToString() : Casing.Folded(c.ToString())));
        }
        return Casing.Folded(text);
    }

    /// <summary>Whether the engine does not know the other case of a letter, so that each is a value of its own (measured with every character: İ and I, ƒ and Ƒ, the letters of Georgian …).</summary>
    static bool IsApart(char c) => c >= 'Ɔ' ? c is 'Ɔ' or 'Ɖ' or 'Ƒ' or 'ƒ' or 'ƕ' or 'ƚ' or 'ƞ' or 'Ʀ' or 'ƿ' or 'Ƕ' or 'Ƿ' or 'Ƞ' or 'Ȥ' or 'ȥ' or 'Ƚ' or 'ɔ' or 'ɖ' or 'ʀ' or 'ϒ' or 'ϓ' or (>= '\u10A0' and <= '\u10F5') : c == 'İ';

    /// <summary>The order of the texts of a language, given by its number for Windows.</summary>
    public static Comparison<string> Order(int language)
    {
        var culture = OdsLanguages.Name(language) is var (name, country) ? Culture.Get(country == null ? name : $"{name}-{country}") : Culture.EnUS;
        return (a, b) =>
        {
            var order = culture.Compare(a, b);
            // Two texts the order does not tell apart are two values all the same ("Straße" and "STRASSE").
            return order != 0 ? order : string.CompareOrdinal(a, b);
        };
    }
}
