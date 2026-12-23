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
    /// The text as the engine keeps it when it loads it: without blanks at its end and without characters XML does not know ("alpha " becomes "alpha").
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
    /// <param name="apart">
    /// Whether texts the order does not tell apart, which are two values all the same ("Straße" and "STRASSE"), are to have one. Excel's engine
    /// leaves them as they come out of its sorting.
    /// </param>
    public static Comparison<string> Order(int language, bool apart = true)
    {
        var culture = OdsLanguages.Name(language) is var (name, country) ? Culture.Get(country == null ? name : $"{name}-{country}") : Culture.EnUS;
        return (a, b) =>
        {
            var order = Compare(culture, a, b);
            return order != 0 || !apart ? order : string.CompareOrdinal(a, b);
        };
    }

    /// <summary>
    /// The order of two texts, which is that of a worksheet but for hyphens and apostrophes (measured with all texts of up to three of twelve
    /// characters). Those at the end of a text count more than accents ("ä" comes before "a-"), and more of them come later. The others count last:
    /// a text without them comes first, then that where the first of them stands earlier ("a-bc" before "ab-c", which a worksheet has the other
    /// way), and at one place the apostrophe before the hyphen. The letters of all alphabets, their accents, kana and Hangul stand as in a worksheet
    /// (measured with every character alone and between two others). What differs is rare: some three hundred ideographs, which the engine has by
    /// their numbers in Unicode, letters with a line below, signs of mathematics and drawing.
    /// </summary>
    static int Compare(Culture culture, string a, string b)
    {
        string plainA = Culture.Plain(a), plainB = Culture.Plain(b);
        if (ReferenceEquals(plainA, a) && ReferenceEquals(plainB, b))
            return culture.Compare(a, b);
        int endA = Ending(a, plainA), endB = Ending(b, plainB);
        var order = endA == endB ? culture.Compare(plainA, plainB) : culture.Compare(Bare(plainA), Bare(plainB));
        if (order != 0 || endA != endB)
            return order != 0 ? order : endA.CompareTo(endB);
        var (placeA, placeB) = (0, 0);
        for (int i = 0, j = 0; ; i++, j++, placeA++, placeB++)
        {
            for (; i < a.Length && !IsMark(a[i]); i++)
                placeA += Letters(a[i]);
            for (; j < b.Length && !IsMark(b[j]); j++)
                placeB += Letters(b[j]);
            if (i == a.Length || j == b.Length)
                return i == a.Length ? j == b.Length ? 0 : -1 : 1;
            order = placeA != placeB ? placeA.CompareTo(placeB) : culture.Compare(a[i].ToString(), b[j].ToString());
            if (order != 0)
                return order;
        }
    }

    /// <summary>For how many letters a letter stands: "s-ss" comes before "ß's".</summary>
    static int Letters(char c) => c is 'ß' or 'ẞ' or 'æ' or 'Æ' or 'œ' or 'Œ' or 'þ' or 'Þ' ? 2 : 1;

    static bool IsMark(char c) => c is '\'' or '-' || c > '\x7F' && Culture.Plain(c.ToString()).Length == 0;

    /// <summary>How many hyphens and apostrophes a text ends with.</summary>
    static int Ending(string text, string plain)
    {
        var count = 0;
        if (plain.Length < text.Length)
        {
            while (count < text.Length && IsMark(text[^(count + 1)]))
                count++;
        }
        return count;
    }

    /// <summary>A text without accents.</summary>
    static string Bare(string text)
    {
        if (Ascii.IsValid(text))
            return text;
        try
        {
            return string.Concat(text.Normalize(NormalizationForm.FormD).Where(c => char.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark));
        }
        catch (ArgumentException)
        {
            return text; // half a pair of surrogates
        }
    }
}
