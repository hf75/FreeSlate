using System.Globalization;
using System.Text;

namespace FreeSlate.Odf;

/// <summary>
/// The order of texts in a database of HSQLDB that has a collation, as LibreOffice Base makes them all: first the letters alone, whatever their
/// accents and size, with signs before digits before letters; then the accents, together with blanks and hyphens, which count for nothing
/// before; then small letters before great ones. Measured with every sign up to U+017F; all its collations for western languages are alike.
/// </summary>
static class OdfCollation
{
    /// <summary>The signs in their order, before the digits and letters.</summary>
    const string Signs = "_\u00af,;:!\u00a1?\u00bf/.\u00b4`^\u00a8~\u00b7\u00b8'\"\u00ab\u00bb()[]{}\u00a7\u00b6\u00a9\u00ae@\u00a4\u00a2$\u20ac\u00a3\u00a5*\\&#%+\u00b1\u00f7\u00d7<=>\u00ac|\u00a6\u00b0\u00b50123456789\u00bc\u00bd\u00beabcd\u00f0efghijklmnopqrst\u00feuvwxyz";

    /// <summary>What counts only once the letters are alike: blanks before all accents, hyphens behind them.</summary>
    const string Blanks = " \u00a0\t\r\n", Accents = "\u0301\u0300\u0306\u0302\u030c\u030a\u0308\u030b\u0303\u0307\u0304\u0328\u0327", Hyphens = "-\u00ad\u2010\u2011\u2012\u2013\u2014\u2015";

    /// <summary>What a text is ordered by: its letters, its accents, its great letters.</summary>
    public readonly record struct Key(string Letters, string Accents, string Sizes, string Text) : IComparable<Key>
    {
        public int CompareTo(Key other)
        {
            var result = string.CompareOrdinal(Letters, other.Letters);
            if (result == 0)
                result = string.CompareOrdinal(Accents, other.Accents);
            if (result == 0)
                result = string.CompareOrdinal(Sizes, other.Sizes);
            return result != 0 ? result : string.CompareOrdinal(Text, other.Text);
        }
    }

    public static Key Of(string text)
    {
        var (letters, accents, sizes) = (new StringBuilder(text.Length), new StringBuilder(text.Length), new StringBuilder(text.Length));
        void Letter(char c, bool great)
        {
            // Those no rule names stand behind the others, by their numbers.
            var place = Signs.IndexOf(c, StringComparison.Ordinal);
            letters.Append(place >= 0 ? (char)(place + 1) : (char)Math.Min(0xFFFF, c + 0x100));
            accents.Append('\u0001');
            sizes.Append(great ? '\u0002' : '\u0001');
        }
        foreach (var c in Taken(text))
        {
            if (Blanks.IndexOf(c, StringComparison.Ordinal) is >= 0 and var blank)
                accents.Append((char)(2 + blank));
            else if (Accents.IndexOf(c, StringComparison.Ordinal) is >= 0 and var accent)
                accents.Append((char)(20 + accent));
            else if (Hyphens.IndexOf(c, StringComparison.Ordinal) is >= 0 and var hyphen)
                accents.Append((char)(60 + hyphen));
            else if (c is '\u00e6' or '\u00c6' or '\u0153' or '\u0152' or '\u00df')
            {
                // Letters of two: they stand right behind the two.
                var two = c switch { '\u00df' => "ss", '\u00e6' or '\u00c6' => "ae", _ => "oe" };
                Letter(two[0], c is '\u00c6' or '\u0152');
                Letter(two[1], false);
                accents.Append('\u0050');
            }
            else if (!char.IsControl(c))
                Letter(char.ToLowerInvariant(c) is var small && Signs.Contains(small, StringComparison.Ordinal) ? small : c, char.IsUpper(c));
        }
        return new(letters.ToString(), accents.ToString(), sizes.ToString(), text);
    }

    /// <summary>The text with its accents behind their letters.</summary>
    static string Taken(string text)
    {
        foreach (var c in text)
        {
            if (c > '\u00bf')
                return text.Normalize(NormalizationForm.FormD);
        }
        return text;
    }

    public static int Compare(string a, string b) => ReferenceEquals(a, b) || a == b ? 0 : Of(a).CompareTo(Of(b));
}
