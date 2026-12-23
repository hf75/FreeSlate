using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>Finds texts in texts, character by character or as a comparer has it.</summary>
sealed class TextSearch
{
    readonly CultureComparer? words;
    readonly StringComparison plain;

    TextSearch(StringComparison plain) => this.plain = plain;

    TextSearch(CultureComparer words) => this.words = words;

    static readonly TextSearch Exact = new(StringComparison.Ordinal), Loose = new(StringComparison.OrdinalIgnoreCase);

    /// <summary>The search a comparer stands for; exact where none is given.</summary>
    public static TextSearch Of(Call call, int parameter) => call[parameter] switch
    {
        MNull => Exact,
        LibraryFunction { Name: "Comparer.Ordinal" } => Exact,
        LibraryFunction { Name: "Comparer.OrdinalIgnoreCase" } => Loose,
        CultureComparer comparer => new TextSearch(comparer),
        var other => throw MException.Expression("Texts are searched only with the comparers of the library.", other),
    };

    /// <summary>The first place where a text holds another; -1 where it does not.</summary>
    public int First(string text, string part)
    {
        if (words == null)
            return text.IndexOf(part, plain);
        foreach (var place in All(text, part))
            return place;
        return -1;
    }

    /// <summary>All places, one behind the other: none begins in another. An empty text is found before each character, and once in an empty one.</summary>
    public IEnumerable<int> All(string text, string part)
    {
        if (part.Length == 0)
        {
            for (var i = 0; i < Math.Max(text.Length, 1); i++)
                yield return i;
        }
        else if (words == null)
        {
            for (var at = text.IndexOf(part, plain); at >= 0; at = text.IndexOf(part, at + part.Length, plain))
                yield return at;
        }
        else
        {
            var (letters, key, next) = (words.Letters(text), words.Key(part), 0);
            for (var i = 0; i < letters.Count; i++)
            {
                if (letters[i].At < next || Fits(letters, i, key) is not { } length)
                    continue;
                yield return letters[i].At;
                next = letters[i].At + length;
            }
        }
    }

    public bool Starts(string text, string part) => words == null ? text.StartsWith(part, plain) : part.Length == 0 || text.Length > 0 && Fits(words.Letters(text), 0, words.Key(part)) != null;

    public bool Ends(string text, string part)
    {
        if (words == null)
            return text.EndsWith(part, plain);
        var (letters, key) = (words.Letters(text), words.Key(part));
        var left = key.Length;
        for (var i = letters.Count - 1; i >= 0 && left > 0; i--)
        {
            var last = letters[i].Key;
            if (last.Length > left || string.CompareOrdinal(key, left - last.Length, last, 0, last.Length) != 0)
                return false;
            left -= last.Length;
        }
        return left == 0;
    }

    /// <summary>
    /// How long a piece of a text is that begins at a letter and is the same as another text; null where there is none. A
    /// letter that stands for two is found only as a whole: ß holds ss and no s (measured).
    /// </summary>
    static int? Fits(List<Letter> letters, int from, string key)
    {
        var at = 0;
        for (var i = from; i < letters.Count && at < key.Length; i++)
        {
            var next = letters[i].Key;
            if (string.CompareOrdinal(key, at, next, 0, next.Length) != 0)
                return null;
            at += next.Length;
            if (at == key.Length)
                return letters[i].At + letters[i].Length - letters[from].At;
        }
        return key.Length == 0 ? 0 : null;
    }
}

/// <summary>A letter of a text with the marks that stand behind it: what it is to a comparer, where it is, and how many characters it takes.</summary>
readonly record struct Letter(string Key, int At, int Length);

/// <summary>A function that compares texts as a region orders words (<c>Comparer.FromCulture</c>).</summary>
sealed class CultureComparer(MFunctionType signature, CompareInfo words, bool ignoreCase) : MFunction
{
    /// <summary>
    /// Whether the region may have letters in other places than English has them, or letters of two (ch in Czech, aa in
    /// Danish, the i without a dot in Turkish): then plain letters are no short cut to the order of words.
    /// </summary>
    readonly bool hasOwnLetters = words.Name.Split('-')[0] is not ("" or "en" or "de" or "fr" or "it" or "es" or "pt" or "nl");

    readonly bool isTurkic = words.Name.Split('-')[0] is "tr" or "az";

    public override MFunctionType Signature => signature;

    /// <summary>Texts go by the alphabet of the region, as they do in the cells of a workbook; all else in the order lists are sorted in.</summary>
    public override MValue Invoke(params MValue[] arguments)
    {
        arguments = Checked(arguments);
        return MNumber.Of(Math.Sign(arguments[0] is MText a && arguments[1] is MText b ? Xlsx.Culture.Compare(words, a.Text, b.Text, !ignoreCase, hasOwnLetters) : Order.Compare(arguments[0], arguments[1])));
    }

    /// <summary>The letters of a text. Of characters that count for nothing nothing is left but their place.</summary>
    public List<Letter> Letters(string text)
    {
        var letters = new List<Letter>(text.Length);
        for (var i = 0; i < text.Length;)
        {
            var end = i + (char.IsSurrogatePair(text, i) ? 2 : 1);
            while (end < text.Length && CharUnicodeInfo.GetUnicodeCategory(text[end]) == UnicodeCategory.NonSpacingMark)
                end++;
            letters.Add(new Letter(Key(text[i..end]), i, end - i));
            i = end;
        }
        return letters;
    }

    /// <summary>What all texts share that are the same to the comparer.</summary>
    public string Key(string text)
    {
        if (ignoreCase && isTurkic)
        {
            // The letter I is the great form of ı, and i the small one of İ.
            text = text.Replace('I', '\u0131').Replace('\u0130', 'i');
        }
        return Xlsx.Culture.Letters(words, text, ignoreCase);
    }
}
