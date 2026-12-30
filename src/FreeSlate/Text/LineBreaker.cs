using System.Globalization;

namespace FreeSlate.Text;

/// <summary>
/// Line break opportunities, a pragmatic subset of UAX #14: after spaces and tabs, after hyphens and dashes
/// between letters, around CJK ideographs (respecting the kinsoku characters) and after zero-width spaces.
/// </summary>
public static class LineBreaker
{
    const string NoBreakBefore = "、。，．・：；？！ー）」』】〕〉》〙〗｝］…‥ゝゞヽヾぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ,.;:!?)]}%";
    const string NoBreakAfter = "（「『【〔〈《〘〖｛［([{";

    /// <summary>
    /// Punctuation that may hang past the end of a line (pPr hangingPunct): East Asian only (measured: a Latin line
    /// ending in "z." whose period would pass the end goes down with its word, LibreOffice's TextFittingComparisonWithMSO).
    /// </summary>
    public const string Hanging = "、。，．";

    /// <summary>
    /// The kinsoku characters of a language: those that may not begin a line, those that may not end one, and those
    /// of the first that may hang past the line's end instead.
    /// </summary>
    public sealed record Kinsoku(string NotFirst, string NotLast, string Hanging = "");

    /// <summary>breakAfter[i] is true if a line may end after text[i].</summary>
    /// <param name="kinsoku">
    /// The East Asian line breaking rules (pPr eaLnBrk): without them a line may break between any two East Asian
    /// characters, punctuation included (measured).
    /// </param>
    /// <param name="rules">
    /// The kinsoku characters, PowerPoint's where not given; with them East Asian punctuation and full-width forms
    /// break like ideographs (Word: a line may end between 。 and 「, measured with docx/local/ea-adjust).
    /// </param>
    /// <remarks>PowerPoint ignores the presentation's own kinsoku characters (p:kinsoku, measured).</remarks>
    public static bool[] Opportunities(string text, bool kinsoku = true, Kinsoku? rules = null)
    {
        var (notFirst, notLast) = rules is { } own ? (own.NotFirst, own.NotLast) : (NoBreakBefore, NoBreakAfter);
        var result = new bool[text.Length];
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            var next = i + 1 < text.Length ? text[i + 1] : '\0';
            if (next == '\0')
                break;
            if (!kinsoku && (IsEastAsian(c) || IsEastAsian(next)) && next is not (' ' or '\t'))
            {
                result[i] = true;
                continue;
            }
            if (notFirst.Contains(next) || notLast.Contains(c))
                continue;
            // Word breaks neither after spaces with a no-break space among them nor before one (measured with
            // docx/local/nb-15, nb-14: "X)" and NBSP SP, SP NBSP or NBSP NBSP SP before a word too long for the line keep
            // it there); its documents come with their line breaking rules.
            if (c is ' ' or '\t' or '​' or '­')
                result[i] = next is not (' ' or '\t') && !(rules != null && (next == ' ' || c == ' ' && NoBreakSpaceBefore(text, i)));
            else if (c is '-' or '‐' or '–' && i > 0 && char.IsLetter(text[i - 1]) && char.IsLetterOrDigit(next))
                result[i] = true;
            // An em dash takes a break after it, not before it (measured with docx/local/emd-*, eme-*: lines end with
            // "order—" and "1234—", or "order—even" goes on whole where "order" alone would fit, in modes 12 and 15;
            // LibreOffice's writerfilter-dmapper/floattable-hidemark), nor between two (UAX #14 LB17).
            else if (c == '—')
                result[i] = next is not (' ' or '\t' or '—');
            else if (IsIdeographic(c) || IsIdeographic(next) || rules != null && (IsEastAsian(c) || IsEastAsian(next)))
                result[i] = next is not (' ' or '\t');
        }
        return result;
    }

    const string OpeningSigns = "([{\u201E\u201A\u00BF\u00A1";
    const string QuotationSigns = "\"'\u2018\u2019\u201C\u201D\u00AB\u00BB\u2039\u203A";
    const string NumberSigns = "\\%+$\u20AC\u00A3\u00A5\u00A2\u00B0\u2030\u00B1\u2212\u2116\u2032\u2033";
    const string Points = ".,:;\u2044";

    /// <summary>
    /// Sets where lines of an OpenDocument file's text may end between letters and signs that are not East Asian, over the places
    /// found by Office's rules: LibreOffice's rules, those of UAX #14 but for some (measured: every pair of fifty signs behind letters and
    /// behind digits, the spaces beside them, in a text and a drawing, with fourteen languages alike). A line ends
    /// behind a slash only within the paragraph's first word and, where the paragraph is hyphenated, in others that are no addresses.
    /// </summary>
    /// <param name="from">Where the text begins, behind the paragraph's label.</param>
    /// <param name="hyphenated">Whether the paragraph is hyphenated.</param>
    internal static void OpenDocument(string text, bool[] breaks, int from = 0, bool hyphenated = false)
    {
        var first = true;
        for (var i = from; i + 1 < text.Length; i++)
        {
            var (sign, next) = (text[i], text[i + 1]);
            if (sign is ' ' or '\t' or '\n' or '\f' or '\v')
                first = false;
            if (sign == ' ' && next == '\u2060')
                breaks[i] = false;
            if (next == ' ' || Apart(sign) || Apart(next))
                continue;
            breaks[i] = sign == ' ' ? EndsAtSpace(text, i, from) : sign == '/'
                ? (first || hyphenated && WordGoesOn(text, i + 1) && !IsAddress(text, i)) && Kind(next) != '-' && !(char.IsDigit(next) && FollowsNumber(text, i, from, signs: false))
                : EndsBetween(text, i, from);
        }
    }

    /// <summary>What has rules of its own: East Asian letters, objects, what stands for breaks and tabs, joiners and what no line shows.</summary>
    static bool Apart(char c) => c is '\t' or '\n' or '\f' or '\v' or '\uFFFC' or '\u00AD' or '\u200B' or '\u2060' || char.IsSurrogate(c) || IsEastAsian(c);

    /// <summary>What a line that ends before a character would begin with: a digit (8), a sign of numbers ($), an opening one ((), a dash (_), what begins no line (-), else a letter (a).</summary>
    static char Kind(char c) => c switch
    {
        '\u2010' or '\u2013' or '\u2014' => '_',
        '-' or '/' or '|' or '!' or '?' or ')' or ']' or '}' or '\u2026' or '\u00A0' => '-',
        _ when char.IsDigit(c) => '8',
        _ when NumberSigns.Contains(c) => '$',
        _ when OpeningSigns.Contains(c) => '(',
        _ when Points.Contains(c) || QuotationSigns.Contains(c) => '-',
        _ => 'a',
    };

    /// <summary>Whether a line may end behind the space at <paramref name="i"/>: not before a sign that closes or ends something nor behind one that opens.</summary>
    static bool EndsAtSpace(string text, int i, int from)
    {
        var next = text[i + 1];
        if (next is '/' or '!' or '?' or ')' or ']' or '}' || Points.Contains(next) && !(i + 2 < text.Length && char.IsDigit(text[i + 2])))
            return false;
        while (i > from && text[i] == ' ')
            i--;
        return !OpeningSigns.Contains(text[i]);
    }

    static bool EndsBetween(string text, int i, int from)
    {
        var (sign, next) = (text[i], text[i + 1]);
        var kind = Kind(next);
        bool Digit() => i > from && char.IsDigit(text[i - 1]);
        switch (sign)
        {
            case '-':
                // A hyphen that begins a word belongs to it, as one between a letter and a digit does and one behind a Hebrew letter.
                return kind switch
                {
                    '8' => FollowsNumber(text, i, from, signs: true),
                    '-' => (next == '-' || Points.Contains(next)) && FollowsNumber(text, i, from, signs: true),
                    'a' => i > from && !char.IsWhiteSpace(text[i - 1]) && text[i - 1] is not (>= '\u05D0' and <= '\u05F2') || i > from && text[i - 1] == '\u00A0',
                    _ => true,
                };
            case '!' or '?' or '|' or '}' or '\u2026' or '\u2013':
                return kind != '-';
            case '\u2014':
                return kind != '-' && next != sign;
            case '\u2010':
                return kind is not ('-' or 'a');
            case ')' or ']':
                return kind is '(' or '_' || kind == '$' && !Digit();
        }
        if (Points.Contains(sign))
            return kind is '(' or '_' || kind == '$' && !Digit();
        if (NumberSigns.Contains(sign))
            return kind is '$' or '_' || kind == '(' && !Digit();
        return kind == '_' && sign != '\u00A0' && !OpeningSigns.Contains(sign) && !QuotationSigns.Contains(sign);
    }

    /// <summary>Whether a number ends before <paramref name="i"/>: digits with points, commas and slashes, with <paramref name="signs"/> also a bracket and a sign behind them.</summary>
    static bool FollowsNumber(string text, int i, int from, bool signs)
    {
        var k = i - 1;
        if (signs && k >= from && NumberSigns.Contains(text[k]))
            k--;
        if (signs && k >= from && text[k] is ')' or ']' or '}')
            k--;
        while (k >= from && (Points.Contains(text[k]) || text[k] == '/'))
            k--;
        return k >= from && char.IsDigit(text[k]);
    }

    /// <summary>Whether two letters or more of a word stand from <paramref name="start"/> on, not counting the signs at its end.</summary>
    static bool WordGoesOn(string text, int start)
    {
        var end = start;
        while (end < text.Length && !char.IsWhiteSpace(text[end]))
            end++;
        while (end > start && !char.IsLetterOrDigit(text[end - 1]))
            end--;
        return end - start > 1;
    }

    /// <summary>Whether a letter belongs to an address of the web or of mail, which OpenDocument texts do not hyphenate (measured with LibreOffice).</summary>
    internal static bool IsAddress(string text, int at)
    {
        var (start, end) = (at, at);
        while (start > 0 && !char.IsWhiteSpace(text[start - 1]))
            start--;
        while (end < text.Length && !char.IsWhiteSpace(text[end]))
            end++;
        var word = text.AsSpan(start, end - start).TrimStart("(<[\"'\u201C\u201E\u2018");
        return word.Contains("://", StringComparison.Ordinal) || word.StartsWith("www.", StringComparison.OrdinalIgnoreCase) || word.IndexOf('@') > 0;
    }

    /// <summary>Whether the run of spaces ending at <paramref name="end"/> holds a no-break space.</summary>
    static bool NoBreakSpaceBefore(string text, int end)
    {
        for (var k = end; k >= 0 && text[k] is ' ' or ' '; k--)
        {
            if (text[k] == ' ')
                return true;
        }
        return false;
    }

    /// <summary>Ideographs, kana and the East Asian punctuation and full-width forms.</summary>
    static bool IsEastAsian(char c) => IsIdeographic(c) || c is >= '\u3000' and <= '\u303F' || c is >= '\uFF00' and <= '\uFFEF';

    public static bool IsIdeographic(char c) => c switch
    {
        >= '⺀' and <= '⿟' => true,   // CJK radicals
        >= '぀' and <= 'ヿ' => true,   // Hiragana, Katakana
        >= '㐀' and <= '䶿' => true,   // CJK extension A
        >= '一' and <= '鿿' => true,   // CJK unified ideographs
        >= '가' and <= '힯' => false,  // Hangul syllables break at spaces like Latin
        >= '豈' and <= '﫿' => true,   // CJK compatibility ideographs
        >= '＀' and <= '￯' => CharUnicodeInfo.GetUnicodeCategory(c) is UnicodeCategory.OtherLetter,
        _ => false,
    };
}
