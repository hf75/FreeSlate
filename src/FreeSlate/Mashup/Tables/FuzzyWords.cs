using System.Globalization;
using System.Numerics;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// How texts that are matched by likeness are taken apart into words, and what a word costs that is written otherwise. Excel
/// tells nothing of it; the rules here are those its answers follow, measured to four or five digits by searching for the
/// threshold at which a pair is no longer found (questions/m/tables-fuzzy.txt).
/// </summary>
static class FuzzyWords
{
    /// <summary>What it costs that words are put together otherwise ("red apple", "redapple"), or that one stands for another by a table of such.</summary>
    public const double Joined = 0.05;

    /// <summary>Words longer than this are the same or not.</summary>
    const int Longest = 256;

    /// <summary>
    /// The words of a text: apart at white space and punctuation ("o'neil", "a.b"), letters without their marks ("café" is
    /// "cafe", but "ø" stays), numbers without zeros in front. Other signs do not take a word apart ("a+b"), go where they
    /// stand at a number ("$5", "5€") and are no words alone. A fraction (½) is one of its own.
    /// </summary>
    public static void Add(List<FuzzyWord> words, string text, int column, bool ignoresCase)
    {
        if (!Ascii.IsValid(text))
            text = text.Normalize(NormalizationForm.FormD);
        var word = new StringBuilder();
        foreach (var c in text)
        {
            switch (Kind(c))
            {
                case Sort.Mark:
                    break;
                case Sort.Between:
                    End();
                    break;
                case Sort.Alone:
                    End();
                    words.Add(new FuzzyWord(c.ToString(), column));
                    break;
                default:
                    word.Append(ignoresCase ? char.ToLowerInvariant(c) : c);
                    break;
            }
        }
        End();

        void End()
        {
            if (word.Length == 0)
                return;
            var made = word.ToString().Normalize();
            word.Clear();
            var (from, to) = (0, made.Length);
            while (from < to && Kind(made[from]) == Sort.Sign)
                from++;
            while (to > from && Kind(made[to - 1]) == Sort.Sign)
                to--;
            if (from == to)
                return;
            if (IsNumber(made.AsSpan(from, to - from)))
            {
                var number = made.AsSpan(from, to - from).TrimStart('0');
                made = number.Length > 0 ? number.ToString() : made[from..to];
            }
            words.Add(new FuzzyWord(made, column));
        }
    }

    enum Sort { Letter, Sign, Mark, Between, Alone }

    static Sort Kind(char c)
    {
        if (char.IsAsciiLetterOrDigit(c))
            return Sort.Letter;
        // These two were signs, not punctuation, when Excel's tables of characters were made.
        if (c is '§' or '¶')
            return Sort.Sign;
        return CharUnicodeInfo.GetUnicodeCategory(c) switch
        {
            UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark => Sort.Mark,
            UnicodeCategory.MathSymbol or UnicodeCategory.CurrencySymbol or UnicodeCategory.ModifierSymbol or UnicodeCategory.OtherSymbol => Sort.Sign,
            UnicodeCategory.OtherNumber => Sort.Alone,
            UnicodeCategory.SpaceSeparator or UnicodeCategory.LineSeparator or UnicodeCategory.ParagraphSeparator or UnicodeCategory.Control or UnicodeCategory.Format
                or UnicodeCategory.ConnectorPunctuation or UnicodeCategory.DashPunctuation or UnicodeCategory.OpenPunctuation or UnicodeCategory.ClosePunctuation
                or UnicodeCategory.InitialQuotePunctuation or UnicodeCategory.FinalQuotePunctuation or UnicodeCategory.OtherPunctuation => Sort.Between,
            _ => Sort.Letter,
        };
    }

    public static bool IsNumber(ReadOnlySpan<char> word) => !word.ContainsAnyExceptInRange('0', '9');

    /// <summary>Whether a word may be written together with its neighbours: none with digits, none of the signs of Chinese (measured).</summary>
    public static bool IsJoined(string word)
    {
        foreach (var c in word)
        {
            if (char.IsDigit(c) || c is >= '\u3400' and <= '\u9FFF' or >= '\uF900' and <= '\uFAFF')
                return false;
        }
        return true;
    }

    /// <summary>Which characters a word has, for a first look at whether another can be like it.</summary>
    public static ulong Signature(string word)
    {
        ulong signature = 0;
        foreach (var c in word)
            signature |= 1UL << (c & 63);
        return signature;
    }

    /// <summary>What part of the letters may be otherwise: 7 of 20 may, 6 of 17 not (measured).</summary>
    const double Most = 0.35;

    /// <summary>How many letters more or less a word may have that is like one of a length.</summary>
    public static int Reach(int length) => (int)((length + 2) * Most + 1e-9);

    /// <summary>
    /// What it costs to take the word on the right for that on the left, which is some edits away from it: with n letters on the
    /// left and x edits it is (w^(x/n) - 1) / w, where w is 2, but 16 where the words begin with different letters. Numbers
    /// count as if they had two digits more; which digit is another makes no difference.
    /// </summary>
    public static double Cost(string left, string right, int edits)
    {
        var weight = left[0] == right[0] || IsNumber(left) && IsNumber(right) ? 2.0 : 16;
        return (Math.Pow(weight, Part(left, right, edits)) - 1) / weight;
    }

    static double Part(string left, string right, int edits) => edits / 10.0 / (IsNumber(left) && IsNumber(right) ? left.Length + 2 : left.Length);

    /// <summary>
    /// How many edits the word on the right is away from that on the left, in tenths; null where they are not alike. A letter
    /// put in, left out or exchanged is one. Two neighbours that changed places are 0.9, the first two 1.4 (of numbers 1 and
    /// 1.5).
    /// </summary>
    /// <remarks>
    /// A letter that moved by two places is one too, not two: "abdecfghij" and "abecdfghij" are as near to "abcdefghij" as
    /// "abdefghij" is. The second one it passed may be another (two edits: "abdxcfghij", "abecxfghij"), the first may not
    /// (three: "abexdfghij"). That is so for numbers, and for words from the third letter on (all measured).
    /// </remarks>
    public static int? Edits(string left, string right)
    {
        if (left == right)
            return 0;
        var (n, m) = (left.Length, right.Length);
        if (Math.Max(n, m) > Longest || Math.Abs(n - m) > Reach(n))
            return null;
        // What both begin and end with alike costs nothing.
        var (start, end) = (left.AsSpan().CommonPrefixLength(right), 0);
        while (end < Math.Min(n, m) - start && left[n - 1 - end] == right[m - 1 - end])
            end++;
        var edits = Apart(left.AsSpan(start, n - start - end), right.AsSpan(start, m - start - end), start, IsNumber(left) && IsNumber(right));
        return Part(left, right, edits) <= Most + 1e-9 ? edits : null;
    }

    /// <summary>How far two texts are apart that stand behind the same letters.</summary>
    static int Apart(ReadOnlySpan<char> left, ReadOnlySpan<char> right, int start, bool areNumbers)
    {
        var (n, m) = (left.Length, right.Length);
        if (n == 0 || m == 0)
            return 10 * (n + m);
        // How far what is left of both from each place on is apart: for a place on the left and the three after it.
        var width = m + 1;
        Span<int> rows = stackalloc int[4 * (Longest + 1)];
        var next = rows[..width];
        var after = rows.Slice(width, width);
        var third = rows.Slice(2 * width, width);
        var rest = rows.Slice(3 * width, width);
        for (var j = 0; j <= m; j++)
            next[j] = 10 * (m - j);
        for (var i = n - 1; i >= 0; i--)
        {
            rest[m] = 10 * (n - i);
            for (var j = m - 1; j >= 0; j--)
            {
                var least = Math.Min(Math.Min(next[j], rest[j + 1]) + 10, next[j + 1] + (left[i] == right[j] ? 0 : 10));
                if (i + 1 < n && j + 1 < m && left[i] == right[j + 1] && left[i + 1] == right[j])
                    least = Math.Min(least, after[j + 2] + (areNumbers ? 10 : 9) + (start + i + j == 0 ? 5 : 0));
                if (i + 2 < n && j + 2 < m && (areNumbers || start + Math.Min(i, j) >= 2))
                {
                    if (left[i] == right[j + 2] && left[i + 1] == right[j])
                        least = Math.Min(least, third[j + 3] + (left[i + 2] == right[j + 1] ? 10 : 20));
                    if (left[i] == right[j + 1] && left[i + 2] == right[j])
                        least = Math.Min(least, third[j + 3] + (left[i + 1] == right[j + 2] ? 10 : 20));
                }
                rest[j] = least;
            }
            var free = third;
            third = after;
            after = next;
            next = rest;
            rest = free;
        }
        return next[0];
    }

    /// <summary>The least that turns a word with some characters into one with others.</summary>
    public static int LeastEdits(ulong left, ulong right) => Math.Max(BitOperations.PopCount(left & ~right), BitOperations.PopCount(right & ~left));
}
