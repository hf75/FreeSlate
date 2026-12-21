using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Calc;

/// <summary>A set of Unicode code points, as sorted ranges that neither overlap nor touch.</summary>
sealed class PcreSet
{
    /// <summary>First, last, first, last and so on.</summary>
    readonly int[] bounds;

    PcreSet(int[] bounds) => this.bounds = bounds;

    public static readonly PcreSet None = new([]);
    public static readonly PcreSet All = new([0, 0x10FFFF]);

    public int Count => bounds.Length / 2;

    public int First(int range) => bounds[2 * range];

    public int Last(int range) => bounds[2 * range + 1];

    public bool IsEmpty => bounds.Length == 0;

    public static PcreSet Of(int c) => new([c, c]);

    public static PcreSet Of(int first, int last) => new([first, last]);

    /// <summary>A set of ranges given in any order, overlapping or not.</summary>
    public static PcreSet Of(List<(int First, int Last)> ranges)
    {
        if (ranges.Count == 0)
            return None;
        ranges.Sort();
        var merged = new List<int>(ranges.Count * 2);
        var (first, last) = ranges[0];
        for (var i = 1; i < ranges.Count; i++)
        {
            var (f, l) = ranges[i];
            if (f <= last + 1)
            {
                if (l > last)
                    last = l;
                continue;
            }
            merged.Add(first);
            merged.Add(last);
            (first, last) = (f, l);
        }
        merged.Add(first);
        merged.Add(last);
        return new([.. merged]);
    }

    /// <summary>A set of single code points and ranges written as pairs: 0x41, 0x5A, 0x61, 0x7A.</summary>
    public static PcreSet Pairs(params int[] pairs)
    {
        var ranges = new List<(int, int)>(pairs.Length / 2);
        for (var i = 0; i < pairs.Length; i += 2)
            ranges.Add((pairs[i], pairs[i + 1]));
        return Of(ranges);
    }

    /// <summary>The set's ASCII characters as bits, computed when first asked for.</summary>
    ulong[]? ascii;

    public bool Contains(int c)
    {
        if (c < 128)
        {
            var bits = Volatile.Read(ref ascii) ?? AsciiBits();
            return (bits[c >> 6] >> (c & 63) & 1) != 0;
        }
        return Search(c);
    }

    ulong[] AsciiBits()
    {
        var bits = new ulong[2];
        for (var k = 0; k < 128; k++)
            if (Search(k))
                bits[k >> 6] |= 1UL << (k & 63);
        Volatile.Write(ref ascii, bits);
        return bits;
    }

    bool Search(int c)
    {
        var (low, high) = (0, Count - 1);
        while (low <= high)
        {
            var middle = (low + high) >> 1;
            if (c < First(middle))
                high = middle - 1;
            else if (c > Last(middle))
                low = middle + 1;
            else
                return true;
        }
        return false;
    }

    /// <summary>The one code point of the set, if it has one only.</summary>
    public bool IsSingle(out int c)
    {
        c = Count == 1 && First(0) == Last(0) ? First(0) : -1;
        return c >= 0;
    }

    public PcreSet Union(PcreSet other)
    {
        if (other.IsEmpty)
            return this;
        if (IsEmpty)
            return other;
        var ranges = new List<(int, int)>(Count + other.Count);
        for (var i = 0; i < Count; i++)
            ranges.Add((First(i), Last(i)));
        for (var i = 0; i < other.Count; i++)
            ranges.Add((other.First(i), other.Last(i)));
        return Of(ranges);
    }

    public PcreSet Complement()
    {
        var result = new List<int>(bounds.Length + 2);
        var next = 0;
        for (var i = 0; i < Count; i++)
        {
            if (First(i) > next)
            {
                result.Add(next);
                result.Add(First(i) - 1);
            }
            next = Last(i) + 1;
        }
        if (next <= 0x10FFFF)
        {
            result.Add(next);
            result.Add(0x10FFFF);
        }
        return new([.. result]);
    }

    public PcreSet Intersect(PcreSet other) => Complement().Union(other.Complement()).Complement();

    public PcreSet Minus(PcreSet other) => Intersect(other.Complement());

    /// <summary>What is in one of the two sets but not in both.</summary>
    public PcreSet Exclusive(PcreSet other) => Minus(other).Union(other.Minus(this));
}

/// <summary>
/// The Unicode data the regular expressions of REGEXTEST, REGEXEXTRACT and REGEXREPLACE need: general categories,
/// letters that differ by case only, and the parts of grapheme clusters. Excel uses PCRE2 with UTF and UCP, whose
/// classes this follows (pcre2pattern: "\w any character that matches \p{L} or \p{N}, plus underscore", in UCP mode
/// with Mn and Pc too; measured: ² and U+0301 are word characters, U+200C is not).
/// </summary>
static class PcreUnicode
{
    static PcreSet[]? categories;
    static CaseTable? cases;
    static PcreSet? lettersSet;
    static PcreSet? casedLettersSet;
    static PcreSet? marksSet;
    static PcreSet? numbersSet;
    static PcreSet? punctuationSet;
    static PcreSet? symbolsSet;
    static PcreSet? separatorsSet;
    static PcreSet? othersSet;
    static PcreSet? spaceSet;
    static PcreSet? wordSet;
    static PcreSet? digitsSet;
    static PcreSet? graphemeExtendSet;
    static PcreSet? graphemeSpacingMarkSet;
    static PcreSet? graphemeControlSet;
    static PcreSet? hangulLVTSet;
    static PcreSet? graphSet;
    static PcreSet? hangulLVSet;

    /// <summary>The code points of one general category, as .NET knows them.</summary>
    public static PcreSet Category(UnicodeCategory category) => Categories()[(int)category];

    static PcreSet[] Categories()
    {
        var known = categories;
        if (known != null)
            return known;
        var ranges = new List<(int, int)>[30];
        for (var k = 0; k < ranges.Length; k++)
            ranges[k] = [];
        var (start, current) = (0, (int)CharUnicodeInfo.GetUnicodeCategory(0));
        for (var c = 1; c <= 0x110000; c++)
        {
            var category = c == 0x110000 ? -1 : (int)CharUnicodeInfo.GetUnicodeCategory(c);
            if (category == current)
                continue;
            ranges[current].Add((start, c - 1));
            (start, current) = (c, category);
        }
        known = new PcreSet[ranges.Length];
        for (var k = 0; k < ranges.Length; k++)
            known[k] = PcreSet.Of(ranges[k]);
        categories = known;
        return known;
    }

    static PcreSet Categories(params UnicodeCategory[] list)
    {
        var set = PcreSet.None;
        foreach (var category in list)
            set = set.Union(Category(category));
        return set;
    }

    public static PcreSet Letters => lettersSet ??= Categories(UnicodeCategory.UppercaseLetter, UnicodeCategory.LowercaseLetter,
        UnicodeCategory.TitlecaseLetter, UnicodeCategory.ModifierLetter, UnicodeCategory.OtherLetter);

    /// <summary>L&amp;: the letters that have a case.</summary>
    public static PcreSet CasedLetters => casedLettersSet ??= Categories(UnicodeCategory.UppercaseLetter, UnicodeCategory.LowercaseLetter,
        UnicodeCategory.TitlecaseLetter);

    public static PcreSet Marks => marksSet ??= Categories(UnicodeCategory.NonSpacingMark, UnicodeCategory.SpacingCombiningMark,
        UnicodeCategory.EnclosingMark);

    public static PcreSet Numbers => numbersSet ??= Categories(UnicodeCategory.DecimalDigitNumber, UnicodeCategory.LetterNumber,
        UnicodeCategory.OtherNumber);

    public static PcreSet Punctuation => punctuationSet ??= Categories(UnicodeCategory.ConnectorPunctuation, UnicodeCategory.DashPunctuation,
        UnicodeCategory.OpenPunctuation, UnicodeCategory.ClosePunctuation, UnicodeCategory.InitialQuotePunctuation,
        UnicodeCategory.FinalQuotePunctuation, UnicodeCategory.OtherPunctuation);

    public static PcreSet Symbols => symbolsSet ??= Categories(UnicodeCategory.MathSymbol, UnicodeCategory.CurrencySymbol,
        UnicodeCategory.ModifierSymbol, UnicodeCategory.OtherSymbol);

    public static PcreSet Separators => separatorsSet ??= Categories(UnicodeCategory.SpaceSeparator, UnicodeCategory.LineSeparator,
        UnicodeCategory.ParagraphSeparator);

    public static PcreSet Others => othersSet ??= Categories(UnicodeCategory.Control, UnicodeCategory.Format, UnicodeCategory.Surrogate,
        UnicodeCategory.PrivateUse, UnicodeCategory.OtherNotAssigned);

    /// <summary>\h: the horizontal blanks PCRE2 lists.</summary>
    public static readonly PcreSet Horizontal = PcreSet.Pairs(0x09, 0x09, 0x20, 0x20, 0xA0, 0xA0, 0x1680, 0x1680,
        0x180E, 0x180E, 0x2000, 0x200A, 0x202F, 0x202F, 0x205F, 0x205F, 0x3000, 0x3000);

    /// <summary>\v: the vertical blanks PCRE2 lists.</summary>
    public static readonly PcreSet Vertical = PcreSet.Pairs(0x0A, 0x0D, 0x85, 0x85, 0x2028, 0x2029);

    /// <summary>\s with UCP: \p{Z}, \h and \v (measured: U+180E is one, U+200B and U+FEFF are not).</summary>
    public static PcreSet Space => spaceSet ??= Separators.Union(Horizontal).Union(Vertical);

    /// <summary>\w with UCP: letters, numbers, nonspacing marks and connector punctuation.</summary>
    public static PcreSet Word => wordSet ??= Letters.Union(Numbers).Union(Category(UnicodeCategory.NonSpacingMark))
        .Union(Category(UnicodeCategory.ConnectorPunctuation));

    public static PcreSet Digits => digitsSet ??= Category(UnicodeCategory.DecimalDigitNumber);

    public static readonly PcreSet AsciiDigits = PcreSet.Of('0', '9');
    public static readonly PcreSet AsciiWord = PcreSet.Pairs('0', '9', 'A', 'Z', '_', '_', 'a', 'z');
    public static readonly PcreSet AsciiSpace = PcreSet.Pairs(0x09, 0x0D, 0x20, 0x20);

    /// <summary>
    /// A POSIX class by its name, with UCP as pcre2pattern describes it, or restricted to ASCII; null for a name PCRE2
    /// does not know. Measured: [[:punct:]] takes "$" and "+", not "€"; [[:xdigit:]] takes "Ａ", not "٠"; [[:graph:]]
    /// takes U+0301 and U+00AD.
    /// </summary>
    public static PcreSet? Posix(string name, bool ascii, bool asciiDigits)
    {
        if (ascii)
        {
            return name switch
            {
                "alpha" => PcreSet.Pairs('A', 'Z', 'a', 'z'),
                "lower" => PcreSet.Of('a', 'z'),
                "upper" => PcreSet.Of('A', 'Z'),
                "alnum" => PcreSet.Pairs('0', '9', 'A', 'Z', 'a', 'z'),
                "ascii" => PcreSet.Of(0, 0x7F),
                "blank" => PcreSet.Pairs(0x09, 0x09, 0x20, 0x20),
                "cntrl" => PcreSet.Pairs(0x00, 0x1F, 0x7F, 0x7F),
                "digit" => AsciiDigits,
                "graph" => PcreSet.Of(0x21, 0x7E),
                "print" => PcreSet.Of(0x20, 0x7E),
                "punct" => PcreSet.Pairs(0x21, 0x2F, 0x3A, 0x40, 0x5B, 0x60, 0x7B, 0x7E),
                "space" => AsciiSpace,
                "word" => AsciiWord,
                "xdigit" => PcreSet.Pairs('0', '9', 'A', 'F', 'a', 'f'),
                _ => null,
            };
        }
        return name switch
        {
            "alpha" => Letters,
            "lower" => Category(UnicodeCategory.LowercaseLetter),
            "upper" => Category(UnicodeCategory.UppercaseLetter),
            "alnum" => Letters.Union(Numbers),
            "ascii" => PcreSet.Of(0, 0x7F),
            "blank" => Horizontal,
            "cntrl" => Category(UnicodeCategory.Control),
            "digit" => asciiDigits ? AsciiDigits : Digits,
            "graph" => Graph,
            "print" => Graph.Union(Category(UnicodeCategory.SpaceSeparator)),
            "punct" => Punctuation.Union(Symbols.Intersect(PcreSet.Of(0, 0xFF))),
            "space" => Space,
            "word" => Word,
            "xdigit" => asciiDigits ? PcreSet.Pairs('0', '9', 'A', 'F', 'a', 'f')
                : PcreSet.Pairs('0', '9', 'A', 'F', 'a', 'f', 0xFF10, 0xFF19, 0xFF21, 0xFF26, 0xFF41, 0xFF46),
            _ => null,
        };
    }

    /// <summary>[:graph:]: L, M, N, P, S and Cf, but U+061C, U+180E and U+2066 to U+2069.</summary>
    static PcreSet Graph => graphSet ??= Letters.Union(Marks).Union(Numbers).Union(Punctuation).Union(Symbols)
        .Union(Category(UnicodeCategory.Format)).Minus(PcreSet.Pairs(0x061C, 0x061C, 0x180E, 0x180E, 0x2066, 0x2069));

    /// <summary>
    /// A property \p{...} names, by its name with blanks, underscores and hyphens left out and in lower case: the
    /// general categories by their short names, L&amp;, Any and PCRE2's own Xan, Xps, Xsp, Xwd and Xuc. Null for any
    /// other: scripts and the other properties of Unicode, which .NET has no data for, and names PCRE2 does not know.
    /// </summary>
    public static PcreSet? Property(string name)
    {
        switch (name)
        {
            case "any":
                return PcreSet.All;
            case "l&":
            case "lc":
                return CasedLetters;
            case "xan":
                return Letters.Union(Numbers);
            case "xps":
            case "xsp":
                return Space;
            case "xwd":
                return Word;
            case "xuc":
                // The characters a universal character name may stand for in C++: $, @, ` and from U+00A0 on.
                return PcreSet.Pairs('$', '$', '@', '@', '`', '`', 0xA0, 0xD7FF, 0xE000, 0x10FFFF);
            case "ascii":
                return PcreSet.Of(0, 0x7F);
            case "l":
                return Letters;
            case "m":
                return Marks;
            case "n":
                return Numbers;
            case "p":
                return Punctuation;
            case "s":
                return Symbols;
            case "z":
                return Separators;
            case "c":
                return Others;
        }
        var category = name switch
        {
            "lu" => UnicodeCategory.UppercaseLetter,
            "ll" => UnicodeCategory.LowercaseLetter,
            "lt" => UnicodeCategory.TitlecaseLetter,
            "lm" => UnicodeCategory.ModifierLetter,
            "lo" => UnicodeCategory.OtherLetter,
            "mn" => UnicodeCategory.NonSpacingMark,
            "mc" => UnicodeCategory.SpacingCombiningMark,
            "me" => UnicodeCategory.EnclosingMark,
            "nd" => UnicodeCategory.DecimalDigitNumber,
            "nl" => UnicodeCategory.LetterNumber,
            "no" => UnicodeCategory.OtherNumber,
            "zs" => UnicodeCategory.SpaceSeparator,
            "zl" => UnicodeCategory.LineSeparator,
            "zp" => UnicodeCategory.ParagraphSeparator,
            "cc" => UnicodeCategory.Control,
            "cf" => UnicodeCategory.Format,
            "cs" => UnicodeCategory.Surrogate,
            "co" => UnicodeCategory.PrivateUse,
            "cn" => UnicodeCategory.OtherNotAssigned,
            "pc" => UnicodeCategory.ConnectorPunctuation,
            "pd" => UnicodeCategory.DashPunctuation,
            "ps" => UnicodeCategory.OpenPunctuation,
            "pe" => UnicodeCategory.ClosePunctuation,
            "pi" => UnicodeCategory.InitialQuotePunctuation,
            "pf" => UnicodeCategory.FinalQuotePunctuation,
            "po" => UnicodeCategory.OtherPunctuation,
            "sm" => UnicodeCategory.MathSymbol,
            "sc" => UnicodeCategory.CurrencySymbol,
            "sk" => UnicodeCategory.ModifierSymbol,
            "so" => UnicodeCategory.OtherSymbol,
            _ => (UnicodeCategory)(-1),
        };
        return (int)category < 0 ? null : Category(category);
    }

    /// <summary>
    /// For each code point that has others differing by case only, all of them. Built from .NET's simple case
    /// mappings, which put the letters together the way Unicode's simple case folding does (measured: K, k and the
    /// Kelvin sign, s, S and ſ, σ, ς and Σ, µ, μ and Μ match each other without case), with three pairs that fold
    /// alike without mapping to each other; İ and ı stay alone, as in PCRE2 (measured: neither matches i or I).
    /// </summary>
    sealed class CaseTable(Dictionary<int, int[]> map, int[] keys)
    {
        public readonly Dictionary<int, int[]> Map = map;
        public readonly int[] Keys = keys;
    }

    static Dictionary<int, int[]> Cases() => (cases ??= BuildCases()).Map;

    static CaseTable BuildCases()
    {
        var parent = new Dictionary<int, int>();
        int Root(int c)
        {
            while (parent.TryGetValue(c, out var up) && up != c)
                c = up;
            return c;
        }
        void Join(int a, int b)
        {
            if (a == b || a is 0x130 or 0x131 || b is 0x130 or 0x131)
                return;
            var (x, y) = (Root(a), Root(b));
            if (!parent.ContainsKey(x))
                parent[x] = x;
            if (!parent.ContainsKey(y))
                parent[y] = y;
            if (x != y)
                parent[Math.Max(x, y)] = Math.Min(x, y);
        }
        for (var c = 0; c <= 0x1FFFF; c++)
        {
            if (c is >= 0xD800 and <= 0xDFFF)
                continue;
            var rune = new Rune(c);
            Join(c, Rune.ToUpperInvariant(rune).Value);
            Join(c, Rune.ToLowerInvariant(rune).Value);
        }
        Join(0x0390, 0x1FD3);
        Join(0x03B0, 0x1FE3);
        Join(0xFB05, 0xFB06);
        var groups = new Dictionary<int, List<int>>();
        foreach (var c in parent.Keys)
        {
            var root = Root(c);
            if (!groups.TryGetValue(root, out var members))
                groups[root] = members = [];
            members.Add(c);
        }
        var known = new Dictionary<int, int[]>();
        foreach (var members in groups.Values)
        {
            if (members.Count < 2)
                continue;
            members.Sort();
            var array = members.ToArray();
            foreach (var c in array)
                known[c] = array;
        }
        var keys = known.Keys.ToArray();
        Array.Sort(keys);
        return new CaseTable(known, keys);
    }

    /// <summary>
    /// A set with every letter that differs from one of its own by case only. With <paramref name="restrict"/>
    /// ((?r), PCRE2_EXTRA_CASELESS_RESTRICT) an ASCII letter and one beyond ASCII never stand for each other.
    /// </summary>
    public static PcreSet Caseless(PcreSet set, bool restrict)
    {
        var table = cases ??= BuildCases();
        var (all, keys) = (table.Map, table.Keys);
        List<(int, int)>? added = null;
        foreach (var c in keys)
        {
            if (!set.Contains(c))
                continue;
            foreach (var other in all[c])
            {
                if (other == c || restrict && (c < 0x80) != (other < 0x80))
                    continue;
                (added ??= []).Add((other, other));
            }
        }
        return added == null ? set : set.Union(PcreSet.Of(added));
    }

    /// <summary>The letters that differ from one by case only, itself among them.</summary>
    public static PcreSet Caseless(int c, bool restrict)
    {
        if (!Cases().TryGetValue(c, out var all))
            return PcreSet.Of(c);
        var ranges = new List<(int, int)>(all.Length);
        foreach (var other in all)
            if (other == c || !restrict || (c < 0x80) == (other < 0x80))
                ranges.Add((other, other));
        return PcreSet.Of(ranges);
    }

    /// <summary>Whether two code points differ by case only (or are the same).</summary>
    public static bool SameCaseless(int a, int b, bool restrict)
    {
        if (a == b)
            return true;
        if (restrict && (a < 0x80) != (b < 0x80))
            return false;
        return Cases().TryGetValue(a, out var all) && Array.IndexOf(all, b) >= 0;
    }

    // ------------------------------------------------------------------------------------------------------------
    // The parts of a grapheme cluster (\X), after UAX #29 as PCRE2 applies it: measured, a Devanagari conjunct is
    // two clusters (the rule GB9c is not applied), an emoji with skin tone, a family joined by ZWJ and a pair of
    // regional indicators are one each. .NET has no grapheme cluster break property; these sets come from the
    // general categories and the short lists of UAX #29 itself.

    /// <summary>Extend: nonspacing and enclosing marks, ZWNJ, the emoji modifiers, tags and the spacing marks that extend.</summary>
    public static PcreSet GraphemeExtend => graphemeExtendSet ??= Category(UnicodeCategory.NonSpacingMark)
        .Union(Category(UnicodeCategory.EnclosingMark))
        .Union(PcreSet.Pairs(0x200C, 0x200C, 0xFF9E, 0xFF9F, 0x1F3FB, 0x1F3FF, 0xE0020, 0xE007F))
        .Union(ExtendingSpacingMarks);

    static readonly PcreSet ExtendingSpacingMarks = PcreSet.Pairs(0x09BE, 0x09BE, 0x09D7, 0x09D7, 0x0B3E, 0x0B3E,
        0x0B57, 0x0B57, 0x0BBE, 0x0BBE, 0x0BD7, 0x0BD7, 0x0CC2, 0x0CC2, 0x0CD5, 0x0CD6, 0x0D3E, 0x0D3E, 0x0D57, 0x0D57,
        0x0DCF, 0x0DCF, 0x0DDF, 0x0DDF, 0x1B35, 0x1B35, 0x302E, 0x302F, 0x1133E, 0x1133E, 0x11357, 0x11357,
        0x114B0, 0x114B0, 0x114BD, 0x114BD, 0x115AF, 0x115AF, 0x11930, 0x11930, 0x1D165, 0x1D165, 0x1D16E, 0x1D172);

    /// <summary>SpacingMark: the other spacing marks, and the Thai and Lao sara am.</summary>
    public static PcreSet GraphemeSpacingMark => graphemeSpacingMarkSet ??= Category(UnicodeCategory.SpacingCombiningMark).Minus(ExtendingSpacingMarks)
        .Union(PcreSet.Pairs(0x0E33, 0x0E33, 0x0EB3, 0x0EB3));

    /// <summary>Prepend: the prepended concatenation marks and the few letters that stand before their cluster.</summary>
    public static readonly PcreSet GraphemePrepend = PcreSet.Pairs(0x0600, 0x0605, 0x06DD, 0x06DD, 0x070F, 0x070F,
        0x0890, 0x0891, 0x08E2, 0x08E2, 0x0D4E, 0x0D4E, 0x110BD, 0x110BD, 0x110CD, 0x110CD, 0x111C2, 0x111C3,
        0x1193F, 0x1193F, 0x11941, 0x11941, 0x11A3A, 0x11A3A, 0x11A84, 0x11A89, 0x11D46, 0x11D46, 0x11F02, 0x11F02);

    /// <summary>Control: controls, formats and separators of lines and paragraphs, but ZWNJ, ZWJ, tags and the prepended marks.</summary>
    public static PcreSet GraphemeControl => graphemeControlSet ??= Categories(UnicodeCategory.Control, UnicodeCategory.Format,
            UnicodeCategory.LineSeparator, UnicodeCategory.ParagraphSeparator)
        .Minus(PcreSet.Pairs(0x0D, 0x0D, 0x0A, 0x0A, 0x200C, 0x200D, 0xE0020, 0xE007F)).Minus(GraphemePrepend);

    public static readonly PcreSet RegionalIndicator = PcreSet.Of(0x1F1E6, 0x1F1FF);

    public static readonly PcreSet HangulL = PcreSet.Pairs(0x1100, 0x115F, 0xA960, 0xA97C);
    public static readonly PcreSet HangulV = PcreSet.Pairs(0x1160, 0x11A7, 0xD7B0, 0xD7C6);
    public static readonly PcreSet HangulT = PcreSet.Pairs(0x11A8, 0x11FF, 0xD7CB, 0xD7FB);

    /// <summary>The Hangul syllables of a leading and a vowel jamo (LV), every 28th from U+AC00.</summary>
    public static PcreSet HangulLV => hangulLVSet ??= HangulSyllables();

    static PcreSet HangulSyllables()
    {
        var ranges = new List<(int, int)>();
        for (var c = 0xAC00; c <= 0xD7A3; c += 28)
            ranges.Add((c, c));
        return PcreSet.Of(ranges);
    }

    public static PcreSet HangulLVT => hangulLVTSet ??= PcreSet.Of(0xAC00, 0xD7A3).Minus(HangulLV);

    /// <summary>Extended_Pictographic, from emoji-data.</summary>
    public static readonly PcreSet Pictographic = PcreSet.Pairs(0x00A9, 0x00A9, 0x00AE, 0x00AE, 0x203C, 0x203C,
        0x2049, 0x2049, 0x2122, 0x2122, 0x2139, 0x2139, 0x2194, 0x2199, 0x21A9, 0x21AA, 0x231A, 0x231B, 0x2328, 0x2328,
        0x2388, 0x2388, 0x23CF, 0x23CF, 0x23E9, 0x23F3, 0x23F8, 0x23FA, 0x24C2, 0x24C2, 0x25AA, 0x25AB, 0x25B6, 0x25B6,
        0x25C0, 0x25C0, 0x25FB, 0x25FE, 0x2600, 0x2605, 0x2607, 0x2612, 0x2614, 0x2685, 0x2690, 0x2705, 0x2708, 0x2712,
        0x2714, 0x2714, 0x2716, 0x2716, 0x271D, 0x271D, 0x2721, 0x2721, 0x2728, 0x2728, 0x2733, 0x2734, 0x2744, 0x2744,
        0x2747, 0x2747, 0x274C, 0x274C, 0x274E, 0x274E, 0x2753, 0x2755, 0x2757, 0x2757, 0x2763, 0x2767, 0x2795, 0x2797,
        0x27A1, 0x27A1, 0x27B0, 0x27B0, 0x27BF, 0x27BF, 0x2934, 0x2935, 0x2B05, 0x2B07, 0x2B1B, 0x2B1C, 0x2B50, 0x2B50,
        0x2B55, 0x2B55, 0x3030, 0x3030, 0x303D, 0x303D, 0x3297, 0x3297, 0x3299, 0x3299, 0x1F000, 0x1F0FF,
        0x1F10D, 0x1F10F, 0x1F12F, 0x1F12F, 0x1F16C, 0x1F171, 0x1F17E, 0x1F17F, 0x1F18E, 0x1F18E, 0x1F191, 0x1F19A,
        0x1F1AD, 0x1F1E5, 0x1F201, 0x1F20F, 0x1F21A, 0x1F21A, 0x1F22F, 0x1F22F, 0x1F232, 0x1F23A, 0x1F23C, 0x1F23F,
        0x1F249, 0x1F3FA, 0x1F400, 0x1F53D, 0x1F546, 0x1F64F, 0x1F680, 0x1F6FF, 0x1F774, 0x1F77F, 0x1F7D5, 0x1F7FF,
        0x1F80C, 0x1F80F, 0x1F848, 0x1F84F, 0x1F85A, 0x1F85F, 0x1F888, 0x1F88F, 0x1F8AE, 0x1F8FF, 0x1F90C, 0x1F93A,
        0x1F93C, 0x1F945, 0x1F947, 0x1FAFF, 0x1FC00, 0x1FFFD);
}
