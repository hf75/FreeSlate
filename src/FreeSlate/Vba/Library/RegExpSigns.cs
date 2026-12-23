namespace FreeSlate.Vba.Library;

/// <summary>A set of characters, as a class of a pattern names one ("[a-z]", "\d").</summary>
sealed class RegExpSigns
{
    readonly ulong[] bits = new ulong[1024];

    public bool Has(char c) => (bits[c >> 6] >> (c & 63) & 1) != 0;

    public RegExpSigns Add(char c)
    {
        bits[c >> 6] |= 1UL << (c & 63);
        return this;
    }

    public RegExpSigns Add(char first, char last)
    {
        for (int c = first; c <= last;)
        {
            if ((c & 63) == 0 && c + 63 <= last)
            {
                bits[c >> 6] = ulong.MaxValue;
                c += 64;
            }
            else
            {
                Add((char)c++);
            }
        }
        return this;
    }

    public RegExpSigns Add(RegExpSigns other)
    {
        for (var i = 0; i < bits.Length; i++)
            bits[i] |= other.bits[i];
        return this;
    }

    /// <summary>All characters that are not in it.</summary>
    public RegExpSigns Others()
    {
        var others = new RegExpSigns();
        for (var i = 0; i < bits.Length; i++)
            others.bits[i] = ~bits[i];
        return others;
    }

    /// <summary>Takes in the letters that are one with those in it where a pattern does not mind the case.</summary>
    public RegExpSigns AddCases()
    {
        foreach (var (_, alike) in Alike)
        {
            var any = false;
            foreach (var c in alike)
                any |= Has(c);
            if (!any)
                continue;
            foreach (var c in alike)
                Add(c);
        }
        return this;
    }

    // ---- The classes that have a name

    public static readonly RegExpSigns Digits = new RegExpSigns().Add('0', '9');

    /// <summary>The blanks a program types: no space of Unicode is one, nor the one that does not break.</summary>
    public static readonly RegExpSigns Spaces = new RegExpSigns().Add('\t', '\r').Add(' ');

    /// <summary>The letters of English, digits and "_"; and the dotted capital I, which is one with "i" for the engine even where the case matters.</summary>
    public static readonly RegExpSigns Word = new RegExpSigns().Add('A', 'Z').Add('a', 'z').Add('0', '9').Add('_').Add('\u0130');

    // ---- Letters in both cases

    /// <summary>
    /// The letters that are one where the case does not matter, in runs: the first, the last, the step from one to the next, and what leads to the lowest of those that are one.
    /// They are fewer than those LCase and UCase know, as they were in the first years of Unicode ("ß", "µ", the long s and the small sigma at the end of a word have no
    /// partner). Measured on Excel 16 by looking for each of the 65,536 characters among all of them.
    /// </summary>
    static readonly (ushort First, ushort Last, byte Step, int Delta)[] runs =
    [
        (0x0061, 0x007A, 1, -32), (0x00E0, 0x00F6, 1, -32), (0x00F8, 0x00FE, 1, -32), (0x0101, 0x012F, 2, -1), (0x0130, 0x0130, 1, -231), (0x0133, 0x0137, 2, -1),
        (0x013A, 0x0148, 2, -1), (0x014B, 0x0177, 2, -1), (0x0178, 0x0178, 1, -121), (0x017A, 0x017E, 2, -1), (0x0183, 0x0185, 2, -1), (0x0188, 0x0188, 1, -1),
        (0x018C, 0x018C, 1, -1), (0x0192, 0x0192, 1, -1), (0x0199, 0x0199, 1, -1), (0x01A1, 0x01A5, 2, -1), (0x01A8, 0x01A8, 1, -1), (0x01AD, 0x01AD, 1, -1),
        (0x01B0, 0x01B0, 1, -1), (0x01B4, 0x01B6, 2, -1), (0x01B9, 0x01B9, 1, -1), (0x01BD, 0x01BD, 1, -1), (0x01C5, 0x01C5, 1, -1), (0x01C6, 0x01C6, 1, -2),
        (0x01C8, 0x01C8, 1, -1), (0x01C9, 0x01C9, 1, -2), (0x01CB, 0x01CB, 1, -1), (0x01CC, 0x01CC, 1, -2), (0x01CE, 0x01DC, 2, -1), (0x01DF, 0x01EF, 2, -1),
        (0x01F2, 0x01F2, 1, -1), (0x01F3, 0x01F3, 1, -2), (0x01F5, 0x01F5, 1, -1), (0x01FB, 0x0217, 2, -1), (0x0253, 0x0253, 1, -210), (0x0254, 0x0254, 1, -206),
        (0x0256, 0x0257, 1, -205), (0x0258, 0x0259, 1, -202), (0x025B, 0x025B, 1, -203), (0x0260, 0x0260, 1, -205), (0x0263, 0x0263, 1, -207),
        (0x0268, 0x0268, 1, -209), (0x0269, 0x0269, 1, -211), (0x026F, 0x026F, 1, -211), (0x0272, 0x0272, 1, -213), (0x0283, 0x0283, 1, -218),
        (0x0288, 0x0288, 1, -218), (0x028A, 0x028B, 1, -217), (0x0292, 0x0292, 1, -219), (0x03AC, 0x03AC, 1, -38), (0x03AD, 0x03AF, 1, -37),
        (0x03B1, 0x03C1, 1, -32), (0x03C3, 0x03CB, 1, -32), (0x03CC, 0x03CC, 1, -64), (0x03CD, 0x03CE, 1, -63), (0x03E3, 0x03EF, 2, -1), (0x0430, 0x044F, 1, -32),
        (0x0451, 0x045C, 1, -80), (0x045E, 0x045F, 1, -80), (0x0461, 0x0481, 2, -1), (0x0491, 0x04BF, 2, -1), (0x04C2, 0x04C4, 2, -1), (0x04C8, 0x04C8, 1, -1),
        (0x04CC, 0x04CC, 1, -1), (0x04D1, 0x04EB, 2, -1), (0x04EF, 0x04F5, 2, -1), (0x04F9, 0x04F9, 1, -1), (0x0561, 0x0586, 1, -48), (0x10D0, 0x10F5, 1, -48),
        (0x1E01, 0x1E95, 2, -1), (0x1EA1, 0x1EF9, 2, -1), (0x1F08, 0x1F0F, 1, -8), (0x1F18, 0x1F1D, 1, -8), (0x1F28, 0x1F2F, 1, -8), (0x1F38, 0x1F3F, 1, -8),
        (0x1F48, 0x1F4D, 1, -8), (0x1F59, 0x1F5F, 2, -8), (0x1F68, 0x1F6F, 1, -8), (0x1F88, 0x1F8F, 1, -8), (0x1F98, 0x1F9F, 1, -8), (0x1FA8, 0x1FAF, 1, -8),
        (0x1FB8, 0x1FB9, 1, -8), (0x1FBA, 0x1FBB, 1, -74), (0x1FBC, 0x1FBC, 1, -9), (0x1FC8, 0x1FCB, 1, -86), (0x1FCC, 0x1FCC, 1, -9), (0x1FD8, 0x1FD9, 1, -8),
        (0x1FDA, 0x1FDB, 1, -100), (0x1FE8, 0x1FE9, 1, -8), (0x1FEA, 0x1FEB, 1, -112), (0x1FEC, 0x1FEC, 1, -7), (0x1FF8, 0x1FF9, 1, -128), (0x1FFA, 0x1FFB, 1, -126),
        (0x1FFC, 0x1FFC, 1, -9), (0x2170, 0x217F, 1, -16), (0x24D0, 0x24E9, 1, -26), (0xFF41, 0xFF5A, 1, -32),
    ];

    static readonly Dictionary<char, char> lowest = Lowest();
    static readonly Dictionary<char, char[]> Alike = lowest.GroupBy(pair => pair.Value).ToDictionary(group => group.Key, group => (char[])[group.Key, .. group.Select(pair => pair.Key).Order()]);

    static Dictionary<char, char> Lowest()
    {
        var all = new Dictionary<char, char>();
        foreach (var (first, last, step, delta) in runs)
        {
            for (int c = first; c <= last; c += step)
                all[(char)c] = (char)(c + delta);
        }
        return all;
    }

    /// <summary>What stands for a character and all that are one with it.</summary>
    public static char Lowest(char c) => lowest.TryGetValue(c, out var low) ? low : c;

    /// <summary>The characters that are one with this one, itself among them.</summary>
    public static ReadOnlySpan<char> AllLike(char c) => Alike.TryGetValue(Lowest(c), out var alike) ? alike : new[] { c };
}
