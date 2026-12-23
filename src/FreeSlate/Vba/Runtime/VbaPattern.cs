namespace FreeSlate.Vba;

/// <summary>
/// The patterns of Like: "?" is any character, "*" any number of them, "#" a digit, "[a-c]" one of a list, "[!a-c]" one that is not in it. With
/// Option Compare Text letters are the same in either case, by the table of LCase and not by the language's order as "=" has it: "é" is not in [a-z]. And a letter that
/// stands for two is those two there: "Straße" Like "STRASSE", "ß" Like "s?", "æ" Like "[a][e]", though "?" takes it whole.
/// </summary>
static class VbaPattern
{
    public static bool Matches(string text, string pattern, VbaRegion region, bool textual)
    {
        // The places where a letter begins that stands for two.
        HashSet<int>? pairs = null;
        if (textual)
        {
            pattern = region.Lower(pattern);
            text = Taken(region.Lower(text), ref pairs);
        }
        // Where the last star stood, and how much of the text it takes: another character more each time the rest does not fit. That
        // is never more work than the length of the one times the length of the other.
        var (at, from, star, taken) = (0, 0, -1, 0);
        while (at < text.Length)
        {
            if (from < pattern.Length && pattern[from] == '*')
            {
                star = ++from;
                taken = at;
                continue;
            }
            if (from < pattern.Length)
            {
                var next = from;
                if (One(text, at, pattern, ref next, textual, pairs) is >= 0 and var takes)
                {
                    from = next;
                    at += takes;
                    continue;
                }
            }
            if (star < 0)
            {
                Check(pattern, from);
                return false;
            }
            from = star;
            at = ++taken;
        }
        while (from < pattern.Length)
        {
            if (pattern[from] == '*')
                from++;
            else if (pattern[from] == '[' && from + 1 < pattern.Length && pattern[from + 1] == ']')
                from += 2;
            else
            {
                Check(pattern, from);
                return false;
            }
        }
        return true;
    }

    /// <summary>The two letters a small one stands for with Option Compare Text; none for others.</summary>
    static string Pair(char c) => c switch { 'ß' => "ss", 'æ' => "ae", 'œ' => "oe", 'þ' => "th", _ => "" };

    static string Taken(string text, ref HashSet<int>? pairs)
    {
        if (text.AsSpan().IndexOfAny("ßæœþ") < 0)
            return text;
        var made = new System.Text.StringBuilder(text.Length + 8);
        pairs = [];
        foreach (var c in text)
        {
            if (Pair(c) is { Length: 2 } pair)
            {
                pairs.Add(made.Length);
                made.Append(pair);
            }
            else
                made.Append(c);
        }
        return made.ToString();
    }

    /// <summary>A list without its end is an error, wherever it stands in the pattern.</summary>
    static void Check(string pattern, int from)
    {
        for (; from < pattern.Length; from++)
        {
            if (pattern[from] != '[')
                continue;
            from = pattern.IndexOf(']', from + 1);
            if (from < 0)
                throw VbaErrors.Raise(VbaErrors.BadPattern);
        }
    }

    /// <summary>How many characters of the text are what the pattern says next, -1 where they are not; "[]" is nothing at all and takes none.</summary>
    static int One(string text, int at, string pattern, ref int from, bool textual, HashSet<int>? pairs)
    {
        var (c, sign) = (text[at], pattern[from++]);
        switch (sign)
        {
            case '?':
                return pairs?.Contains(at) == true ? 2 : 1;
            case '#':
                return char.IsAsciiDigit(c) ? 1 : -1;
            case '[':
                var end = pattern.IndexOf(']', from);
                if (end < 0)
                    throw VbaErrors.Raise(VbaErrors.BadPattern);
                var list = pattern.AsSpan(from, end - from);
                from = end + 1;
                if (list.Length == 0)
                    return 0;
                var not = list[0] == '!' && list.Length > 1;
                var found = InList(text.AsSpan(at), not ? list[1..] : list, textual);
                return not ? found > 0 ? -1 : 1 : found > 0 ? found : -1;
            default:
                if (textual && Pair(sign) is { Length: 2 } pair)
                    return text.AsSpan(at).StartsWith(pair) ? 2 : -1;
                return c == sign ? 1 : -1;
        }
    }

    /// <summary>
    /// How many characters at the beginning of a text the first of a list takes that fits: "ß" Like "[ßs]" is true, "ß" Like "[sß]" is not, for there the s takes one
    /// half. The rest of the list is read all the same, for errors.
    /// </summary>
    static int InList(ReadOnlySpan<char> text, ReadOnlySpan<char> list, bool textual)
    {
        var (c, found) = (text[0], 0);
        for (var i = 0; i < list.Length; i++)
        {
            if (i + 2 < list.Length && list[i + 1] == '-')
            {
                var (low, high) = (list[i], list[i + 2]);
                if (low > high)
                    throw VbaErrors.Raise(VbaErrors.BadPattern);
                if (found == 0)
                    found = IsPair(text, low) || IsPair(text, high) ? 2 : low <= c && c <= high ? 1 : 0;
                i += 2;
            }
            else if (found == 0)
                found = IsPair(text, list[i]) ? 2 : c == list[i] ? 1 : 0;
        }
        return found;

        bool IsPair(ReadOnlySpan<char> text, char c) => textual && Pair(c) is { Length: 2 } pair && text.StartsWith(pair);
    }
}
