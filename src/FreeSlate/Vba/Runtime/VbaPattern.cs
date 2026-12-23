namespace FreeSlate.Vba;

/// <summary>
/// The patterns of Like: "?" is any character, "*" any number of them, "#" a digit, "[a-c]" one of a list, "[!a-c]" one that is not in it.
/// </summary>
static class VbaPattern
{
    public static bool Matches(string text, string pattern, VbaRegion region, bool textual)
    {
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
                if (One(text[at], pattern, ref next, region, textual, out var takes))
                {
                    from = next;
                    if (takes)
                        at++;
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

    /// <summary>Whether a character is what the pattern says next; "[]" is nothing at all and takes none.</summary>
    static bool One(char c, string pattern, ref int at, VbaRegion region, bool textual, out bool takes)
    {
        takes = true;
        var sign = pattern[at++];
        switch (sign)
        {
            case '?':
                return true;
            case '#':
                return char.IsAsciiDigit(c);
            case '[':
                var end = pattern.IndexOf(']', at);
                if (end < 0)
                    throw VbaErrors.Raise(VbaErrors.BadPattern);
                var list = pattern.AsSpan(at, end - at);
                at = end + 1;
                if (list.Length == 0)
                {
                    takes = false;
                    return true;
                }
                var not = list[0] == '!' && list.Length > 1;
                return InList(c, not ? list[1..] : list, region, textual) != not;
            default:
                return Same(c, sign, region, textual);
        }
    }

    static bool InList(char c, ReadOnlySpan<char> list, VbaRegion region, bool textual)
    {
        var found = false;
        for (var i = 0; i < list.Length; i++)
        {
            if (i + 2 < list.Length && list[i + 1] == '-')
            {
                var (low, high) = (list[i], list[i + 2]);
                if (Order(low, high, region, textual) > 0)
                    throw VbaErrors.Raise(VbaErrors.BadPattern);
                found |= Order(low, c, region, textual) <= 0 && Order(c, high, region, textual) <= 0;
                i += 2;
            }
            else
                found |= Same(c, list[i], region, textual);
        }
        return found;
    }

    static bool Same(char a, char b, VbaRegion region, bool textual) => a == b || textual && Order(a, b, region, true) == 0;

    static int Order(char a, char b, VbaRegion region, bool textual) => textual ? region.Compare(a.ToString(), b.ToString(), true) : a.CompareTo(b);
}
