namespace FreeSlate.Mashup.Html;

/// <summary>The elements of a page in their order, with what stands around each: what selectors look at.</summary>
sealed class HtmlPage
{
    public HtmlPage(string text, string language)
    {
        Language = language;
        var root = HtmlTree.Read(text);
        HtmlElement[] all = [root, .. root.Elements];
        Elements = all;
        (Parents, Before, After, Last) = (new int[all.Length], new int[all.Length], new int[all.Length], new int[all.Length]);
        var places = new Dictionary<HtmlElement, int>(all.Length);
        Array.Fill(Before, -1);
        Array.Fill(After, -1);
        Array.Fill(Last, -1);
        Parents[0] = -1;
        places.Add(root, 0);
        for (var i = 1; i < all.Length; i++)
        {
            places.Add(all[i], i);
            var parent = Parents[i] = places[all[i].Parent!];
            if (Last[parent] is var before && before >= 0)
                (Before[i], After[before]) = (before, i);
            Last[parent] = i;
        }
    }

    /// <summary>The language of what says none.</summary>
    public string Language { get; }

    public HtmlElement[] Elements { get; }

    /// <summary>For each element the place of the one it stands in; -1 for none.</summary>
    public int[] Parents { get; }

    /// <summary>The place of the one before it in the same element, and of the one after it.</summary>
    public int[] Before { get; }
    public int[] After { get; }

    /// <summary>The place of the last element in it.</summary>
    public int[] Last { get; }

    /// <summary>Which number each element has among those that stand in one and meet a condition, counted from the first or the last; 0 for those that do not, and for the uppermost (measured).</summary>
    /// <param name="counts">Which are counted; null for all.</param>
    /// <param name="byName">Whether those of one name are counted for themselves.</param>
    /// <param name="fromLast">Whether the last is the first.</param>
    public int[] Numbers(bool[]? counts, bool byName, bool fromLast)
    {
        var numbers = new int[Elements.Length];
        var known = new Dictionary<(int Parent, string Name), int>();
        for (var n = 0; n < numbers.Length; n++)
        {
            var i = fromLast ? numbers.Length - 1 - n : n;
            if (Parents[i] < 0 || counts != null && !counts[i])
                continue;
            var key = (Parents[i], byName ? Elements[i].Name : "");
            known[key] = numbers[i] = known.GetValueOrDefault(key) + 1;
        }
        return numbers;
    }
}
