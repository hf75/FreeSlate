using System.Xml.Linq;

namespace FreeSlate.Xlsx;

/// <summary>Lists of markup a save adds entries to, which say how many they have: each is counted once, however many come.</summary>
sealed class CountedLists
{
    readonly Dictionary<XElement, int> counts = [];

    /// <summary>
    /// Adds an entry to a list and gives its place among those of its name from zero; the list says their number (count) where
    /// its format has it do so.
    /// </summary>
    public int Add(XElement list, XElement entry, bool told = true)
    {
        if (!counts.TryGetValue(list, out var count))
            count = list.Elements().Count(e => e.Name.LocalName == entry.Name.LocalName);
        list.Add(entry);
        counts[list] = count + 1;
        if (told)
            list.SetAttributeValue("count", count + 1);
        return count;
    }
}
