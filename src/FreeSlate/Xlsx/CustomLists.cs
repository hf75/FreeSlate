using System.Collections.ObjectModel;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx;

/// <summary>
/// The lists of words a fill and a sort by a list know (Excel's custom lists): the days and months, long and short, in
/// the workbook's language and in English, and those a program adds. Excel keeps its own lists with the user's
/// settings, not in the workbook; so they are not saved.
/// </summary>
public sealed class CustomLists : Collection<IReadOnlyList<string>>
{
    internal CustomLists()
    {
    }

    protected override void InsertItem(int index, IReadOnlyList<string> item)
    {
        ArgumentNullException.ThrowIfNull(item);
        if (item.Count == 0 || item.Any(string.IsNullOrWhiteSpace))
            throw new ArgumentException("A list has a word at least, and none of them blank.", nameof(item));
        base.InsertItem(index, [.. item]);
    }

    protected override void SetItem(int index, IReadOnlyList<string> item)
    {
        InsertItem(index, item);
        RemoveAt(index + 1);
    }

    /// <summary>
    /// The lists of a workbook, a later one before an earlier for a word both have (measured in a German Excel: Jan goes
    /// on with Feb, Mrz, not Mar; Mai with Juni, not Jun): English, the workbook's language, the workbook's own.
    /// </summary>
    internal static IEnumerable<string[]> Of(Workbook book)
    {
        var known = BuiltIn(book.Culture).ToList();
        return known.Skip(4).Concat(known.Take(4)).Concat(book.CustomLists.Select(l => l.ToArray()));
    }

    /// <summary>The days and months of a language and, where it is another, of English.</summary>
    internal static IEnumerable<string[]> BuiltIn(Culture culture)
    {
        var own = FormatWords.Of(culture).Names;
        // In English the week begins on Sunday, elsewhere on Monday.
        var english = culture.Name.StartsWith("en", StringComparison.OrdinalIgnoreCase);
        foreach (var names in english ? new[] { own } : [own, DateNames.English])
        {
            yield return english ? names.ShortDays : [.. names.ShortDays[1..], names.ShortDays[0]];
            yield return english ? names.Days : [.. names.Days[1..], names.Days[0]];
            yield return names.ShortMonths;
            yield return names.Months;
        }
    }

    /// <summary>The place of a word in a list, whatever its case and the blanks after it; -1 where it is not in it.</summary>
    internal static int Place(string[] list, string word)
    {
        var text = word.AsSpan().TrimEnd(' ');
        for (var i = 0; i < list.Length; i++)
        {
            if (text.Equals(list[i], StringComparison.OrdinalIgnoreCase))
                return i;
        }
        return -1;
    }
}
