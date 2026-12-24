namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The order a window shows rows in that a named view sorts: at the place each of them has in the sheet stands another of them,
/// whole, as wide as the sheet; all other rows, hidden ones among them, stand at their own. A place is the number a row there
/// would have.
/// </summary>
sealed class RowOrder
{
    readonly int[] places, rows;
    readonly Dictionary<int, int> found;

    /// <param name="orders">The rows in the order they show in, for each filter that sorts: no row stands in two of them.</param>
    RowOrder(List<IReadOnlyList<int>> orders)
    {
        // The rows a filter shows stand at the places they have together, the first at the first of these.
        var pairs = orders.SelectMany(o => o.Order().Zip(o)).OrderBy(p => p.First).ToList();
        (places, rows) = ([.. pairs.Select(p => p.First)], [.. pairs.Select(p => p.Second)]);
        found = pairs.ToDictionary(p => p.Second, p => p.First);
    }

    /// <summary>The order that some filters' rows make; null where all rows stand at their own places. Of two filters with a row in common the first sorts.</summary>
    public static RowOrder? Of(IEnumerable<IReadOnlyList<int>> orders)
    {
        var (taken, sorted) = (new HashSet<int>(), new List<IReadOnlyList<int>>());
        foreach (var order in orders)
        {
            if (order.Any(taken.Contains))
                continue;
            taken.UnionWith(order);
            if (order.Zip(order.Skip(1)).Any(p => p.First > p.Second))
                sorted.Add(order);
        }
        return sorted.Count > 0 ? new RowOrder(sorted) : null;
    }

    /// <summary>The row at a place.</summary>
    public int Row(int place) => Array.BinarySearch(places, place) is >= 0 and var i ? rows[i] : place;

    /// <summary>The place of a row.</summary>
    public int Place(int row) => found.GetValueOrDefault(row, row);

    /// <summary>The first and the last place that rows of a run stand at.</summary>
    public (int First, int Last) Span(int first, int last)
    {
        if (first == last)
            return (Place(first), Place(first));
        if (last < places[0] || first > places[^1] || first <= places[0] && last >= places[^1])
            return (first, last);
        var (from, to) = (Math.Min(Place(first), Place(last)), Math.Max(Place(first), Place(last)));
        foreach (var (row, place) in found)
        {
            if (row > first && row < last)
                (from, to) = (Math.Min(from, place), Math.Max(to, place));
        }
        return (from, to);
    }
}
