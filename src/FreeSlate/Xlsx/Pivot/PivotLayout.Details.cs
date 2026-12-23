namespace FreeSlate.Xlsx.Pivot;

// The records behind a value (measured: tests/corpus/xlsx/questions/make, p5).
sealed partial class PivotLayout
{
    /// <summary>How many records of a table's cache have an item of a field, by its place among the field's items.</summary>
    public static int Count(PivotTable table, int field, int item) => new PivotLayout(table).Places(field).Count(p => p == item);

    /// <summary>
    /// The records a table counts for the items of a value, in the order Excel lists them. Hidden items and the filters
    /// above the table keep records away, filters of labels and dates too, but not those of values: the grand total of a
    /// table that shows its highest region has the records of all regions. The order comes of taking the records apart
    /// from both ends (the first one that does not belong changes places with the last one that does), then sorting
    /// them by the fields on the rows and on the columns, in the order the table has their items in.
    /// </summary>
    /// <param name="items">The items, each a field and the item's place among the field's; none for the total of all.</param>
    public static int[] Details(PivotTable table, IReadOnlyList<(int Field, int Item)> items)
    {
        var layout = new PivotLayout(table);
        var tests = items.Select(i => (Places: layout.Places(i.Field), i.Item)).ToList();
        var wanted = new bool[layout.records.Count];
        foreach (var r in layout.Filter())
            wanted[r] = tests.TrueForAll(t => t.Places[r] == t.Item);
        var order = Enumerable.Range(0, wanted.Length).ToArray();
        var (from, to) = (0, order.Length - 1);
        while (true)
        {
            while (from <= to && wanted[order[from]])
                from++;
            while (from <= to && !wanted[order[to]])
                to--;
            if (from >= to)
                break;
            (order[from], order[to]) = (order[to], order[from]);
        }
        var sorted = order.Take(from).OrderBy(_ => 0);
        foreach (var axis in new[] { layout.Rows, layout.Columns })
        {
            foreach (var field in axis.Fields.Where(f => f >= 0))
            {
                var places = layout.Places(field);
                sorted = sorted.ThenBy(r => places[r]);
            }
        }
        return [.. sorted];
    }
}
