namespace FreeSlate.Xlsx.Cells;

/// <summary>
/// Finds the merged range a cell is part of. A sheet makes it once for its list of merged ranges and keeps it as long as it keeps the list, so that asking for every cell of a sheet with thousands
/// of them takes no longer than for one with a few.
/// </summary>
sealed class MergedLookup
{
    /// <summary>Ranges of so many rows are listed in each of their rows, higher ones in blocks of rows.</summary>
    const int Low = 16, Block = 1024;

    readonly List<RangeRef> ranges;
    readonly Dictionary<int, List<RangeRef>> rows = [], blocks = [];

    /// <summary>The rows in which ranges overlap, as they do in damaged files: there the first of the list counts.</summary>
    readonly HashSet<int> crossed = [];

    public MergedLookup(List<RangeRef> ranges)
    {
        this.ranges = ranges;
        foreach (var range in ranges)
        {
            if (range.LastRow - range.Row < Low)
            {
                for (var r = range.Row; r <= range.LastRow; r++)
                    Add(rows, r, range);
            }
            else
            {
                for (var b = range.Row / Block; b <= range.LastRow / Block; b++)
                    Add(blocks, b, range);
            }
        }
        foreach (var (row, line) in rows)
        {
            var sorted = line.OrderBy(r => r.Column).ToList();
            if (Enumerable.Range(1, sorted.Count - 1).Any(i => sorted[i].Column <= sorted[i - 1].LastColumn))
                crossed.Add(row);
            else
                line.Sort((a, b) => a.Column.CompareTo(b.Column));
        }
    }

    /// <summary>Whether it was made for this list.</summary>
    public bool IsOf(List<RangeRef> list) => ReferenceEquals(list, ranges);

    public RangeRef? Find(int row, int column)
    {
        if (rows.TryGetValue(row, out var line))
        {
            if (crossed.Contains(row))
            {
                if (First(line, row, column) is { } first)
                    return first;
            }
            else
            {
                // The last range of the row that begins in the column or before it.
                var (from, to) = (0, line.Count - 1);
                while (from <= to)
                {
                    var middle = (from + to) / 2;
                    if (line[middle].Column <= column)
                        from = middle + 1;
                    else
                        to = middle - 1;
                }
                if (to >= 0 && line[to].LastColumn >= column)
                    return line[to];
            }
        }
        return blocks.TryGetValue(row / Block, out var high) ? First(high, row, column) : null;
    }

    static RangeRef? First(List<RangeRef> list, int row, int column)
    {
        foreach (var range in list)
        {
            if (range.Contains(row, column))
                return range;
        }
        return null;
    }

    static void Add(Dictionary<int, List<RangeRef>> lists, int key, RangeRef range)
    {
        if (lists.TryGetValue(key, out var list))
            list.Add(range);
        else
            lists.Add(key, [range]);
    }
}
