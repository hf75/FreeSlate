namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// Cells found row by row as rectangles, the way Excel puts them together (measured from SpecialCells, ColumnDifferences and Dependents): every cell joins the
/// rectangle that ends above it and is as wide as it, else the one beside it that has the same rows; what has become wider or higher by it is tried again. The
/// rectangles come in the order in which their last cells do.
/// </summary>
sealed class AreaTiles
{
    readonly List<RangeRef> done = [];

    /// <summary>The rectangles that reach down to the row last given, from left to right.</summary>
    List<RangeRef> open = [];
    int last = -1;

    /// <summary>Some rows that have the same cells, the next ones after those given before.</summary>
    public void Add(int row, int lastRow, IReadOnlyList<(int From, int To)> runs)
    {
        var above = new Dictionary<(int From, int To), RangeRef>();
        if (last == row - 1)
        {
            foreach (var area in open)
                above[(area.Column, area.LastColumn)] = area;
        }
        else
            done.AddRange(open);
        var pieces = new List<RangeRef>();
        foreach (var (from, to) in runs)
        {
            for (var c = from; c <= to; c++)
            {
                var piece = new RangeRef(row, c, row, c);
                while (true)
                {
                    if (piece.Row == row && above.Remove((piece.Column, piece.LastColumn), out var higher))
                        piece = higher with { LastRow = row };
                    else if (pieces.Count > 0 && pieces[^1] is var beside && beside.LastColumn == piece.Column - 1 && beside.Row == piece.Row)
                    {
                        piece = beside with { LastColumn = piece.LastColumn };
                        pieces.RemoveAt(pieces.Count - 1);
                    }
                    else
                        break;
                }
                pieces.Add(piece);
                // A run no rectangle above has a part in is one piece from here on.
                if (above.Count == 0 && pieces[^1].Row == row && c < to)
                {
                    pieces[^1] = pieces[^1] with { LastColumn = to };
                    break;
                }
            }
        }
        done.AddRange(above.Values);
        open = pieces;
        if (lastRow > row)
        {
            for (var i = 0; i < open.Count; i++)
                open[i] = open[i] with { LastRow = lastRow };
        }
        last = lastRow;
    }

    /// <summary>All rectangles.</summary>
    public List<RangeRef> Finish()
    {
        done.AddRange(open);
        (open, last) = ([], -1);
        done.Sort((a, b) => a.LastRow != b.LastRow ? a.LastRow.CompareTo(b.LastRow) : a.LastColumn.CompareTo(b.LastColumn));
        return done;
    }

    /// <summary>Rectangles, however cut and in whatever order, put together that way. Cells that are in several count once.</summary>
    public static List<RangeRef> Of(IReadOnlyCollection<RangeRef> areas)
    {
        if (areas.Count <= 1)
            return [.. areas];
        var edges = new SortedSet<int>();
        foreach (var area in areas)
        {
            edges.Add(area.Row);
            edges.Add(area.LastRow + 1);
        }
        var waiting = areas.OrderBy(a => a.Row).ToArray();
        var (tiles, reached, active, next) = (new AreaTiles(), edges.ToArray(), new List<RangeRef>(), 0);
        for (var i = 0; i + 1 < reached.Length; i++)
        {
            var (from, to) = (reached[i], reached[i + 1] - 1);
            active.RemoveAll(a => a.LastRow < from);
            for (; next < waiting.Length && waiting[next].Row <= from; next++)
                active.Add(waiting[next]);
            if (active.Count == 0)
                continue;
            active.Sort((a, b) => a.Column.CompareTo(b.Column));
            var runs = new List<(int From, int To)>();
            foreach (var area in active)
            {
                if (runs.Count > 0 && area.Column <= runs[^1].To + 1)
                    runs[^1] = (runs[^1].From, Math.Max(runs[^1].To, area.LastColumn));
                else
                    runs.Add((area.Column, area.LastColumn));
            }
            tiles.Add(from, to, runs);
        }
        return tiles.Finish();
    }
}
