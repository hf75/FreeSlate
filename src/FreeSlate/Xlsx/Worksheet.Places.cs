using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx;

/// <summary>A way along the grid, as an arrow key goes.</summary>
public enum Direction
{
    Left,
    Up,
    Right,
    Down,
}

/// <summary>What <see cref="Worksheet.Special(RangeRef, SpecialCells, ValueKind?)"/> looks for, as Excel's Go To Special does.</summary>
public enum SpecialCells
{
    /// <summary>Cells that hold nothing, as far as the sheet is used.</summary>
    Blanks,
    /// <summary>Cells with a value that was entered.</summary>
    Constants,
    /// <summary>Cells with a formula, or what an array formula or a data table fills.</summary>
    Formulas,
    /// <summary>Cells in rows and columns that are not hidden.</summary>
    Visible,
    /// <summary>Cells with a note or a thread of comments.</summary>
    Notes,
    /// <summary>Cells with a conditional format.</summary>
    Conditions,
    /// <summary>Cells with a data validation.</summary>
    Validations,
}

// Where a program that shows a sheet leads its user: the cells around a cell, the way Ctrl and an arrow key goes,
// cells of a kind, the entries a column offers (measured: tests/corpus/xlsx/questions/places).
public sealed partial class Worksheet
{
    /// <summary>
    /// The cells around a cell that hang together: the smallest range around which every cell is empty, as
    /// Ctrl+Shift+* marks it and as Excel finds the list to sort or to filter from one cell of it.
    /// </summary>
    public RangeRef CurrentRegion(int row, int column)
    {
        Check(row, column);
        Load();
        var region = Merged(row, column);
        // Merged cells hold what the first of them holds, all of them.
        var merged = MergedRanges.Where(m => Holds(m.Row, m.Column)).ToList();
        // The rows of the columns beside the region, and the columns of the rows above and below, that were seen to be empty.
        (int From, int To) left = (0, -1), right = (0, -1);
        while (true)
        {
            var (top, bottom) = (Math.Max(region.Row - 1, 0), Math.Min(region.LastRow + 1, Grid.Rows - 1));
            if (region.Column > 0 && InColumn(region.Column - 1, top, bottom, ref left))
                (region, left) = (region with { Column = region.Column - 1 }, (0, -1));
            else if (region.LastColumn < Grid.Columns - 1 && InColumn(region.LastColumn + 1, top, bottom, ref right))
                (region, right) = (region with { LastColumn = region.LastColumn + 1 }, (0, -1));
            else if (region.Row > 0 && InRow(region.Row - 1, region))
                region = region with { Row = region.Row - 1 };
            else if (region.LastRow < Grid.Rows - 1 && InRow(region.LastRow + 1, region))
                region = region with { LastRow = region.LastRow + 1 };
            else
                return region;
        }

        // Whether a cell of a column holds something, in the rows from one to another that were not looked at yet.
        bool InColumn(int at, int from, int to, ref (int From, int To) seen)
        {
            if (merged.Exists(m => at >= m.Column && at <= m.LastColumn && m.Row <= to && m.LastRow >= from))
                return true;
            for (var r = from; r <= to && r < Cells.RowCount; r++)
            {
                if (r >= seen.From && r <= seen.To)
                    r = seen.To;
                else if (Holds(r, at))
                    return true;
            }
            seen = (from, to);
            return false;
        }

        bool InRow(int at, RangeRef between)
        {
            if (merged.Exists(m => at >= m.Row && at <= m.LastRow && m.Column <= between.LastColumn + 1 && m.LastColumn >= between.Column - 1))
                return true;
            if (Cells.Row(at) is not { Count: > 0 } line)
                return false;
            var i = line.Find(Math.Max(between.Column - 1, 0));
            for (i = i < 0 ? ~i : i; i < line.Count && line.Cells[i].Column <= between.LastColumn + 1; i++)
            {
                if (Filled(in line.Cells[i]))
                    return true;
            }
            return false;
        }
    }

    /// <inheritdoc cref="CurrentRegion(int, int)"/>
    public RangeRef CurrentRegion(string cell)
    {
        var place = CellRef.Parse(cell);
        return CurrentRegion(place.Row, place.Column);
    }

    /// <summary>
    /// Where Ctrl and an arrow key lead from a cell: to the last cell before a gap where the next one holds something,
    /// else to the next that does, else to the edge of the grid. Hidden rows and columns are passed over.
    /// </summary>
    public CellRef Jump(int row, int column, Direction direction)
    {
        Check(row, column);
        Load();
        var down = direction is Direction.Down or Direction.Up;
        var step = direction is Direction.Down or Direction.Right ? 1 : -1;
        var from = Merged(row, column);
        var at = down ? row : column;
        var edge = step < 0 ? 0 : (down ? Grid.Rows : Grid.Columns) - 1;
        // Beyond the last cell there is nothing to find: from there it is one step to the edge.
        var last = down ? Cells.RowCount - 1 : Cells.Bounds() is { } bounds ? bounds.LastColumn : -1;
        if (step < 0 && at > last + 1)
            at = last + 1;
        bool Hidden(int i) => down ? IsRowHidden(i) : IsColumnHidden(i);
        bool Filled(int i) => down ? Holds(i, column) : Holds(row, i);
        int? Next(int i)
        {
            for (i += step; step > 0 ? i <= Math.Min(edge, last) : i >= 0; i += step)
            {
                if (!Hidden(i))
                    return i;
            }
            return null;
        }

        var next = Next(at);
        var run = Filled(down ? row : column) && next is { } beside && Filled(beside);
        var found = -1;
        for (var i = next; i != null; i = Next(i.Value))
        {
            if (Filled(i.Value))
            {
                found = i.Value;
                if (!run)
                    break;
            }
            else if (run)
                break;
        }
        if (found < 0)
        {
            found = edge;
            while (Hidden(found) && found != (down ? row : column))
                found -= step;
        }
        return down ? new CellRef(found, column) : new CellRef(row, found);
    }

    /// <inheritdoc cref="Jump(int, int, Direction)"/>
    public CellRef Jump(string cell, Direction direction)
    {
        var place = CellRef.Parse(cell);
        return Jump(place.Row, place.Column, direction);
    }

    /// <summary>
    /// The cells of a range that are of a kind, in rectangles from the top down, as Excel's Go To Special finds them.
    /// Merged cells are found all together where one of them is of the kind, also those beside the range; and as only
    /// the first of them can hold something, they are found among the blank ones too.
    /// </summary>
    /// <param name="value">For constants and formulas: only those with a value of this kind.</param>
    public IReadOnlyList<RangeRef> Special(RangeRef range, SpecialCells kind, ValueKind? value = null)
    {
        range = Checked(range);
        Load();
        var used = kind == SpecialCells.Blanks ? UsedRange : range;
        if (used is not { } all || all.Intersect(range) is not { } within)
            return [];
        switch (kind)
        {
            case SpecialCells.Visible:
                var across = Runs(within.Column, within.LastColumn, c => !IsColumnHidden(c));
                return [.. Runs(within.Row, within.LastRow, r => !IsRowHidden(r)).SelectMany(down => across.Select(run => new RangeRef(down.First, run.First, down.Last, run.Last)))];
            case SpecialCells.Notes:
                var places = Notes.Select(n => n.Cell).Concat(Comments.Select(t => t.Cell)).Select(p => Grid.Key(p.Row, p.Column)).ToHashSet();
                return places.Count == 0 ? [] : Rectangles(Within(places.Select(k => Grid.Cell(k)), within), (r, c) => places.Contains(Grid.Key(r, c)), null);
            case SpecialCells.Conditions:
                return Parts(ConditionalRules.SelectMany(r => r.Ranges));
            case SpecialCells.Validations:
                return Parts(Validations.SelectMany(v => v.Ranges));
            case SpecialCells.Blanks:
                return Together(within, (r, c) => !Holds(r, c));
            default:
                if (Cells.Bounds() is not { } bounds || bounds.Intersect(within) is not { } filled)
                    return [];
                return Together(filled, (r, c) =>
                {
                    ref readonly var cell = ref Cells.Find(r, c);
                    return !Unsafe.IsNullRef(in cell) && Filled(in cell) && (cell.HasFormula || ArrayRange(r, c) != null) == (kind == SpecialCells.Formulas)
                        && (value == null || cell.Kind == value);
                });
        }

        List<RangeRef> Together(RangeRef range, Func<int, int, bool> asked)
        {
            var (whole, none) = (new List<RangeRef>(), new List<RangeRef>());
            foreach (var merged in MergedRanges)
            {
                if (merged.Intersect(range) is { } part)
                    (Any(part, asked) ? whole : none).Add(merged);
            }
            if (whole.Count == 0 && none.Count == 0)
                return Rectangles(range, asked, null);
            return Rectangles(whole.Aggregate(range, (a, b) => a.Union(b)),
                (r, c) => whole.Exists(m => m.Contains(r, c)) || range.Contains(r, c) && !none.Exists(m => m.Contains(r, c)) && asked(r, c), null);
        }

        static bool Any(RangeRef range, Func<int, int, bool> asked)
        {
            for (var r = range.Row; r <= range.LastRow; r++)
            {
                for (var c = range.Column; c <= range.LastColumn; c++)
                {
                    if (asked(r, c))
                        return true;
                }
            }
            return false;
        }

        List<RangeRef> Parts(IEnumerable<RangeRef> ranges) => Rectangles([.. ranges.Select(r => r.Intersect(within)).OfType<RangeRef>()]);

        static RangeRef Within(IEnumerable<CellRef> cells, RangeRef range) =>
            cells.Select(c => new RangeRef(c, c)).Aggregate((a, b) => a.Union(b)).Intersect(range) ?? new RangeRef(0, 0, -1, -1);
    }

    /// <inheritdoc cref="Special(RangeRef, SpecialCells, ValueKind?)"/>
    public IReadOnlyList<RangeRef> Special(string range, SpecialCells kind, ValueKind? value = null) => Special(RangeRef.Parse(range), kind, value);

    /// <summary>
    /// The entry Excel completes a text to that is being typed into a cell: the one of <see cref="ColumnEntries"/>
    /// that begins with it, whatever the case of its letters; null where none does or several do, and before a letter
    /// is typed.
    /// </summary>
    public string? CompleteEntry(int row, int column, string typed)
    {
        ArgumentNullException.ThrowIfNull(typed);
        if (!typed.Any(char.IsLetter))
            return null;
        string? only = null;
        foreach (var entry in ColumnEntries(row, column))
        {
            if (!entry.StartsWith(typed, StringComparison.OrdinalIgnoreCase))
                continue;
            if (only != null)
                return null;
            only = entry;
        }
        return only;
    }

    /// <summary>
    /// The texts of a cell's column in the cells around it (<see cref="CurrentRegion(int, int)"/>), each once and
    /// sorted: what Excel lists for picking (Alt+Down) and completes a typed text from; the names of entities and logical
    /// values with fields of their own are among them, the texts of links and pictures are not. The first row of the cells
    /// is left out where it looks like headers, as a sort guesses it: ABC over x, bold over plain, a text over a number in
    /// any of the columns (measured).
    /// </summary>
    public IReadOnlyList<string> ColumnEntries(int row, int column)
    {
        Check(row, column);
        Load();
        var entries = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
        var region = CurrentRegion(row, column);
        // The empty row above the cells belongs to them where the text is typed there, but is not their first (measured).
        if (region.Row == row && region.Rows > 1 && !Enumerable.Range(region.Column, region.Columns).Any(c => Holds(row, c)))
            region = region with { Row = row + 1 };
        for (var r = region.Row + (Sorter.Headed(this, region) ? 1 : 0); r <= region.LastRow && r < Cells.RowCount; r++)
        {
            if (r == row)
                continue;
            var value = this[r, column];
            var text = value.Kind == ValueKind.Text ? value.Text : value.Rich is { Kind: RichKind.Entity or RichKind.LinkedEntity } entity ? entity.Text
                : value.Kind == ValueKind.Logical && value.Rich != null ? Workbook.Culture.Logical(value.Logical) : "";
            if (text.Length > 0)
                entries.Add(text);
        }
        return [.. entries];
    }

    /// <summary>Whether a cell holds a value or a formula.</summary>
    internal bool Holds(int row, int column)
    {
        ref readonly var cell = ref Cells.Find(row, column);
        return !Unsafe.IsNullRef(in cell) && Filled(in cell);
    }

    static bool Filled(in Cell cell) => cell.Kind != ValueKind.Empty || cell.HasFormula;

    /// <summary>The merged cells a cell is one of, or itself.</summary>
    RangeRef Merged(int row, int column)
    {
        foreach (var range in MergedRanges)
        {
            if (range.Contains(row, column))
                return range;
        }
        return new RangeRef(row, column, row, column);
    }

    /// <summary>The runs of lines that are asked for.</summary>
    static List<(int First, int Last)> Runs(int first, int last, Func<int, bool> asked)
    {
        var runs = new List<(int First, int Last)>();
        for (var i = first; i <= last; i++)
        {
            if (!asked(i))
                continue;
            if (runs.Count > 0 && runs[^1].Last == i - 1)
                runs[^1] = (runs[^1].First, i);
            else
                runs.Add((i, i));
        }
        return runs;
    }

    /// <summary>Ranges, however they lie over each other, in rectangles as the cells of a range are.</summary>
    static List<RangeRef> Rectangles(List<RangeRef> parts)
    {
        int[] edges = [.. parts.Select(p => p.Row).Concat(parts.Select(p => p.LastRow + 1)).Distinct().Order()];
        var (done, open) = (new List<RangeRef>(), new List<RangeRef>());
        for (var i = 0; i + 1 < edges.Length; i++)
        {
            // Between two edges all rows are alike.
            var next = new List<RangeRef>();
            foreach (var part in parts.Where(p => p.Row <= edges[i] && p.LastRow >= edges[i]).OrderBy(p => p.Column))
            {
                if (next.Count > 0 && part.Column <= next[^1].LastColumn + 1)
                    next[^1] = next[^1] with { LastColumn = Math.Max(next[^1].LastColumn, part.LastColumn) };
                else
                    next.Add(new RangeRef(edges[i], part.Column, edges[i + 1] - 1, part.LastColumn));
            }
            for (var n = 0; n < next.Count; n++)
            {
                var above = open.FindIndex(o => o.Column == next[n].Column && o.LastColumn == next[n].LastColumn);
                if (above < 0)
                    continue;
                next[n] = next[n] with { Row = open[above].Row };
                open.RemoveAt(above);
            }
            done.AddRange(open);
            open = next;
        }
        done.AddRange(open);
        return [.. done.OrderBy(d => d.Row).ThenBy(d => d.Column)];
    }

    /// <summary>The cells of a range that are asked for, in rectangles: what stands side by side in a row, and the same in the rows below it.</summary>
    static List<RangeRef> Rectangles(RangeRef range, Func<int, int, bool> asked, Func<int, bool>? rows)
    {
        var done = new List<RangeRef>();
        var open = new List<RangeRef>();
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            var next = new List<RangeRef>();
            if (rows == null || rows(r))
            {
                for (var c = range.Column; c <= range.LastColumn; c++)
                {
                    if (!asked(r, c))
                        continue;
                    var first = c;
                    while (c < range.LastColumn && asked(r, c + 1))
                        c++;
                    var above = open.FindIndex(o => o.Column == first && o.LastColumn == c);
                    if (above >= 0)
                    {
                        next.Add(open[above] with { LastRow = r });
                        open.RemoveAt(above);
                    }
                    else
                        next.Add(new RangeRef(r, first, r, c));
                }
            }
            done.AddRange(open);
            open = next;
        }
        done.AddRange(open);
        return [.. done.OrderBy(d => d.Row).ThenBy(d => d.Column)];
    }
}
