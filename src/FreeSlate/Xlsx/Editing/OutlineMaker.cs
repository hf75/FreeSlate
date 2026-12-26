using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Finds the groups an outline made of a sheet's formulas has. How Excel reads the formulas was measured with some hundred of them: a formula stands for a group of rows where it names, by
/// itself or through names, at least two rows that lie without a gap all above it (or all below it) in its own column. A row that is such a total itself counts with its details. The group
/// reaches from the first row named to the formula. A range in the columns beside it spoils it, cells farther away say nothing. Columns are read in the same way.
/// </summary>
sealed class OutlineMaker
{
    /// <summary>The groups of the rows or the columns, and whether the line that stands for a group comes after it.</summary>
    public readonly record struct Direction(IReadOnlyList<(int First, int Last)> Groups, bool After);

    /// <summary>How deep an outline goes below its outermost level.</summary>
    const int Deepest = 7;

    /// <summary>What a formula sums up: the first and the last line, and the side of it they lie on.</summary>
    readonly record struct Details(int First, int Last, bool After);

    /// <summary>What sums up lines, in the order they stand: the groups, the lines the totals stand in, and the first line of the other direction with a total of these.</summary>
    public readonly record struct Summary(IReadOnlyList<(int First, int Last)> Groups, IReadOnlyList<int> Lines, int Beside);

    readonly Worksheet sheet;
    readonly bool rows;

    // Whether a function over one line sums it up, too, as it does for the looks of tables but not for an outline (measured).
    readonly bool singles;

    // What the formulas read so far stand for; null for one that stands for nothing, and while it is read.
    readonly Dictionary<CellRef, Details?> known = [];

    OutlineMaker(Worksheet sheet, bool rows, bool singles = false) => (this.sheet, this.rows, this.singles) = (sheet, rows, singles);

    /// <summary>The groups the formulas of a range make, of rows and of columns; of all formulas without one.</summary>
    public static (Direction Rows, Direction Columns) Read(Worksheet sheet, RangeRef? range)
    {
        var area = range ?? new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1);
        return (new OutlineMaker(sheet, rows: true).Read(area), new OutlineMaker(sheet, rows: false).Read(area));
    }

    /// <summary>What is summed up in the rows and in the columns of a table, for a look that tells totals from details.</summary>
    public static (Summary Rows, Summary Columns) Totals(Worksheet sheet, RangeRef area)
    {
        return (Of(rows: true), Of(rows: false));

        Summary Of(bool rows)
        {
            var (lines, beside) = (new SortedSet<int>(), int.MaxValue);
            var direction = new OutlineMaker(sheet, rows, singles: true).Read(area, (total, across) => (_, beside) = (lines.Add(total), Math.Min(beside, across)));
            return new Summary(direction.Groups, [.. lines], beside);
        }
    }

    /// <param name="told">Hears of every total: the line it stands in, and the one of the other direction.</param>
    Direction Read(RangeRef area, Action<int, int>? told = null)
    {
        // The side of the first total decides; totals on the other side stand for nothing.
        bool? after = null;
        var totals = new SortedDictionary<int, (int First, int Last)>();
        for (var r = area.Row; r <= Math.Min(area.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { } line)
                continue;
            for (var i = 0; i < line.Count; i++)
            {
                ref readonly var cell = ref line.Items[i];
                if (cell.Formula == null || cell.Column < area.Column || cell.Column > area.LastColumn || Of(new CellRef(r, cell.Column), 0) is not { } details)
                    continue;
                after ??= details.After;
                if (after != details.After)
                    continue;
                var total = rows ? r : cell.Column;
                told?.Invoke(total, rows ? cell.Column : r);
                totals[total] = totals.TryGetValue(total, out var other) ? (Math.Min(other.First, details.First), Math.Max(other.Last, details.Last)) : (details.First, details.Last);
            }
        }
        var groups = totals.Where(t => !Repeats(t.Key, t.Value)).Select(t => t.Value).ToList();
        return new Direction(groups, after ?? true);

        // A second line of totals below the first, over the same rows, stands for no group of its own; with columns it does.
        bool Repeats(int total, (int First, int Last) group)
        {
            if (!rows)
                return false;
            var step = after == true ? -1 : 1;
            for (var line = total + step; totals.TryGetValue(line, out var inner); line += step)
            {
                if (after == true ? inner.First == group.First : inner.Last == group.Last)
                    return true;
            }
            return false;
        }
    }

    /// <summary>The runs of lines that lie equally deep in the groups, with how deep that is.</summary>
    public static IEnumerable<(int First, int Last, int Level)> Levels(IReadOnlyList<(int First, int Last)> groups)
    {
        var borders = groups.SelectMany(g => new[] { g.First, g.Last + 1 }).Distinct().Order().ToList();
        for (var i = 0; i + 1 < borders.Count; i++)
        {
            var level = groups.Count(g => g.First <= borders[i] && borders[i] <= g.Last);
            if (level > 0)
                yield return (borders[i], borders[i + 1] - 1, Math.Min(level, Deepest));
        }
    }

    /// <summary>What the formula of a cell sums up; null where that is no group of lines beside it.</summary>
    Details? Of(CellRef place, int depth)
    {
        if (known.TryGetValue(place, out var found))
            return found;
        known[place] = null;
        ref readonly var cell = ref sheet.Cells.Find(place.Row, place.Column);
        if (Unsafe.IsNullRef(in cell) || cell.Formula is not { } formula || depth > 256)
            return null;
        var (at, beside) = rows ? (place.Row, place.Column) : (place.Column, place.Row);
        var lines = new List<(int First, int Last)>();
        var (one, several) = (-1, false);
        foreach (var (there, range) in sheet.Workbook.Calculator.Index().Precedents(sheet, place.Row, place.Column, formula))
        {
            var (from, to, across, end) = rows ? (range.Row, range.LastRow, range.Column, range.LastColumn) : (range.Column, range.LastColumn, range.Row, range.LastRow);
            // Cells of other sheets and farther away say nothing, and what stands in the line of the formula itself is for the other direction.
            if (there != sheet || across > beside + 1 || end < beside - 1 || from == at && to == at)
                continue;
            if (across != beside || end != beside)
            {
                // Beside the lines a single cell is as good as one far away, several are not.
                if (!range.IsSingleCell)
                    return null;
                continue;
            }
            if (from <= at && at <= to)
                return null;
            several |= to > from || one >= 0 && one != from;
            one = from;
            lines.Add(Grown(range, from, to, before: to < at, depth));
        }
        if (!several && !(singles && lines.Count > 0 && IsSum(formula)))
            return null;
        lines.Sort();
        var (first, last) = lines[0];
        foreach (var (from, to) in lines)
        {
            if (from > last + 1 || from < at != last < at)
                return null;
            last = Math.Max(last, to);
        }
        return known[place] = last < at ? new Details(first, at - 1, After: true) : new Details(at + 1, last, After: false);
    }

    /// <summary>Whether a formula is a function over cells: a reference alone, or one with a sign before it, sums up nothing.</summary>
    static bool IsSum(Formula formula) => FormulaText.Parts(formula) is { Root: FunctionNode { Arguments: [RefNode, ..] } };

    /// <summary>Lines with the details of the totals among them.</summary>
    (int From, int To) Grown(RangeRef range, int from, int to, bool before, int depth)
    {
        if (sheet.Cells.Bounds() is not { } used || range.Intersect(used) is not { } cells)
            return (from, to);
        for (var r = cells.Row; r <= cells.LastRow; r++)
        {
            if (sheet.Cells.Row(r) is not { } line)
                continue;
            for (var i = 0; i < line.Count; i++)
            {
                ref readonly var cell = ref line.Items[i];
                if (cell.Formula == null || cell.Column < cells.Column || cell.Column > cells.LastColumn || Of(new CellRef(r, cell.Column), depth + 1) is not { } details || details.After != before)
                    continue;
                (from, to) = (Math.Min(from, details.First), Math.Max(to, details.Last));
            }
        }
        return (from, to);
    }
}
