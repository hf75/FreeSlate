using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

using CellBorder = Styles.CellBorder;

// The formats some cells have in common or not, and formats changed by what they are.
public sealed partial class Worksheet
{
    /// <summary>
    /// The numbers of the formats the cells of a range are shown with, each once, the first cell's first: of the cells the sheet has, and for the others
    /// their row's or their column's. Quick for whole columns and rows, and made one after another, so that who has seen enough stops.
    /// </summary>
    internal IEnumerable<int> FormatsIn(RangeRef range)
    {
        var first = FormatIndex(range.Row, range.Column);
        yield return first;
        if (range.IsSingleCell)
            yield break;
        var told = new HashSet<int> { first };
        // The formats of the columns, for cells neither the sheet nor their row has one for.
        var across = ColumnFormats(range.Column, range.LastColumn);
        var columnsTold = false;
        var last = Math.Min(range.LastRow, Cells.RowCount - 1);
        for (var r = range.Row; r <= last; r++)
        {
            if (Cells.Row(r) is not { } row)
            {
                if (columnsTold)
                    continue;
                foreach (var style in across)
                {
                    if (told.Add(style))
                        yield return style;
                }
                columnsTold = true;
                continue;
            }
            var next = range.Column;
            var own = (row.Flags & RowFlags.CustomFormat) != 0;
            for (var i = row.Find(range.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
            {
                var (column, style) = (row.Cells[i].Column, row.Cells[i].Style);
                if (column > next && !(columnsTold && !own))
                {
                    foreach (var between in own ? [row.Style] : ColumnFormats(next, column - 1))
                    {
                        if (told.Add(between))
                            yield return between;
                    }
                }
                next = column + 1;
                if (told.Add(style))
                    yield return style;
            }
            if (next > range.LastColumn || columnsTold && !own)
                continue;
            foreach (var beyond in own ? [row.Style] : next == range.Column ? across : ColumnFormats(next, range.LastColumn))
            {
                if (told.Add(beyond))
                    yield return beyond;
            }
            columnsTold |= !own && next == range.Column;
        }
        if (range.LastRow > last && !columnsTold)
        {
            foreach (var style in across)
            {
                if (told.Add(style))
                    yield return style;
            }
        }
    }

    /// <summary>The formats some columns have for their empty cells, each once, from left to right.</summary>
    List<int> ColumnFormats(int first, int last)
    {
        var formats = new List<int>();
        if (Runs() is { Count: 0 })
            return [0];
        for (var c = first; c <= last;)
        {
            var (style, end) = (0, last);
            if (Column(c) is { } run)
                (style, end) = (run.Style, columnsAscend ? run.Last : c);
            else if (columnsAscend)
            {
                // Up to the next column the sheet says something about.
                foreach (var next in Runs())
                {
                    if (next.First > c)
                    {
                        end = next.First - 1;
                        break;
                    }
                }
            }
            else
                end = c;
            if (!formats.Contains(style))
                formats.Add(style);
            c = end + 1;
        }
        return formats;
    }

    /// <summary>
    /// Changes the formats of the cells of a range, each by what it is: a color given to cells with patterns changes the ground of each pattern. Refused before
    /// anything is changed, as <see cref="Format(RangeRef, FormatChange)"/> is.
    /// </summary>
    internal void Format(RangeRef range, Func<CellFormat, FormatChange> change)
    {
        Formattable("formatCells");
        var styles = Workbook.Styles;
        var changes = new Dictionary<int, FormatChange>();
        foreach (var index in FormatsIn(range).ToArray())
        {
            var to = change(styles.CellFormat(index));
            to.Check();
            changes[index] = to;
        }
        var parts = changes.Values.Aggregate(FormatParts.None, (all, to) => all | to.Parts);
        if (parts == FormatParts.None)
            return;
        LocksChanged(parts);
        // Where all change alike, everything goes the way it does anyway.
        FormatChange Of(int index) => changes.TryGetValue(index, out var to) ? to : changes[index] = change(styles.CellFormat(index));
        var texts = (parts & FormatParts.Font) != 0 ? RichTexts(range).Select(t => (t.Row, t.Column, t.Runs, Change: Of(FormatIndex(t.Row, t.Column)))).ToArray() : [];
        Restyle(range, index => styles.EnsureChanged(index, Of(index)));
        foreach (var (row, column, runs, to) in texts)
            PutRuns(row, column, [.. runs.Select(run => run with { Font = styles.WithChange(run.Font, to) })]);
        if ((parts & (FormatParts.Number | FormatParts.Font | FormatParts.Alignment)) != 0)
            Widen(range);
    }

    /// <summary>
    /// The lines at one side of a range, or between its cells, each different one once. A line at the edge of the range may be its neighbour's; between the cells
    /// those count that the upper or left one of two cells has at its lower or right edge (measured: a line only the right cell has does not count).
    /// </summary>
    internal IEnumerable<BorderEdge> LinesIn(RangeRef range, BorderSides side)
    {
        var styles = Workbook.Styles;
        CellBorder Border(int index) => styles.CellFormat(index).Border;
        switch (side)
        {
            case BorderSides.InsideVertical:
                return range.Columns < 2 ? [default] : Among(range with { LastColumn = range.LastColumn - 1 }, b => b.Right);
            case BorderSides.InsideHorizontal:
                return range.Rows < 2 ? [default] : Among(range with { LastRow = range.LastRow - 1 }, b => b.Bottom);
            case BorderSides.DiagonalDown:
                return Among(range, b => b.DiagonalDown ? b.Diagonal : default);
            case BorderSides.DiagonalUp:
                return Among(range, b => b.DiagonalUp ? b.Diagonal : default);
            case BorderSides.Left:
                return At(range with { LastColumn = range.Column }, 0, -1, b => b.Left, b => b.Right);
            case BorderSides.Right:
                return At(range with { Column = range.LastColumn }, 0, 1, b => b.Right, b => b.Left);
            case BorderSides.Top:
                return At(range with { LastRow = range.Row }, -1, 0, b => b.Top, b => b.Bottom);
            case BorderSides.Bottom:
                return At(range with { Row = range.LastRow }, 1, 0, b => b.Bottom, b => b.Top);
            default:
                throw new ArgumentOutOfRangeException(nameof(side), side, "The lines of one side are asked for.");
        }

        IEnumerable<BorderEdge> Among(RangeRef cells, Func<CellBorder, BorderEdge> edge) => FormatsIn(cells).Select(i => edge(Border(i))).Distinct();

        // The cells' own lines at an edge, and where one has none its neighbour's.
        IEnumerable<BorderEdge> At(RangeRef cells, int down, int right, Func<CellBorder, BorderEdge> edge, Func<CellBorder, BorderEdge> opposite)
        {
            var beside = new RangeRef(cells.Row + down, cells.Column + right, cells.LastRow + down, cells.LastColumn + right);
            var own = Among(cells, edge);
            if (beside.Row < 0 || beside.Column < 0 || beside.LastRow >= Grid.Rows || beside.LastColumn >= Grid.Columns)
                return own;
            var lines = own.ToArray();
            if (lines.All(l => l.Style != BorderStyle.None))
                return lines;
            var others = Among(beside, opposite).ToArray();
            if (others is [{ Style: BorderStyle.None }])
                return lines;
            if (lines.Length == 1 && others.Length == 1)
                return others;
            return Each(cells, down, right, edge, opposite).Distinct();
        }

        IEnumerable<BorderEdge> Each(RangeRef cells, int down, int right, Func<CellBorder, BorderEdge> edge, Func<CellBorder, BorderEdge> opposite)
        {
            // Below the last row the sheet has something in all rows are alike.
            var last = Math.Min(cells.LastRow, Math.Max(cells.Row, Cells.RowCount));
            for (var r = cells.Row; r <= last; r++)
            {
                for (var c = cells.Column; c <= cells.LastColumn; c++)
                {
                    var line = edge(Border(FormatIndex(r, c)));
                    yield return line.Style != BorderStyle.None ? line : opposite(Border(FormatIndex(r + down, c + right)));
                }
            }
        }
    }
}
