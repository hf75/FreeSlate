using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Editing;

// Formats put onto whole columns and rows, and onto ranges so large that no cell can be made for each of their places.
static partial class RangeEditor
{
    /// <summary>One command makes no more cells than this: a workbook has no room for them.</summary>
    const long MostCells = 1 << 24;

    /// <summary>What a command is refused with that would make more cells than there is room for.</summary>
    static InvalidOperationException TooMany() => new("There is no room for so many cells.");

    /// <summary>
    /// What the cells of a range show, taken before anything is written: the formats of its columns, of rows with one of their own and of the cells the sheet has. Put onto other
    /// cells, columns and rows carry them wherever whole ones are written, and cells stand only where they show something else (measured with columns, rows and whole sheets copied,
    /// and with one cell pasted onto columns and sheets: a sheet pasted onto another has the cells, rows and columns of the first).
    /// </summary>
    sealed class Looks
    {
        /// <summary>A row of the range that has a format of its own, or cells; both counted from the first cell of the range.</summary>
        sealed record Line(int Row, bool Own, int Style, List<(int Column, int Style)> Cells);

        readonly RangeRef range;
        readonly List<(int First, int Last, int Style)> ground;
        readonly List<Line> lines = [];

        public Looks(Worksheet sheet, RangeRef range)
        {
            this.range = range;
            for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                var cells = new List<(int Column, int Style)>();
                for (var i = row.Find(range.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
                    cells.Add((row.Cells[i].Column - range.Column, row.Cells[i].Style));
                var own = (row.Flags & RowFlags.CustomFormat) != 0;
                if (own || cells.Count > 0)
                    lines.Add(new Line(r - range.Row, own, row.Style, cells));
            }
            ground = Over(sheet.Spans(range.Column, range.LastColumn).ConvertAll(s => (s.First - range.Column, s.Last - range.Column, s.Style)), []);
            // One row that is repeated gives its formats to columns.
            if (range.Rows == 1 && lines is [var only])
            {
                ground = Over(only.Own ? [(0, range.Columns - 1, only.Style)] : ground, only.Cells);
                lines = [];
            }
        }

        /// <summary>Whether cells take formats this way: whole columns and rows, and more cells than are gone through one by one.</summary>
        public static bool For(RangeRef placed) => placed.IsWholeColumns || placed.IsWholeRows || placed.Count > 1 << 16;

        /// <summary>Formats with those of some cells instead of what stands there, as runs of the same one.</summary>
        static List<(int First, int Last, int Style)> Over(List<(int First, int Last, int Style)> runs, List<(int Column, int Style)> cells)
        {
            var made = new List<(int First, int Last, int Style)>();
            var k = 0;
            foreach (var (first, last, style) in runs)
            {
                var next = first;
                for (; k < cells.Count && cells[k].Column <= last; k++)
                {
                    Add(next, cells[k].Column - 1, style);
                    Add(cells[k].Column, cells[k].Column, cells[k].Style);
                    next = cells[k].Column + 1;
                }
                Add(next, last, style);
            }
            return made;

            void Add(int first, int last, int style)
            {
                if (first > last)
                    return;
                if (made.Count > 0 && made[^1].Style == style)
                    made[^1] = made[^1] with { Last = last };
                else
                    made.Add((first, last, style));
            }
        }

        /// <summary>Gives the formats to cells, as often as they hold the range.</summary>
        /// <param name="target">Their sheet.</param>
        /// <param name="placed">The cells: some times as many rows and columns as the range has.</param>
        /// <param name="mix">What a cell shows that is given a format, by it and by the one it has; null where the given one takes its place.</param>
        public void Put(Worksheet target, RangeRef placed, Func<int, int, int>? mix = null)
        {
            mix ??= (style, _) => style;
            var (down, right) = (placed.Rows / range.Rows, placed.Columns / range.Columns);
            if (lines.Sum(l => l.Cells.Count + (l.Own && !placed.IsWholeRows ? (long)range.Columns : 1)) * down * right > MostCells)
                throw TooMany();
            var runs = ground is [var whole] ? [(0, placed.Columns - 1, whole.Style)]
                : Over([.. Enumerable.Range(0, right).SelectMany(j => ground.Select(g => (g.First + j * range.Columns, g.Last + j * range.Columns, g.Style)))], []);
            // What most of the columns show comes first: whole rows carry it.
            var most = runs.GroupBy(r => r.Style).MaxBy(g => g.Sum(r => r.Last - r.First + 1))!.Key;
            target.Restyle(placed, old => mix(most, old));
            foreach (var (first, last, style) in runs)
            {
                if (style != most)
                    target.Restyle(placed with { Column = placed.Column + first, LastColumn = placed.Column + last }, old => mix(style, old));
            }
            for (var i = 0; i < down && lines.Count > 0; i++)
            {
                foreach (var line in lines)
                {
                    var row = placed.Row + i * range.Rows + line.Row;
                    if (line.Own)
                        target.Restyle(placed with { Row = row, LastRow = row }, old => mix(line.Style, old));
                    for (var j = 0; j < right; j++)
                    {
                        foreach (var (column, style) in line.Cells)
                        {
                            var at = placed.Column + j * range.Columns + column;
                            var old = target.FormatIndex(row, at);
                            if (mix(style, old) is var now && now != old)
                                target.Cells.Ensure(row, at).Style = now;
                        }
                    }
                    target.Refit(row, row);
                }
            }
            Relined(target, placed.Row, placed.LastRow);
        }
    }
}
