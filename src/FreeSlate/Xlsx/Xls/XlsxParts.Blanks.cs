namespace FreeSlate.Xlsx.Xls;

/// <summary>Which rows of a sheet have a format of their own and which blank cells are worth a place.</summary>
sealed partial class XlsxParts
{
    sealed partial class XlsxSheet
    {
        const int ColumnCount = 256;

        /// <summary>The formats of the rows that have one of their own, by their numbers in the styles.</summary>
        readonly Dictionary<int, int> rowStyles = [];

        /// <summary>
        /// The cells that say more than their row or column, as Excel settles it when it opens a file (measured): a blank
        /// cell that looks as the row does, or as the column where the row has no format, is none (343 of 343 in the test
        /// files); a row's format all columns without a cell in it have as well is none (2,122 rows).
        /// </summary>
        List<XlsCell> Settled(List<XlsCell> cells)
        {
            var columns = new int[ColumnCount];
            foreach (var column in sheet.Columns)
            {
                var style = owner.styles.Cell(column.Xf);
                for (var c = Math.Max(column.First, 0); c <= Math.Min(column.Last, ColumnCount - 1); c++)
                    columns[c] = style;
            }
            var uniform = columns.AsSpan().IndexOfAnyExcept(columns[0]) < 0;
            foreach (var (r, row) in sheet.Rows)
            {
                if (row.HasFormat && owner.styles.Cell(row.Xf) is var style && !(uniform && columns[0] == style))
                    rowStyles[r] = style;
            }

            var kept = new List<XlsCell>(cells.Count);
            for (int start = 0, end; start < cells.Count; start = end)
            {
                var r = cells[start].Row;
                for (end = start; end < cells.Count && cells[end].Row == r;)
                    end++;
                var formatted = rowStyles.TryGetValue(r, out var style);
                if (formatted && !Differs(cells, start, end, columns, style))
                {
                    formatted = false;
                    rowStyles.Remove(r);
                }
                for (var i = start; i < end; i++)
                {
                    if (!Blank(cells[i]) || cells[i].Column >= ColumnCount || owner.styles.Cell(cells[i].Xf) != (formatted ? style : columns[cells[i].Column]))
                        kept.Add(cells[i]);
                }
            }
            return kept;
        }

        static bool Blank(XlsCell cell) => cell.Kind == XlsValue.Blank && cell.Formula == null;

        /// <summary>Whether a row's format tells what the columns do not: one without a cell in the row looks otherwise.</summary>
        static bool Differs(List<XlsCell> cells, int start, int end, int[] columns, int style)
        {
            var at = start;
            for (var c = 0; c < ColumnCount; c++)
            {
                if (at < end && cells[at].Column == c)
                    at++;
                else if (columns[c] != style)
                    return true;
            }
            return false;
        }
    }
}
