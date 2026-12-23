using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Editing;

// What whole columns and rows have besides their cells goes along with them.
static partial class RangeEditor
{
    /// <summary>
    /// The widths of whole columns and the heights of whole rows, which go along when they are copied or moved, and so does that they are hidden (measured: a column
    /// copied makes the other as wide, a row copied to A8:A9 makes both rows as high, one that is moved away leaves the usual width; other cells bring nothing of it).
    /// </summary>
    sealed class Sizes
    {
        const RowFlags Own = RowFlags.CustomHeight | RowFlags.Hidden;

        readonly RangeRef range;
        readonly double usual;
        readonly List<(int First, int Last, ColumnLook Look)>? columns;
        readonly List<(int Row, double Height, RowFlags Flags)>? rows;

        Sizes(Worksheet sheet, RangeRef range)
        {
            this.range = range;
            usual = sheet.DefaultWidth;
            if (range.IsWholeColumns)
            {
                columns = [.. ColumnList.Read(sheet).Runs.Where(r => r.First <= range.LastColumn && r.Last >= range.Column)
                    .Select(r => (Math.Max(r.First, range.Column) - range.Column, Math.Min(r.Last, range.LastColumn) - range.Column, r.Look))];
            }
            if (range.IsWholeRows)
            {
                rows = [];
                for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
                {
                    if (sheet.Cells.Row(r) is { } row && (row.Flags & Own) != 0)
                        rows.Add((r - range.Row, (row.Flags & RowFlags.CustomHeight) != 0 ? row.Height : double.NaN, row.Flags & Own));
                }
            }
        }

        /// <summary>Those of a range; null for cells that are neither whole columns nor whole rows.</summary>
        public static Sizes? Of(Worksheet sheet, RangeRef range) => range.IsWholeColumns || range.IsWholeRows ? new Sizes(sheet, range) : null;

        /// <summary>Gives them to cells the range was put into, as often as they hold it.</summary>
        public void Put(Worksheet target, RangeRef placed)
        {
            if (columns != null)
            {
                var list = ColumnList.Read(target);
                // A column of the usual width is of the usual width of its own sheet.
                var standard = usual == target.DefaultWidth ? (double?)null : usual;
                list.Change(placed.Column, placed.LastColumn, look => look with { Width = standard, Custom = standard != null, Hidden = false, BestFit = false });
                for (var at = placed.Column; at <= placed.LastColumn; at += range.Columns)
                {
                    foreach (var (first, last, from) in columns.Where(c => c.Look.Custom || c.Look.Hidden))
                        list.Change(at + first, at + last, look => look with { Width = from.Width, Custom = from.Custom, Hidden = from.Hidden, BestFit = from.BestFit });
                }
                list.Write();
            }
            if (rows != null)
            {
                ResetRows(target, placed);
                for (long at = placed.Row; at <= placed.LastRow && rows.Count > 0; at += range.Rows)
                {
                    foreach (var (row, height, flags) in rows)
                    {
                        var line = target.Cells.EnsureRow((int)at + row);
                        (line.Height, line.Flags) = (height, line.Flags & ~Own | flags);
                    }
                }
            }
            target.Touch();
        }

        /// <summary>Gives the lines a range left their usual sizes.</summary>
        public static void Reset(Worksheet sheet, RangeRef range)
        {
            if (range.IsWholeColumns)
            {
                var list = ColumnList.Read(sheet);
                list.Change(range.Column, range.LastColumn, look => look with { Width = null, Custom = false, Hidden = false, BestFit = false });
                list.Write();
            }
            if (range.IsWholeRows)
                ResetRows(sheet, range);
        }

        static void ResetRows(Worksheet sheet, RangeRef range)
        {
            for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
            {
                if (sheet.Cells.Row(r) is not { } row || (row.Flags & Own) == 0)
                    continue;
                var line = sheet.Cells.Edit(r)!;
                (line.Height, line.Flags) = (double.NaN, line.Flags & ~Own);
                if (line.IsBlank)
                    sheet.Cells.Drop(r);
            }
        }
    }
}
