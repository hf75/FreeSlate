using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

// Which cells and pages print where a sheet prints as its file says: as LibreOffice finds them (measured with 26.8).
sealed partial class SheetPrint
{
    /// <summary>So many rows, or columns, that show the same are the end of a sheet: what is formatted behind them does not print.</summary>
    const int RowsAlike = 84, ColumnsAlike = 30;

    readonly Dictionary<int, int> looks = [];
    readonly Dictionary<(CellFill, Xlsx.Styles.CellBorder), int> shown = [];

    /// <summary>What empty cells of a format show, by a number that is the same for all formats that show the same; 0 for nothing.</summary>
    int LookOf(int style)
    {
        if (!looks.TryGetValue(style, out var look))
        {
            var format = Sheet.Workbook.Styles.CellFormat(style);
            if (Shows(format) && !shown.TryGetValue((format.Fill, format.Border), out look))
                shown[(format.Fill, format.Border)] = look = shown.Count + 1;
            looks[style] = look;
        }
        return look;
    }

    /// <summary>
    /// The rectangle from A1 to the last cell that holds something, an empty text too, and as far beyond it as empty cells show a fill
    /// or a border: in each column below its last cell that holds something, or below the first row, up to 84 rows that show the same;
    /// and to the right up to 30 columns that do. Whatever merged cells it touches it takes whole.
    /// </summary>
    RangeRef? Held()
    {
        Sheet.Load();
        var cells = Sheet.Cells;
        int bottom = -1, right = -1;
        // The last cell of each column that holds something, and what the others show that are listed below it.
        var last = new Dictionary<int, int>();
        var own = new Dictionary<int, List<(int Row, int Look)>>();
        var rows = new List<(int Row, int Look)>();
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            var plain = -1;
            if ((row.Flags & RowFlags.CustomFormat) != 0)
                rows.Add((r, plain = LookOf(row.Style)));
            for (var i = 0; i < row.Count; i++)
            {
                ref readonly var cell = ref row.Cells[i];
                if (cell.Kind != ValueKind.Empty || cell.HasFormula)
                {
                    (bottom, right) = (r, Math.Max(right, cell.Column));
                    last[cell.Column] = r;
                    if (own.TryGetValue(cell.Column, out var above))
                        above.Clear();
                    continue;
                }
                var look = LookOf(cell.Style);
                if (look == (plain >= 0 ? plain : ColumnLook(cell.Column)))
                    continue;
                if (!own.TryGetValue(cell.Column, out var listed))
                    own[cell.Column] = listed = [];
                listed.Add((r, look));
            }
        }
        var found = bottom >= 0;
        (bottom, right) = (Math.Max(bottom, 0), Math.Max(right, 0));
        // What the columns show that list no cells of their own is the same for all that look the same.
        var unlisted = new Dictionary<int, int>();
        int Below(int column)
        {
            var plain = ColumnLook(column);
            var from = last.GetValueOrDefault(column, -1);
            if (own.TryGetValue(column, out var listed) && listed.Count > 0)
                return LastShown(plain, listed, rows, from);
            if (from >= 0 && rows.Count > 0)
                return LastShown(plain, [], rows, from);
            if (!unlisted.TryGetValue(plain, out var known))
                unlisted[plain] = known = LastShown(plain, [], rows, -1);
            return known;
        }
        foreach (var column in own.Keys.Concat(last.Keys).Concat(ColumnRuns.Select(run => run.First)).Append(Grid.Columns - 1).Distinct())
        {
            if (Below(column) is >= 0 and var row)
                (bottom, found) = (Math.Max(bottom, row), true);
        }
        if (!found)
            return null;
        var (count, end) = (0, right);
        for (var c = right + 1; c < Grid.Columns; c++)
        {
            if (count > 0 && Alike(c, c - 1))
                count++;
            else
            {
                if (count > 0 && Below(c - 1) >= 0)
                    end = c - 1;
                count = 1;
            }
            if (count >= ColumnsAlike)
                break;
        }
        var range = new RangeRef(0, 0, bottom, end);
        foreach (var merged in Sheet.MergedRanges)
        {
            if (merged.Intersects(range))
                range = range.Union(merged);
        }
        return range;

        bool Alike(int a, int b) => ColumnLook(a) == ColumnLook(b) && own.GetValueOrDefault(a, []).SequenceEqual(own.GetValueOrDefault(b, []));
    }

    List<(int First, int Last, int Look)>? columnRuns;

    /// <summary>The columns that have a format of their own, with what it shows.</summary>
    List<(int First, int Last, int Look)> ColumnRuns =>
        columnRuns ??= [.. ColumnList.Read(Sheet).Runs.Where(run => run.Look.Style != 0).Select(run => (run.First, run.Last, LookOf(run.Look.Style)))];

    int ColumnLook(int column)
    {
        foreach (var (first, end, look) in ColumnRuns)
        {
            if (column >= first && column <= end)
                return look;
        }
        return LookOf(0);
    }

    /// <summary>
    /// The last row that shows something, in a column of which some rows show other things than the rest: below the last one that holds
    /// something, or of the whole column where there is none, but not where that is only the first row; -1 for none.
    /// </summary>
    static int LastShown(int plain, List<(int Row, int Look)> own, List<(int Row, int Look)> rows, int from)
    {
        var (last, look, count, next) = (-1, -1, 0, from + 1);
        var (i, k) = (0, 0);
        if (from < 0)
        {
            // The first row does not count among those that show the same.
            look = own.Count > 0 && own[0].Row == 0 ? own[0].Look : rows.Count > 0 && rows[0].Row == 0 ? rows[0].Look : plain;
            next = 1;
        }
        while (true)
        {
            while (i < own.Count && own[i].Row < next)
                i++;
            while (k < rows.Count && rows[k].Row < next)
                k++;
            var (listed, formatted) = (i < own.Count ? own[i].Row : Grid.Rows, k < rows.Count ? rows[k].Row : Grid.Rows);
            var row = Math.Min(listed, formatted);
            if (row > next && !Take(plain, row - next))
                return from < 0 && last == 0 && row >= Grid.Rows ? -1 : last;
            next = row;
            if (row >= Grid.Rows)
                return look > 0 ? next - 1 : last;
            if (!Take(listed == row ? own[i].Look : rows[k].Look, 1))
                return last;
            next = row + 1;
        }

        // Whether to go on: rows that show the same are taken together, and too many of them end the sheet.
        bool Take(int now, int many)
        {
            if (now == look)
                count += many;
            else
            {
                if (look > 0)
                    last = next - 1;
                (look, count) = (now, many);
            }
            return count < RowsAlike;
        }
    }

    /// <summary>
    /// Whether a page has anything of the sheet but fills: a cell that holds something or has a note, a border, a text that flows into
    /// it, an object. Pages without are left out, and not counted either.
    /// </summary>
    bool Holds(PrintPage page)
    {
        var range = new RangeRef(page.Rows.First, page.Columns.First, page.Rows.Last, page.Columns.Last);
        var rows = Enumerable.Range(range.Row, range.LastRow - range.Row + 1);
        // What hidden rows hold counts, but rows that are hidden all are no page (measured).
        return rows.Any(row => saidRows!.Twips(row) > 0) && (rows.Any(row => Holds(row, range.Column, range.LastColumn)) || Objects(range) || Spread(range));
    }

    /// <summary>
    /// Whether merged cells reach into a page from others: all the columns of their first row count, whatever they hold (measured).
    /// Of the rows below that one does where their text stands, which LibreOffice leaves out with its page.
    /// </summary>
    bool Spread(RangeRef page)
    {
        foreach (var range in Sheet.MergedRanges)
        {
            if (!range.Intersects(page) || range.Column >= page.Column && range.Row >= page.Row)
                continue;
            if (range.Row >= page.Row || Sheet[range.Row, range.Column].Kind != ValueKind.Empty && Stands(range) is var row && row >= page.Row && row <= page.LastRow)
                return true;
        }
        return false;
    }

    /// <summary>The row the text of merged cells stands in.</summary>
    int Stands(RangeRef range)
    {
        var vertical = Style(range.Row, range.Column).Alignment.Vertical;
        if (vertical is not (VerticalAlignment.Center or VerticalAlignment.Bottom))
            return range.Row;
        var last = range.LastRow;
        if (vertical == VerticalAlignment.Center)
        {
            var (height, half) = (0L, 0L);
            for (var r = range.Row; r <= range.LastRow; r++)
                height += saidRows!.Twips(r);
            for (last = range.Row; last < range.LastRow && (half += saidRows!.Twips(last)) * 2 < height;)
                last++;
        }
        return last;
    }

    bool Objects(RangeRef range) =>
        Placed.Any(a => range.Intersects(Under(a)))
        || (Sparklines?.Cells ?? []).Any(c => range.Contains(c.Row, c.Column)) || (noted ??= [.. Sheet.Notes.Select(note => note.Cell)]).Exists(cell => range.Contains(cell.Row, cell.Column));

    List<CellRef>? noted;

    bool Holds(int row, int first, int end)
    {
        var line = row < Sheet.Cells.RowCount ? Sheet.Cells.Row(row) : null;
        if (line != null && (line.Flags & RowFlags.CustomFormat) != 0)
        {
            if (Lined(line.Style))
                return true;
        }
        else if (LinedColumns.Exists(run => run.First <= end && run.Last >= first))
            return true;
        if (line is not { Count: > 0 })
            return false;
        for (var i = line.Count - 1; i >= 0 && line.Cells[i].Column >= first; i--)
        {
            ref readonly var cell = ref line.Cells[i];
            if (cell.Column <= end && saidColumns!.Twips(cell.Column) > 0 && (cell.Kind != ValueKind.Empty || cell.HasFormula || Lined(cell.Style)))
                return true;
        }
        return first > 0 && Reach(row, first) >= first;
    }

    readonly Dictionary<int, bool> lined = [];

    bool Lined(int style)
    {
        if (!lined.TryGetValue(style, out var known))
        {
            var border = Sheet.Workbook.Styles.CellFormat(style).Border;
            lined[style] = known = border.Left.Style != BorderStyle.None || border.Right.Style != BorderStyle.None || border.Top.Style != BorderStyle.None || border.Bottom.Style != BorderStyle.None;
        }
        return known;
    }

    List<(int First, int Last)>? linedColumns;

    List<(int First, int Last)> LinedColumns =>
        linedColumns ??= [.. ColumnList.Read(Sheet).Runs.Where(run => run.Look.Style != 0 && Lined(run.Look.Style)).Select(run => (run.First, run.Last))];

    /// <summary>
    /// The largest percentage at which the sheet takes no more pages than it is fitted to. The rows of a page count only where something
    /// stands in them, its columns always, and pages at the most are the ones times the others (measured). A sheet that would need less
    /// than 12 percent prints at 6, whether or not that is enough (measured with LibreOffice 26.8).
    /// </summary>
    int Fitted(List<RangeRef> ranges)
    {
        var most = said!.Pages.GetValueOrDefault(Sheet)?.Most is > 0 and var pages && (Settings.FitWidth, Settings.FitHeight) == (1, pages) ? pages : 0;
        var held = new Dictionary<int, bool>();
        for (var scale = 100; scale > 11; scale--)
        {
            var paged = new List<PrintPage>();
            Paginate(ranges, scale, breaks: false, paged);
            var fits = true;
            var all = 0;
            foreach (var group in paged.GroupBy(p => p.Area))
            {
                var range = ranges[group.Key];
                var across = group.Select(p => p.Columns).Distinct().Count();
                var down = group.Select(p => p.Rows).Distinct().Count(rows => Filled(rows, range));
                all += across * down;
                fits &= most > 0 ? all <= most : (Settings.FitWidth == 0 || across <= Settings.FitWidth) && (Settings.FitHeight == 0 || down <= Settings.FitHeight);
            }
            if (fits)
                return scale;
        }
        return 6;

        bool Filled(Span rows, RangeRef range)
        {
            for (var r = rows.First; r <= rows.Last; r++)
            {
                if (!held.TryGetValue(r, out var any))
                    held[r] = any = Holds(r, range.Column, range.LastColumn);
                if (any)
                    return true;
            }
            return Objects(new RangeRef(rows.First, range.Column, rows.Last, range.LastColumn));
        }
    }
}
