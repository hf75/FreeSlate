using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Sharing;

// The formats that were given to cells.
sealed partial class OwnChanges
{
    /// <summary>The cells whose number format was told with what was typed into them, and that format.</summary>
    readonly List<(Worksheet Twin, CellRef At, XElement Format)> typed = [];

    /// <summary>What makes a format of the workbook as it was one of the workbook's, by their places; "" for nothing a history tells.</summary>
    readonly Dictionary<(int Before, int Now), string> looks = [];

    /// <summary>
    /// Tells the formats the cells of a sheet have otherwise than they did. Excel writes one record for each command, in the order of
    /// the commands and without a number (measured): no list shows them, but they come along when a copy is merged, and to the others
    /// who have the workbook open. What the commands were nobody knows here any more: it is told what they came to, whole columns
    /// first, then whole rows, then cells, those of one change in one range where they stand side by side.
    /// </summary>
    void Looks(Worksheet sheet, Worksheet twin)
    {
        foreach (var (on, at, format) in typed)
        {
            if (ReferenceEquals(on, twin))
                LoggedFormat.Lay(twin, new RangeRef(at), format);
        }

        // Columns, as far as one of the two says something of them.
        var (now, before) = (sheet.Spans(0, Grid.Columns - 1), twin.Spans(0, Grid.Columns - 1));
        var columns = new List<(int First, int Last, string Look)>();
        for (var (i, k, first) = (0, 0, 0); i < now.Count && k < before.Count;)
        {
            var last = Math.Min(now[i].Last, before[k].Last);
            var look = Look(before[k].Style, now[i].Style);
            if (columns.Count > 0 && columns[^1].Last == first - 1 && columns[^1].Look == look)
                columns[^1] = columns[^1] with { Last = last };
            else
                columns.Add((first, last, look));
            if (now[i].Last == last)
                i++;
            if (before[k].Last == last)
                k++;
            first = last + 1;
        }
        foreach (var (first, last, look) in columns.Where(c => c.Look.Length > 0))
            Tell(twin, new RangeRef(0, first, Grid.Rows - 1, last), look);

        // Rows with a format of their own, or that had one.
        static int Own(Worksheet of, int row) => of.Cells.Row(row) is { } line && (line.Flags & RowFlags.CustomFormat) != 0 ? line.Style : -1;
        var rows = new List<(int First, int Last, string Look)>();
        for (var r = 0; r < Math.Max(sheet.Cells.RowCount, twin.Cells.RowCount); r++)
        {
            var (had, has) = (Own(twin, r), Own(sheet, r));
            if (had < 0 && has < 0)
                continue;
            var look = Look(Math.Max(had, 0), Math.Max(has, 0));
            if (rows.Count > 0 && rows[^1].Last == r - 1 && rows[^1].Look == look)
                rows[^1] = rows[^1] with { Last = r };
            else
                rows.Add((r, r, look));
        }
        foreach (var (first, last, look) in rows.Where(l => l.Look.Length > 0))
            Tell(twin, new RangeRef(first, 0, last, Grid.Columns - 1), look);

        // Cells that show something else than what these came to.
        var made = new Dictionary<string, List<RangeRef>>(StringComparer.Ordinal);
        var (open, next) = (new Dictionary<(int First, int Last, string Look), int>(), new Dictionary<(int First, int Last, string Look), int>());
        for (var r = 0; r < Math.Max(sheet.Cells.RowCount, twin.Cells.RowCount); r++)
        {
            var (here, there) = (sheet.Cells.Row(r), twin.Cells.Row(r));
            var (first, last, run) = (0, -2, "");
            void End()
            {
                if (run.Length == 0)
                    return;
                if (!made.TryGetValue(run, out var areas))
                    made[run] = areas = [];
                // A run like the one of the row above goes on with its range.
                if (open.TryGetValue((first, last, run), out var place))
                    areas[place] = areas[place] with { LastRow = r };
                else
                {
                    place = areas.Count;
                    areas.Add(new RangeRef(r, first, r, last));
                }
                next[(first, last, run)] = place;
            }
            for (var (i, k) = (0, 0); i < (here?.Count ?? 0) || k < (there?.Count ?? 0);)
            {
                var (left, right) = (i < (here?.Count ?? 0) ? here!.Cells[i].Column : int.MaxValue, k < (there?.Count ?? 0) ? there!.Cells[k].Column : int.MaxValue);
                var column = Math.Min(left, right);
                var look = Look(right == column ? there!.Cells[k].Style : twin.FormatIndex(r, column), left == column ? here!.Cells[i].Style : sheet.FormatIndex(r, column));
                if (left == column)
                    i++;
                if (right == column)
                    k++;
                if (column == last + 1 && look == run)
                {
                    last = column;
                    continue;
                }
                End();
                (first, last, run) = (column, column, look);
            }
            End();
            (open, next) = (next, open);
            next.Clear();
        }
        foreach (var (look, areas) in made.OrderBy(m => (m.Value[0].Row, m.Value[0].Column)))
        {
            foreach (var some in areas.Chunk(ChangeRecords.MostAreas))
                list.Add(records.Format(twin, some, look));
        }
    }

    /// <summary>The content of the differential format that makes one format of the other.</summary>
    string Look(int before, int now)
    {
        if (!looks.TryGetValue((before, now), out var look))
            looks[(before, now)] = look = LoggedFormat.Made(then.Styles, before, book.Styles, now);
        return look;
    }

    /// <summary>Tells a format that was given to whole lines, and has the workbook as it was follow.</summary>
    void Tell(Worksheet twin, RangeRef lines, string look)
    {
        list.Add(records.Format(twin, [lines], look));
        LoggedFormat.Lay(twin, lines, LoggedFormat.Element(look, records.Main + "dxf"));
    }
}
