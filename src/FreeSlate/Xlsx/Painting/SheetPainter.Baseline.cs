using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

// The baseline that the texts of a row share which are aligned to its bottom.
abstract partial class SheetPainter
{
    /// <summary>The distances of the rows' shared baselines from their lower lines, by the row on the sheet.</summary>
    readonly Dictionary<int, int> rowGaps = [];

    /// <summary>For the formats seen so far what the shared baseline makes room for: the font of one aligned to the bottom, null for others.</summary>
    readonly Dictionary<int, CellFont?> grounded = [];

    List<(int First, int Last, int Style)>? columnFormats;

    /// <summary>
    /// How far above a row's lower line the baseline stands that its texts aligned to the bottom share, and the row's number:
    /// as the largest font of the row needs it. All its cells count, those that hold nothing by their formats, and those the
    /// sheet does not have by the row's format or their columns' (measured: a format of 20 points for an empty cell, a hidden column
    /// or the whole row moves the texts of 8 points up; with one of 8 points for the whole row they stand lower than in
    /// General cells of 11). Cells aligned otherwise, turned ones and those merged over several rows do not count; where none does,
    /// the default font is taken (tests/corpus/xlsx/print/v-rows.xlsx, on the screen and on paper).
    /// </summary>
    protected int RowGap(int i)
    {
        var row = rows[i];
        if (rowGaps.TryGetValue(row, out var known))
            return known;
        var gap = GroundedFonts(i).Select(Gap).DefaultIfEmpty(Gap(styles.DefaultFont)).Max();
        var boxed = false;
        if (sheet.Cells.Row(row) is { } line)
        {
            for (var k = 0; k < line.Count; k++)
            {
                ref readonly var cell = ref line.Cells[k];
                if (cell.Kind == ValueKind.Text)
                {
                    if (Grounded(cell.Style) is { } font && !Spans(i, cell.Column) && sheet.RichText(row, cell.Column) is { } rich)
                        gap = Math.Max(gap, RunsGap(rich.Runs(font)));
                }
                else
                    boxed |= ShowsBox(cell) && !Spans(i, cell.Column);
            }
        }
        return rowGaps[row] = (boxed ? BoxedGap(i, gap) : gap) + Lift(row);
    }

    /// <summary>How much higher the shared baseline stands for a wide line below the row, whose room the row's height has.</summary>
    protected virtual int Lift(int row) => 0;

    /// <summary>
    /// How far above the bottom of its cell the baseline of a text aligned to it stands, or that of its last line, whose own letters
    /// need <paramref name="own"/>. A plain line stands on the baseline its row's texts share, in cells merged over several rows on
    /// that of the first as far above their bottom, or as its letters need it. Texts Excel composes, those that wrap and those of
    /// several formats, it moves up by what the row's largest letters need more than theirs, and then by as much again: beside
    /// letters of 20 points "nx" of 9 stands 4 pixels above the shared baseline in a window and 25 on paper, in merged cells a
    /// pixel less in a window and 8 on paper (v-lines, with letters of 6 to 14 points beside 16, 20 and 28). So does a wide line
    /// below the row move them twice as far as plain ones, those in merged cells once.
    /// </summary>
    int Foot(int i, RangeRef? merged, int own, bool composed)
    {
        var shared = RowGap(i);
        if (merged != null)
        {
            var lift = Lift(rows[i]);
            return Math.Max(own + lift, shared) + (composed ? Math.Max(0, shared - lift - own + LastRise - Math.Max(1, MergedLess)) : 0);
        }
        return shared + (composed ? Math.Max(0, shared - own) + LastRise : 0);
    }

    /// <summary>The fonts a row's shared baseline makes room for, each once.</summary>
    protected IEnumerable<CellFont> GroundedFonts(int i) => Formats(i).Select(Grounded).OfType<CellFont>();

    /// <summary>The formats of all cells of a row but those merged over several, each once.</summary>
    HashSet<int> Formats(int i)
    {
        var formats = new HashSet<int>();
        var line = sheet.Cells.Row(rows[i]);
        var last = -1;
        for (var k = 0; k < (line?.Count ?? 0); k++)
        {
            ref readonly var cell = ref line!.Cells[k];
            if ((merged[i] != null || cell.Style != last) && !Spans(i, cell.Column))
                formats.Add(last = cell.Style);
        }
        if (line != null && (line.Flags & RowFlags.CustomFormat) != 0)
        {
            if (line.Count < Grid.Columns)
                formats.Add(line.Style);
            return formats;
        }
        foreach (var (first, end, style) in columnFormats ??= sheet.ColumnFormats())
        {
            if (!formats.Contains(style) && (line == null || end - first >= line.Count || Count(line, first, end) <= end - first))
                formats.Add(style);
        }
        return formats;

        static int Count(Row line, int first, int end)
        {
            var count = 0;
            for (var k = line.Find(first) is var at && at < 0 ? ~at : at; k < line.Count && line.Cells[k].Column <= end; k++)
                count++;
            return count;
        }
    }

    CellFont? Grounded(int format)
    {
        if (!grounded.TryGetValue(format, out var font))
        {
            var look = styles.CellFormat(format);
            grounded[format] = font = look.Alignment.Vertical == VerticalAlignment.Bottom && look.Alignment.TextRotation == 0 ? look.Font : null;
        }
        return font;
    }

    /// <summary>Whether a column's cell in a row of the page is one of cells merged over several rows.</summary>
    bool Spans(int i, int column)
    {
        if (merged[i] is { } ranges)
        {
            foreach (var range in ranges)
                if (range.Rows > 1 && column >= range.Column && column <= range.LastColumn)
                    return true;
        }
        return false;
    }
}
