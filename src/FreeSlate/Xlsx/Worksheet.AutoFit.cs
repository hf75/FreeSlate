using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

// Columns and rows fitted to what their cells hold.
public sealed partial class Worksheet
{
    /// <summary>
    /// Makes the columns of a range as wide as their contents need, as Excel does at a double click on their edge. Whole
    /// columns ("B", "B:D") are fitted to all their cells, the columns of cells ("B2:D20") to these cells only. A column
    /// whose cells show nothing keeps its width; a hidden one that is fitted shows again. Texts that wrap keep their
    /// lines, and merged cells do not count. The widths follow the fonts of the workbook, or those that stand in for them
    /// where they are not installed, and the sheet's <see cref="Zoom"/>, as texts are not wider in proportion to it.
    /// </summary>
    public void AutoFitColumns(string range)
    {
        ArgumentNullException.ThrowIfNull(range);
        foreach (var part in ColumnRanges(range))
            AutoFitColumns(part);
    }

    /// <summary>Makes columns as wide as the contents of all their cells need.</summary>
    public void AutoFitColumns(int first, int last)
    {
        Lines(first, last, Grid.Columns);
        AutoFitColumns(new RangeRef(0, first, Grid.Rows - 1, last));
    }

    /// <summary>Makes the columns of a range as wide as the contents of the range's cells need.</summary>
    public void AutoFitColumns(RangeRef range) => AutoFitColumns(range, null);

    /// <param name="widest">How many pixels a column gets at most.</param>
    internal void AutoFitColumns(RangeRef range, int widest) => AutoFitColumns(range, needed =>
    {
        for (var i = 0; i < needed.Length; i++)
            needed[i] = Math.Min(needed[i], widest);
    });

    /// <summary>
    /// Makes the columns of a range as wide as its cells need, after a change of the pixels found for each: 0 leaves a column
    /// as it is. <paramref name="flat"/> has merged cells count like others, and texts that wrap with all they say on one line;
    /// <paramref name="report"/> has numbers count as in a pivot table (<see cref="Fitting.Report"/>).
    /// </summary>
    internal void AutoFitColumns(RangeRef range, Action<int[]>? change, bool flat = false, bool report = false)
    {
        Checked(range);
        Formattable("formatColumns");
        Load();
        var needed = new Fitting(this, Zoom) { Flat = flat, Report = report }.Columns(range.Column, range.LastColumn, range.Row, range.LastRow);
        change?.Invoke(needed);
        for (var i = 0; i < needed.Length; i++)
        {
            if (needed[i] > 0)
                ChangeColumns(range.Column + i, range.Column + i, look => look with { Width = FileWidth(needed[i]), Custom = true, BestFit = true, Hidden = false });
        }
    }

    /// <summary>
    /// Makes the columns of a range wider whose numbers do not fit, as Excel does when it is given a number, a number
    /// format or a font (measured for formats; that typing does the same shows its window only): as wide as those numbers
    /// need, in columns nobody gave a width.
    /// </summary>
    internal void Widen(RangeRef range)
    {
        Load();
        if (IsProtected && (Allowances & SheetAllowances.FormatColumns) == 0 || Cells.Bounds() is not { } held || held.Intersect(range) is not { } cells)
            return;
        var list = ColumnList.Read(this);
        bool Open(int column) => list[column] is { Hidden: false } look && (!look.Custom || look.BestFit);
        if (!Enumerable.Range(cells.Column, cells.Columns).Any(Open))
            return;
        var needed = new Fitting(this, Zoom).Columns(cells.Column, cells.LastColumn, cells.Row, cells.LastRow, cramped: true);
        for (var i = 0; i < needed.Length; i++)
        {
            var column = cells.Column + i;
            if (needed[i] > 0 && Open(column) && needed[i] > OwnPixels(column))
                ChangeColumns(column, column, look => look with { Width = FileWidth(needed[i]), Custom = true, BestFit = true });
        }
    }

    /// <summary>
    /// Makes the rows of a range ("3", "3:8", "A3:D8") as high as their contents need, as Excel does at a double click on
    /// their edge: the lines of texts that wrap, large fonts, turned texts. All cells of the rows count. From then on the
    /// rows follow their contents again, as rows do that were given no height.
    /// </summary>
    public void AutoFitRows(string range)
    {
        ArgumentNullException.ThrowIfNull(range);
        foreach (var part in RowRanges(range))
            AutoFitRows(part.Row, part.LastRow);
    }

    /// <summary>Makes rows as high as their contents need (see <see cref="AutoFitRows(string)"/>).</summary>
    public void AutoFitRows(int first, int last)
    {
        Lines(first, last, Grid.Rows);
        Formattable("formatRows");
        Load();
        var fitting = new Fitting(this);
        if (Most(first, last, Grid.Rows) && (fitting.SetsRows || Cells.HidesNew))
        {
            SetStandardHeight(first, null);
            fitting = new Fitting(this);
        }
        var r = first;
        ChangeRows(first, fitting.SetsRows ? last : Math.Min(last, Cells.RowCount - 1), row =>
        {
            row.Flags = row.Flags & ~(RowFlags.CustomHeight | RowFlags.Hidden | RowFlags.ThickTop | RowFlags.ThickBottom) | fitting.Marks(r) | (fitting.SetsRows ? RowFlags.Fitted : 0);
            var needed = fitting.Fitted(r++);
            row.Height = needed == fitting.DefaultRow && !fitting.SetsRows ? double.NaN : needed * 0.75;
        });
    }

    /// <summary>
    /// Lets rows follow what they hold after a change of it: a row whose height is not set by hand gets the height it
    /// needs (see <see cref="Fitting"/>) when it is next asked for, as Excel fits it with every change of its cells.
    /// Where the change may be one of lines above or below cells, the rows and those beside them are marked for them.
    /// </summary>
    internal void Refit(int first, int last, bool lines = false)
    {
        if (lines)
        {
            var fitting = new Fitting(this);
            for (var r = Math.Max(first - 1, 0); r <= Math.Min(Math.Min(last + 1, Cells.RowCount), Grid.Rows - 1); r++)
            {
                var marks = fitting.Marks(r);
                if (marks == 0 && Cells.Row(r) == null)
                    continue;
                if (Cells.Row(r) is { } there && marks == (there.Flags & (RowFlags.ThickTop | RowFlags.ThickBottom)))
                    continue;
                var row = Cells.EnsureRow(r);
                row.Flags = row.Flags & ~(RowFlags.ThickTop | RowFlags.ThickBottom) | marks;
                if ((row.Flags & RowFlags.CustomHeight) == 0)
                    row.Height = double.NaN;
            }
        }
        for (var r = first; r <= Math.Min(last, Cells.RowCount - 1); r++)
        {
            if (Cells.Row(r) is { } row && (row.Flags & RowFlags.CustomHeight) == 0 && !double.IsNaN(row.Height))
                Cells.Edit(r)!.Height = double.NaN;
        }
    }
}
