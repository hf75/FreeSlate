using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

using CellBorder = Styles.CellBorder;

// Formats given to cells. A range may be whole columns ("B:C"), whole rows ("2:3") or the whole sheet: the columns and
// rows then carry the format, and only the cells the sheet has get it themselves. So do the columns of a range that
// holds more than half of the rows up to the last one ("C5:C1048576"), where the cells above it get what they show.
public sealed partial class Worksheet
{
    /// <summary>
    /// Changes the formats of the cells of a range: each part the change gives takes the place of the cells' own, and
    /// every cell keeps the parts it leaves out. A format given to whole rows or columns is that of the cells written
    /// there later, too. Refused, as in Excel, where the sheet is protected and its protection does not allow it.
    /// </summary>
    public void Format(RangeRef range, FormatChange change)
    {
        ArgumentNullException.ThrowIfNull(change);
        change.Check();
        Formattable("formatCells");
        if (change.Parts == FormatParts.None)
            return;
        LocksChanged(change.Parts);
        PivotFormats.Given(this, range, change);
        FormatCells(range, change);
    }

    /// <summary>Which cells are locked is not changed under a protection, whatever it allows (measured).</summary>
    void LocksChanged(FormatParts parts)
    {
        if ((parts & FormatParts.Protection) != 0 && Refusals.Protection(this) != null)
            throw new InvalidOperationException(Refusals.Protected);
    }

    /// <summary>Changes the formats of cells, without a word to the pivot tables they may belong to.</summary>
    internal void FormatCells(RangeRef range, FormatChange change)
    {
        // Pieces of texts in a font of their own take the change, too.
        var texts = (change.Parts & FormatParts.Font) != 0 ? RichTexts(range) : [];
        Restyle(range, index => Workbook.Styles.EnsureChanged(index, change), said: change);
        foreach (var (row, column, runs) in texts)
            PutRuns(row, column, [.. runs.Select(run => run with { Font = Workbook.Styles.WithChange(run.Font, change) })]);
        if ((change.Parts & (FormatParts.Number | FormatParts.Font | FormatParts.Alignment)) != 0)
            Widen(range);
    }

    /// <summary>Changes the formats of the cells of one or more ranges ("A1:C3", "B:B", "2:4", "A1:B2,D4").</summary>
    public void Format(string ranges, FormatChange change)
    {
        foreach (var range in Ranges(ranges))
            Format(range, change);
    }

    /// <summary>
    /// Gives cells of a range lines: around the range, between its cells, or across each cell; <see cref="BorderStyle.None"/>
    /// takes the lines there away. As in Excel an edge two cells share has one line: a line given to one of them takes the
    /// other's away (measured). A line without a color has the system's (black).
    /// </summary>
    public void SetBorder(RangeRef range, BorderSides sides, BorderStyle style, StyleColor? color = null)
    {
        Formattable("formatCells");
        LineCells(range, sides, style, color);
        if (sides != BorderSides.None)
            PivotFormats.Given(this, range, new FormatChange(), PivotFormats.Lines(sides, Line(style, color)));
    }

    /// <summary>Changes the lines of a range's cells, each by what it is; the neighbours' lines at the same edges go, unless both are to have one.</summary>
    internal void SetBorder(RangeRef range, BorderSides sides, Func<BorderEdge, BorderEdge> line, bool both = false)
    {
        Formattable("formatCells");
        LineCells(range, sides, line, both);
        if (sides != BorderSides.None)
            PivotFormats.Given(this, range, new FormatChange(), PivotFormats.Lines(sides, line(default)));
    }

    internal static BorderEdge Line(BorderStyle style, StyleColor? color) =>
        style == BorderStyle.None ? default : new BorderEdge(style, color is { Kind: not ColorKind.Automatic } given ? given : new StyleColor(ColorKind.Indexed, 64));

    /// <summary>Gives cells lines, without a word to the pivot tables they may belong to.</summary>
    /// <param name="both">Whether the neighbours keep theirs at the same edges. Where a page ends between them, each has its own.</param>
    internal void LineCells(RangeRef range, BorderSides sides, BorderStyle style, StyleColor? color, bool both = false)
    {
        var line = Line(style, color);
        LineCells(range, sides, _ => line, both);
    }

    /// <inheritdoc cref="LineCells(RangeRef, BorderSides, BorderStyle, StyleColor?, bool)"/>
    internal void LineCells(RangeRef range, BorderSides sides, Func<BorderEdge, BorderEdge> line, bool both = false)
    {
        bool Has(BorderSides side) => (sides & side) != 0;
        // A range of more than half of the rows, up to the last, has neither an upper nor a lower edge, as whole columns have none (measured with each side of C5:D1048576).
        var columns = Most(range.Row, range.LastRow, Grid.Rows);
        // The rows and columns at the edges of the range, and those within. A whole column has no upper edge, a whole row no left one.
        foreach (var (top, bottom, first, last) in Bands(range.Row, range.LastRow, columns))
        {
            foreach (var (left, right, from, to) in Bands(range.Column, range.LastColumn, range.IsWholeRows))
            {
                var upper = top ? Has(BorderSides.Top) && !columns : Has(BorderSides.InsideHorizontal);
                var lower = bottom ? Has(BorderSides.Bottom) && !columns : Has(BorderSides.InsideHorizontal);
                var near = left ? Has(BorderSides.Left) && !range.IsWholeRows : Has(BorderSides.InsideVertical);
                var far = right ? Has(BorderSides.Right) && !range.IsWholeRows : Has(BorderSides.InsideVertical);
                // Of whole columns every row is one within, and of whole rows every column.
                if (columns)
                    upper = lower = Has(BorderSides.InsideHorizontal);
                if (range.IsWholeRows)
                    near = far = Has(BorderSides.InsideVertical);
                if (!(upper || lower || near || far || Has(BorderSides.DiagonalDown | BorderSides.DiagonalUp)))
                    continue;
                Restyle(new RangeRef(first, from, last, to), index =>
                {
                    var border = Workbook.Styles.CellFormat(index).Border;
                    // Both diagonals are one line: the last one given is that of both (measured).
                    var across = Has(BorderSides.DiagonalDown | BorderSides.DiagonalUp) ? line(border.Diagonal) : default;
                    var (down, up) = (Has(BorderSides.DiagonalDown) ? across.Style != BorderStyle.None : border.DiagonalDown, Has(BorderSides.DiagonalUp) ? across.Style != BorderStyle.None : border.DiagonalUp);
                    var diagonal = across.Style != BorderStyle.None ? across : down || up ? border.Diagonal : default;
                    return Workbook.Styles.EnsureBorders(index, border with
                    {
                        Top = upper ? line(border.Top) : border.Top, Bottom = lower ? line(border.Bottom) : border.Bottom,
                        Left = near ? line(border.Left) : border.Left, Right = far ? line(border.Right) : border.Right,
                        Diagonal = diagonal, DiagonalDown = down, DiagonalUp = up,
                    });
                }, said: new FormatChange());
            }
        }
        // The neighbours' lines at the same edges go.
        if (!both && Has(BorderSides.Top) && range.Row > 0 && !columns)
            Without(new RangeRef(range.Row - 1, range.Column, range.Row - 1, range.LastColumn), b => b.Bottom, b => b with { Bottom = default });
        if (!both && Has(BorderSides.Bottom) && range.LastRow < Grid.Rows - 1)
            Without(new RangeRef(range.LastRow + 1, range.Column, range.LastRow + 1, range.LastColumn), b => b.Top, b => b with { Top = default });
        if (!both && Has(BorderSides.Left) && range.Column > 0)
            Without(new RangeRef(range.Row, range.Column - 1, range.LastRow, range.Column - 1), b => b.Right, b => b with { Right = default });
        if (!both && Has(BorderSides.Right) && range.LastColumn < Grid.Columns - 1)
            Without(new RangeRef(range.Row, range.LastColumn + 1, range.LastRow, range.LastColumn + 1), b => b.Left, b => b with { Left = default });

        TableLooks.Formatted(this, range);

        void Without(RangeRef neighbours, Func<CellBorder, BorderEdge> edge, Func<CellBorder, CellBorder> rest)
        {
            // Of cells the sheet does not have, only those in a line of a format can have an edge.
            var cells = neighbours.Count > 1 << 16 ? new RangeRef(neighbours.Row, neighbours.Column, Math.Min(neighbours.LastRow, Math.Max(neighbours.Row, Cells.RowCount - 1)), neighbours.LastColumn) : neighbours;
            Restyle(cells, index => Workbook.Styles.CellFormat(index).Border is var border && edge(border).Style != BorderStyle.None ? Workbook.Styles.EnsureBorders(index, rest(border)) : index, lines: false, said: new FormatChange());
        }

        // The first line, the last, and those between them, each with whether it is the first and the last.
        static IEnumerable<(bool First, bool Last, int From, int To)> Bands(int first, int last, bool whole)
        {
            if (whole || first == last)
            {
                yield return (true, true, first, last);
                yield break;
            }
            yield return (true, false, first, first);
            if (last - first > 1)
                yield return (false, false, first + 1, last - 1);
            yield return (false, true, last, last);
        }
    }

    public void SetBorder(string ranges, BorderSides sides, BorderStyle style, StyleColor? color = null)
    {
        foreach (var range in Ranges(ranges))
            SetBorder(range, sides, style, color);
    }

    /// <summary>
    /// Gives cells a named style: one of the workbook's, or one of Excel's own by its English name ("Good", "Heading 1",
    /// "20% - Accent1", "Percent"), which the workbook then gets. The parts the style includes take the place of the
    /// cells' own; the others stay (measured: Good changes font and fill and leaves number format and alignment).
    /// </summary>
    public void SetNamedStyle(RangeRef range, string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        Formattable("formatCells");
        var style = Workbook.Styles.EnsureNamedStyle(name, Workbook.Culture) ?? throw new ArgumentException($"The workbook has no style {name}.", nameof(name));
        var texts = Workbook.Styles.Includes(style, FormatParts.Font) ? RichTexts(range) : [];
        Restyle(range, index => Workbook.Styles.EnsureNamed(index, style));
        foreach (var (row, column, runs) in texts)
            PutRuns(row, column, [.. runs.Select(run => run with { Font = Workbook.Styles.CellFormat(StyleIndex(row, column)).Font })]);
        Widen(range);
        PivotFormats.Given(this, range, Workbook.Styles.Change(style), whole: true);
        // Cells of a pivot table get the look of the style, but not the style itself (measured: make p1, "a style").
        foreach (var part in PivotFormats.Kept(this, range))
            Restyle(part, Workbook.Styles.Unnamed, lines: false);
    }

    public void SetNamedStyle(string ranges, string name)
    {
        foreach (var range in Ranges(ranges))
            SetNamedStyle(range, name);
    }

    /// <summary>The name of the style a cell's format is based on; "Normal" for a cell without one.</summary>
    public string NamedStyle(int row, int column)
    {
        var index = Workbook.Styles.CellFormat(FormatIndex(row, column)).NamedFormatIndex;
        return Workbook.Styles.NamedStyles.FirstOrDefault(s => s.FormatIndex == index)?.Name ?? "Normal";
    }

    internal static List<RangeRef> Ranges(string ranges)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        var list = new List<RangeRef>();
        foreach (var part in ranges.Split([',', ' ', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            list.Add(RangeRef.Parse(part));
        return list.Count > 0 ? list : throw new FormatException($"'{ranges}' names no range.");
    }

    /// <summary>Refuses what a protected sheet does not allow.</summary>
    internal void Formattable(string allowance)
    {
        RangeEditor.Ready(this);
        if (Refusals.Protection(this) is { } protection && (string?)protection.Attribute(allowance) is not ("0" or "false"))
            throw new InvalidOperationException(Refusals.Protected);
    }

    /// <summary>
    /// Gives every cell of a range the format a function makes of the one it shows. Whole columns and rows keep the
    /// format themselves; a cell the sheet does not have is made where it would show another format than its row or
    /// column now has (measured: a cell stands where a row made bold crosses a column filled before).
    /// </summary>
    /// <param name="said">What the change says, where it is the same for all cells.</param>
    internal void Restyle(RangeRef range, Func<int, int> change, bool lines = true, FormatChange? said = null)
    {
        Checked(range);
        var made = new Dictionary<int, int>();
        int Of(int index) => made.TryGetValue(index, out var to) ? to : made[index] = change(index);
        var (columns, rows) = (lines && range.IsWholeColumns, lines && range.IsWholeRows);
        if (lines && !columns && Most(range.Row, range.LastRow, Grid.Rows))
        {
            Keep(range, Of);
            columns = true;
        }
        // What cells the sheet does not have show now, where they will not show the line's format.
        var crossed = new List<(int Row, int Column, int Style)>();
        for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
        {
            if (Cells.Row(r) is not { Count: > 0 } || Cells.Edit(r) is not { } row)
                continue;
            for (var i = row.Find(range.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
                row.Cells[i].Style = Of(row.Cells[i].Style);
        }
        if (columns)
        {
            for (var r = range.Row; !rows && r < Cells.RowCount; r++)
            {
                if (Cells.Row(r) is not { } row || (row.Flags & RowFlags.CustomFormat) == 0 || Of(row.Style) == row.Style)
                    continue;
                for (var c = range.Column; c <= range.LastColumn; c++)
                {
                    if (Unsafe.IsNullRef(in Cells.Find(r, c)))
                        crossed.Add((r, c, Of(row.Style)));
                }
            }
            var list = ColumnList.Read(this);
            list.Change(range.Column, range.LastColumn, look => look with { Style = Of(look.Style) });
            list.Write();
        }
        if (rows)
        {
            for (var r = range.Row; r <= (columns ? Cells.RowCount - 1 : range.LastRow); r++)
            {
                var own = Cells.Row(r) is { } there && (there.Flags & RowFlags.CustomFormat) != 0;
                if (columns && !own)
                    continue;
                var row = Cells.EnsureRow(r);
                var before = own ? row.Style : 0;
                if (!own && !columns)
                {
                    foreach (var run in Runs().Where(run => run.Style != 0))
                    {
                        for (var c = run.First; c <= run.Last; c++)
                        {
                            if (Unsafe.IsNullRef(in Cells.Find(r, c)))
                                crossed.Add((r, c, Of(run.Style)));
                        }
                    }
                }
                row.Style = Of(before);
                row.Flags |= RowFlags.CustomFormat;
                // A cell where a column of a format crosses the row stands only where it shows something else than the row does.
                crossed.RemoveAll(x => x.Row == r && x.Style == row.Style);
                // A row of the default format says so only where it crosses a column of another one (measured).
                if (row.Style == 0 && !own && !Runs().Exists(run => run.Style != 0))
                    row.Flags &= ~RowFlags.CustomFormat;
                if (row.IsBlank)
                    Cells.Drop(r);
            }
        }
        if (!columns && !rows)
        {
            // Cells the sheet does not have show their row's format, or their column's.
            var plain = Of(0);
            foreach (var (r, c, style) in RangeEditor.Inherited(this, range))
            {
                if (Of(style) != style)
                    crossed.Add((r, c, Of(style)));
            }
            if (plain != 0)
            {
                var shown = crossed.Select(x => Grid.Key(x.Row, x.Column)).ToHashSet();
                for (var r = range.Row; r <= range.LastRow; r++)
                {
                    var row = Cells.EnsureRow(r);
                    for (var c = range.Column; c <= range.LastColumn; c++)
                    {
                        if (row.Find(c) < 0 && !shown.Contains(Grid.Key(r, c)) && Inherited(r, c) == 0)
                            row.Ensure(c).Style = plain;
                    }
                }
            }
        }
        foreach (var (r, c, style) in crossed)
            Cells.Ensure(r, c).Style = style;
        Refit(range.Row, range.LastRow, made.Any(m => Fitting.Wide(Workbook.Styles.CellFormat(m.Key)) || Fitting.Wide(Workbook.Styles.CellFormat(m.Value))));
        Bare(range);
        Round(range);
        if (lines)
            TableLooks.Formatted(this, range);
        TableEditor.Formatted(this, range, said);
        Touch();
    }

    /// <summary>
    /// Has the cells above a range whose columns are to carry its format show what they do: as cells of their own where it is a few columns, as rows of the format most of the columns
    /// have where it is all of them, with cells where others have another one (measured with fills and number formats from row 5 on, over columns, rows and sheets with fills of their own).
    /// </summary>
    void Keep(RangeRef range, Func<int, int> change)
    {
        var spans = Spans(range.Column, range.LastColumn);
        var most = range.IsWholeRows ? spans.GroupBy(s => s.Style).MaxBy(g => g.Sum(s => s.Last - s.First + 1))!.Key : -1;
        for (var r = 0; r < range.Row; r++)
        {
            if (Cells.Row(r) is { } there && (there.Flags & RowFlags.CustomFormat) != 0)
                continue;
            foreach (var (from, to, style) in spans)
            {
                if (range.IsWholeRows ? style == most : change(style) == style)
                    continue;
                for (var c = from; c <= to; c++)
                {
                    if (Unsafe.IsNullRef(in Cells.Find(r, c)))
                        Cells.Ensure(r, c).Style = style;
                }
            }
            if (range.IsWholeRows && Cells.EnsureRow(r) is var row)
                (row.Style, row.Flags) = (most, row.Flags | RowFlags.CustomFormat);
        }
    }

    /// <summary>The formats of some columns, in runs of the same one.</summary>
    internal List<(int First, int Last, int Style)> Spans(int first, int last)
    {
        var made = new List<(int First, int Last, int Style)>();
        var next = first;
        foreach (var run in Runs().Where(run => run.Last >= first && run.First <= last).OrderBy(run => run.First))
        {
            var (from, to) = (Math.Max(run.First, next), Math.Min(run.Last, last));
            if (from > next)
                made.Add((next, from - 1, 0));
            if (from <= to)
                made.Add((from, to, run.Style));
            next = Math.Max(next, to + 1);
        }
        if (next <= last)
            made.Add((next, last, 0));
        return made;
    }

    /// <summary>The runs of columns the sheet says something about.</summary>
    List<ColumnRun> Runs()
    {
        LoadColumns();
        return columns!;
    }

    /// <summary>Empty cells of the default format where neither row nor column has another are none, and rows that say nothing go with them.</summary>
    void Bare(RangeRef range)
    {
        for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
        {
            if (Cells.Row(r) is not { } row)
                continue;
            for (var i = row.Find(range.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn;)
            {
                ref readonly var cell = ref row.Cells[i];
                if (cell.Style == 0 && cell.Kind == ValueKind.Empty && (cell.Flags & ~CellFlags.Dirty) == 0 && Inherited(r, cell.Column) == 0)
                    Cells.Edit(r)!.RemoveAt(i);
                else
                    i++;
            }
            if (row.IsBlank)
                Cells.Drop(r);
        }
    }
}
