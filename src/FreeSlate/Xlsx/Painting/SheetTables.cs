using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The tables and pivot tables of a sheet whose styles format its cells. A cell's own format lies over what the style of
/// its table makes of it (<see cref="FormatOverlay.Under"/>).
/// </summary>
sealed class SheetTables
{
    readonly Worksheet sheet;
    readonly Tables tables;
    readonly List<(PivotTable Table, PivotDefinition Definition)> pivots = [];
    readonly List<StyledRange> ranges = [];
    readonly int looks;
    int revision;

    SheetTables(Worksheet sheet)
    {
        this.sheet = sheet;
        sheet.Load();
        (tables, revision) = (sheet.Workbook.Tables, sheet.Workbook.Revision);
        var styles = sheet.Workbook.Styles;
        looks = styles.TableLooks;
        foreach (var table in sheet.Tables)
        {
            if (styles.TableStyle(table.StyleName) is { } style)
                ranges.Add(new StyledTable(table, style));
        }
        foreach (var pivot in sheet.PivotTables)
        {
            pivots.Add((pivot, pivot.Definition));
            if (styles.TableStyle(pivot.StyleName) is { } style && !pivot.Definition.IsEmpty)
                ranges.Add(new StyledPivotTable(pivot, style));
        }
    }

    public static SheetTables Read(Worksheet sheet) => new(sheet);

    PivotLabels? labels;

    /// <summary>The buttons of the sheet's pivot tables and the room their labels keep for them.</summary>
    public PivotLabels Labels => labels ??= new PivotLabels(pivots.Select(p => p.Table));

    /// <summary>The sheet has no cell a table style formats.</summary>
    public bool IsEmpty => ranges.Count == 0;

    /// <summary>The cells table styles format.</summary>
    public IEnumerable<RangeRef> Areas => ranges.Select(r => r.Range);

    /// <summary>Whether the sheet's tables are still those read.</summary>
    public bool IsCurrent
    {
        get
        {
            var book = sheet.Workbook;
            if (revision == book.Revision)
                return true;
            if (!ReferenceEquals(tables, book.Tables) || looks != book.Styles.TableLooks)
                return false;
            var now = sheet.PivotTables;
            if (now.Count != pivots.Count)
                return false;
            for (var i = 0; i < now.Count; i++)
            {
                if (!ReferenceEquals(now[i], pivots[i].Table) || !ReferenceEquals(now[i].Definition, pivots[i].Definition))
                    return false;
            }
            revision = book.Revision;
            return true;
        }
    }

    /// <summary>The format a cell is shown with: its own, and under it what the style of its table makes of the cell; <paramref name="cell"/> itself where that is nothing.</summary>
    public CellFormat Apply(int row, int column, CellFormat cell)
    {
        foreach (var range in ranges)
        {
            if (range.Range.Contains(row, column))
                return range.Look(row, column)?.Under(cell) ?? cell;
        }
        return cell;
    }

    /// <summary>How strong the part of the style is that gives a cell the line at a side, beside the others of the style.</summary>
    public byte Strength(int row, int column, Sides side)
    {
        foreach (var range in ranges)
        {
            if (range.Range.Contains(row, column))
                return range.Look(row, column)?.Strength(side) ?? 0;
        }
        return 0;
    }

    /// <summary>The format of <see cref="Apply"/> as far as its font goes: what counts for the room a cell's text takes.</summary>
    public CellFormat ApplyFont(int row, int column, CellFormat cell)
    {
        foreach (var range in ranges)
        {
            if (range.Range.Contains(row, column))
                return range.Look(row, column, fontOnly: true)?.Under(cell) ?? cell;
        }
        return cell;
    }
}

/// <summary>A range whose cells a table style formats: which of the style's parts cover which cells.</summary>
abstract class StyledRange
{
    protected readonly Worksheet sheet;
    readonly TableStyle style;
    /// <summary>The parts the style has a format for, from the strongest to the weakest; those that make letters wider or narrower.</summary>
    readonly TableStylePart[] parts, fonts;
    readonly Dictionary<(uint Parts, UInt128 Outlines), FormatOverlay> looks = [];
    int revision = -1;
    Stripes? rowStripes, columnStripes;

    protected StyledRange(Worksheet sheet, RangeRef range, TableStyle style, TableStylePart[] strength)
    {
        (this.sheet, Range, this.style) = (sheet, range, style);
        parts = [.. strength.Where(p => style[p] != null)];
        fonts = [.. parts.Where(p => style[p] is { } format && (format.Bold != null || format.Italic != null || format.FontName != null || format.FontSize != null))];
    }

    public RangeRef Range { get; }

    /// <summary>Whether a part covers a cell of the range, and which of the cell's sides lie on the outline of what it covers there.</summary>
    public abstract bool Covers(TableStylePart part, int row, int column, out Sides outline);

    /// <summary>What the style makes of a cell, the same object for all cells it makes the same of; null for nothing.</summary>
    public FormatOverlay? Look(int row, int column, bool fontOnly = false)
    {
        var (covering, outlines) = (0u, UInt128.Zero);
        foreach (var part in fontOnly ? fonts : parts)
        {
            if (Covers(part, row, column, out var outline))
                (covering, outlines) = (covering | 1u << (int)part, outlines | (UInt128)(byte)outline << 4 * (int)part);
        }
        if (covering == 0)
            return null;
        if (!looks.TryGetValue((covering, outlines), out var look))
        {
            look = new FormatOverlay();
            for (var i = 0; i < parts.Length; i++)
            {
                if ((covering & 1u << (int)parts[i]) != 0)
                    look.Take(style[parts[i]]!, (Sides)(byte)(outlines >> 4 * (int)parts[i] & 15), (byte)(parts.Length - i));
            }
            looks.Add((covering, outlines), look);
        }
        return look;
    }

    /// <summary>The sides of a cell on the outline of a range.</summary>
    protected static Sides Outline(in RangeRef range, int row, int column) =>
        (column == range.Column ? Sides.Left : 0) | (column == range.LastColumn ? Sides.Right : 0) | (row == range.Row ? Sides.Top : 0) | (row == range.LastRow ? Sides.Bottom : 0);

    /// <summary>
    /// Rows or columns in stripes, so many of the first and so many of the second in turns. Only those that are shown
    /// count: hidden ones have none (measured).
    /// </summary>
    sealed class Stripes
    {
        readonly int first, last, one, two;
        readonly int[] hidden;

        public Stripes(int first, int last, int one, int two, Func<int, bool> hides)
        {
            (this.first, this.last, this.one, this.two) = (first, last, one, two);
            var found = new List<int>();
            for (var line = first; line <= last; line++)
            {
                if (hides(line))
                    found.Add(line);
            }
            hidden = [.. found];
        }

        /// <summary>Whether a line is in the first stripe, or in the second, and whether it is that stripe's first or last line.</summary>
        public bool Holds(int line, bool second, out bool begins, out bool ends)
        {
            (begins, ends) = (false, false);
            if (line < first || line > last)
                return false;
            var before = Array.BinarySearch(hidden, line);
            if (before >= 0)
                return false;
            var place = line - first - ~before;
            var turn = place % (one + two);
            if (turn >= one != second)
                return false;
            begins = turn == 0 || turn == one;
            ends = turn == one - 1 || turn == one + two - 1 || place == last - first - hidden.Length;
            return true;
        }
    }

    /// <summary>The rows and the columns that stand in stripes; null for none.</summary>
    protected abstract (int First, int Last)? StripedRows { get; }

    protected abstract (int First, int Last)? StripedColumns { get; }

    /// <summary>Whether a line is in the one stripe or the other of the rows or of the columns.</summary>
    protected bool InStripe(TableStylePart part, int line, out bool begins, out bool ends)
    {
        // Lines may have been hidden or shown since they were counted.
        if (revision != sheet.Workbook.Revision)
            (rowStripes, columnStripes, revision) = (null, null, sheet.Workbook.Revision);
        Stripes? stripes;
        if (part is TableStylePart.FirstRowStripe or TableStylePart.SecondRowStripe)
        {
            stripes = rowStripes ??= StripedRows is var (first, last) ? new Stripes(first, last, style.StripeSize(TableStylePart.FirstRowStripe), style.StripeSize(TableStylePart.SecondRowStripe),
                r => sheet.Cells.Row(r) is { } row ? (row.Flags & RowFlags.Hidden) != 0 : sheet.Cells.HidesNew) : null;
        }
        else
        {
            stripes = columnStripes ??= StripedColumns is var (first, last) ? new Stripes(first, last, style.StripeSize(TableStylePart.FirstColumnStripe), style.StripeSize(TableStylePart.SecondColumnStripe),
                c => sheet.ColumnPixels(c) == 0) : null;
        }
        (begins, ends) = (false, false);
        return stripes != null && stripes.Holds(line, part is TableStylePart.SecondRowStripe or TableStylePart.SecondColumnStripe, out begins, out ends);
    }
}

/// <summary>A table as its style formats it (measured against Excel 16 with styles that format one part each).</summary>
sealed class StyledTable : StyledRange
{
    static readonly TableStylePart[] strength =
    [
        TableStylePart.LastTotalCell, TableStylePart.FirstTotalCell, TableStylePart.LastHeaderCell, TableStylePart.FirstHeaderCell, TableStylePart.TotalRow, TableStylePart.HeaderRow,
        TableStylePart.FirstColumn, TableStylePart.LastColumn, TableStylePart.SecondRowStripe, TableStylePart.FirstRowStripe, TableStylePart.SecondColumnStripe, TableStylePart.FirstColumnStripe,
        TableStylePart.WholeTable,
    ];

    readonly Table table;
    readonly RangeRef data;

    public StyledTable(Table table, TableStyle style) : base(table.Sheet, table.Range, style, strength)
    {
        this.table = table;
        var (first, last) = table.DataRows;
        data = Range with { Row = first, LastRow = last };
    }

    protected override (int First, int Last)? StripedRows => table.ShowRowStripes ? (data.Row, data.LastRow) : null;

    protected override (int First, int Last)? StripedColumns => table.ShowColumnStripes ? (data.Column, data.LastColumn) : null;

    public override bool Covers(TableStylePart part, int row, int column, out Sides outline)
    {
        outline = Outline(Range, row, column);
        var (header, total) = (row < data.Row, row > data.LastRow);
        switch (part)
        {
            case TableStylePart.WholeTable:
                return true;
            case TableStylePart.HeaderRow:
                outline |= Sides.Top | Sides.Bottom;
                return header;
            case TableStylePart.TotalRow:
                outline |= Sides.Top | Sides.Bottom;
                return total;
            case TableStylePart.FirstColumn:
                outline |= Sides.Left | Sides.Right;
                return table.ShowFirstColumn && column == Range.Column;
            case TableStylePart.LastColumn:
                outline |= Sides.Left | Sides.Right;
                return table.ShowLastColumn && column == Range.LastColumn;
            case TableStylePart.FirstHeaderCell:
                outline = Sides.All;
                return header && table.ShowFirstColumn && column == Range.Column;
            case TableStylePart.LastHeaderCell:
                outline = Sides.All;
                return header && table.ShowLastColumn && column == Range.LastColumn;
            case TableStylePart.FirstTotalCell:
                outline = Sides.All;
                return total && table.ShowFirstColumn && column == Range.Column;
            case TableStylePart.LastTotalCell:
                outline = Sides.All;
                return total && table.ShowLastColumn && column == Range.LastColumn;
            case TableStylePart.FirstRowStripe or TableStylePart.SecondRowStripe:
            {
                if (header || total || !InStripe(part, row, out var begins, out var ends))
                    return false;
                outline = outline & (Sides.Left | Sides.Right) | (begins ? Sides.Top : 0) | (ends ? Sides.Bottom : 0);
                return true;
            }
            case TableStylePart.FirstColumnStripe or TableStylePart.SecondColumnStripe:
            {
                if (header || total || !InStripe(part, column, out var begins, out var ends))
                    return false;
                outline = Outline(data, row, column) & (Sides.Top | Sides.Bottom) | (begins ? Sides.Left : 0) | (ends ? Sides.Right : 0);
                return true;
            }
            default:
                return false;
        }
    }
}
