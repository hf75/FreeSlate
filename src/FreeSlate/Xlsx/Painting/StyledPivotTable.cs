using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;
using Kind = FreeSlate.Xlsx.Painting.PivotFrame.Kind;
using Line = FreeSlate.Xlsx.Painting.PivotFrame.Line;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// A pivot table as its style formats it: what each of its rows and columns shows, as the definition lists it (rowItems,
/// colItems), says which of the style's parts cover its cells. Measured against Excel 16 with 42 tables and styles that
/// format one part each:
/// <list type="bullet">
/// <item>The headers are the rows above the data, the first column all labels of the rows; the corner is the headers
/// above the labels but for the row that names the row fields.</item>
/// <item>A row that shows an item above the items inside it is that field's subheading, from the item's label to the
/// table's end; in tabular form the labels of a field that has another inside it are, each cell for itself. A subtotal
/// reaches from the label of its field to the end as well.</item>
/// <item>A label of the columns is its field's subheading, but not above the subtotals of the fields outside it; those of
/// the grand totals are where the data fields stand outermost. The columns of subtotals begin at the label of their field.</item>
/// <item>Stripes run over all rows and columns of data, totals and subheadings among them.</item>
/// </list>
/// </summary>
sealed class StyledPivotTable : StyledRange
{
    // Measured with a style that gives each part a color of its own: a subtotal's row and an item's row lie over the columns of subtotals, those over the headers.
    static readonly TableStylePart[] strength =
    [
        TableStylePart.PageFieldLabels, TableStylePart.PageFieldValues, TableStylePart.TotalRow, TableStylePart.LastColumn,
        TableStylePart.FirstColumnSubheading, TableStylePart.SecondColumnSubheading, TableStylePart.ThirdColumnSubheading,
        TableStylePart.FirstHeaderCell, TableStylePart.FirstRowSubheading, TableStylePart.SecondRowSubheading, TableStylePart.ThirdRowSubheading,
        TableStylePart.FirstSubtotalRow, TableStylePart.SecondSubtotalRow, TableStylePart.ThirdSubtotalRow, TableStylePart.BlankRow,
        TableStylePart.FirstSubtotalColumn, TableStylePart.SecondSubtotalColumn, TableStylePart.ThirdSubtotalColumn, TableStylePart.HeaderRow,
        TableStylePart.FirstColumn, TableStylePart.SecondRowStripe, TableStylePart.FirstRowStripe, TableStylePart.SecondColumnStripe, TableStylePart.FirstColumnStripe,
        TableStylePart.WholeTable,
    ];

    readonly PivotDefinition definition;
    readonly PivotTable table;
    readonly PivotFrame frame;
    readonly RangeRef body, data;
    readonly Line[] rows, columns;
    readonly int[] places, leaders;
    readonly bool[] outlined;

    public StyledPivotTable(PivotTable table, TableStyle style) : base(table.Sheet, table.TableRange, style, strength)
    {
        (this.table, definition, frame) = (table, table.Definition, new PivotFrame(table));
        (body, data, rows, columns) = (frame.Body, frame.Data, frame.Rows, frame.Columns);
        (places, leaders, outlined) = (frame.Places, frame.Leaders, frame.Outlined);
    }

    protected override (int First, int Last)? StripedRows => table.ShowRowStripes ? (data.Row, data.LastRow) : null;

    protected override (int First, int Last)? StripedColumns => table.ShowColumnStripes ? (data.Column, data.LastColumn) : null;

    public override bool Covers(TableStylePart part, int row, int column, out Sides outline)
    {
        outline = Sides.None;
        if (row < body.Row)
        {
            if (PivotFrame.Filter(definition, Range, row, column, out var second) < 0 || part != (second ? TableStylePart.PageFieldValues : TableStylePart.PageFieldLabels) && part != TableStylePart.WholeTable)
                return false;
            outline = Sides.All;
            return true;
        }
        if (!body.Contains(row, column))
            return false;
        outline = Outline(body, row, column);
        var (header, label) = (row < data.Row, column < data.Column);
        switch (part)
        {
            case TableStylePart.WholeTable:
                return true;
            case TableStylePart.HeaderRow:
                outline = Outline(body with { LastRow = data.Row - 1 }, row, column);
                return header && table.ShowColumnHeaders;
            case TableStylePart.FirstColumn:
                outline = Outline(body with { LastColumn = data.Column - 1 }, row, column);
                return label && table.ShowRowHeaders;
            case TableStylePart.FirstHeaderCell:
            {
                // The last header row names the row fields, where there are any.
                var corner = new RangeRef(body.Row, body.Column, data.Row - (definition.RowFields.Count > 0 ? 2 : 1), data.Column - 1);
                outline = Outline(corner, row, column);
                return corner.Contains(row, column) && definition.FirstDataRow > 1 && table.ShowColumnHeaders && table.ShowRowHeaders;
            }
            case TableStylePart.FirstRowStripe or TableStylePart.SecondRowStripe:
            {
                if (header || !InStripe(part, row, out var begins, out var ends))
                    return false;
                outline = outline & (Sides.Left | Sides.Right) | (begins ? Sides.Top : 0) | (ends ? Sides.Bottom : 0);
                return true;
            }
            case TableStylePart.FirstColumnStripe or TableStylePart.SecondColumnStripe:
            {
                if (header || !InStripe(part, column, out var begins, out var ends))
                    return false;
                outline = Outline(data, row, column) & (Sides.Top | Sides.Bottom) | (begins ? Sides.Left : 0) | (ends ? Sides.Right : 0);
                return true;
            }
            case TableStylePart.TotalRow:
                // A table with column fields and no row fields has one row, the total of all.
                outline |= Sides.Top | Sides.Bottom;
                return !header && (frame.RowLine(row) is { Kind: Kind.Grand } || definition.RowFields.Count == 0 && definition.ColumnFields.Count > 0);
            case TableStylePart.LastColumn:
                outline = Outline(body with { Row = frame.LabelRow(0) }, row, column) | Sides.Left | Sides.Right;
                return table.ShowLastColumn && !label && row >= frame.LabelRow(0) && (frame.ColumnLine(column) is { Kind: Kind.Grand } || definition.ColumnFields.Count == 0);
            case TableStylePart.BlankRow:
                outline |= Sides.Top | Sides.Bottom;
                return !header && frame.RowLine(row) is { Kind: Kind.Blank };
            case >= TableStylePart.FirstSubtotalRow and <= TableStylePart.ThirdSubtotalRow:
                return !header && frame.RowLine(row) is { Kind: Kind.Subtotal, Level: >= 0 } line && Rank(line.Level) == part - TableStylePart.FirstSubtotalRow && From(line.Level, row, column, out outline);
            case >= TableStylePart.FirstRowSubheading and <= TableStylePart.ThirdRowSubheading:
                return !header && table.ShowRowHeaders && Subheading(part - TableStylePart.FirstRowSubheading, row, column, out outline);
            case >= TableStylePart.FirstSubtotalColumn and <= TableStylePart.ThirdSubtotalColumn:
            {
                if (label || frame.ColumnLine(column) is not { Kind: Kind.Subtotal, Level: >= 0 } total || Rank(total.Level) != part - TableStylePart.FirstSubtotalColumn || row < frame.LabelRow(total.Level))
                    return false;
                outline = Outline(new RangeRef(frame.LabelRow(total.Level), column, body.LastRow, column), row, column);
                return true;
            }
            case >= TableStylePart.FirstColumnSubheading and <= TableStylePart.ThirdColumnSubheading:
            {
                var level = row - frame.LabelRow(0);
                if (!header || label || !table.ShowColumnHeaders || level < 0 || level >= definition.ColumnFields.Count || Rank(level) != part - TableStylePart.FirstColumnSubheading || !Labelled(level, column))
                    return false;
                var (begins, ends) = Edges(columns, column - data.Column, level);
                outline = Sides.Top | Sides.Bottom | (begins ? Sides.Left : 0) | (ends ? Sides.Right : 0);
                return true;
            }
            default:
                return false;
        }
    }

    /// <summary>Which of a part's three formats a level has: the outermost the first, those inside it the second and the third in turns.</summary>
    static int Rank(int level) => level == 0 ? 0 : 2 - level % 2;

    /// <summary>Whether a column's cell in the row of a column field's labels belongs to the field's subheading.</summary>
    bool Labelled(int level, int column) => frame.ColumnLine(column) is { } line
        && (line.Kind == Kind.Grand ? level == 0 && definition.ColumnFields[0] < 0 : line.Kind == Kind.Data || line.Level >= level);

    /// <summary>A row's cells from the label of a field to the table's end.</summary>
    bool From(int level, int row, int column, out Sides outline)
    {
        var line = new RangeRef(row, body.Column + places[Math.Min(level, places.Length - 1)], row, body.LastColumn);
        outline = Outline(line, row, column);
        return line.Contains(row, column);
    }

    bool Subheading(int rank, int row, int column, out Sides outline)
    {
        outline = Sides.None;
        if (frame.RowLine(row) is not { Kind: Kind.Data or Kind.Subtotal } line)
            return false;
        // A row above the items inside its own: from its label to the end.
        if (line is { Kind: Kind.Data, Level: >= 0 } && line.Level < places.Length - 1 && Rank(line.Level) == rank && From(line.Level, row, column, out outline))
            return true;
        // The labels of the fields in tabular form it stands within.
        for (var level = Math.Min(line.Level, places.Length - 2); level >= 0; level--)
        {
            if (outlined[level] || column != body.Column + places[level])
                continue;
            // Labels below those of a field around them count as that one's, but not below its last item (as Excel has it).
            // The columns of labels have the first, the second and the third format, not the fields (c-pivotprint, "CompactFirst").
            var leader = leaders[level];
            if (Rank(places[leader]) == rank && (leader == level ? level < line.Level : row - data.Row < LastItem(leader)))
            {
                // Each data field inside the item has lines around its row (c-pivotprint, "ValuesInner"), labels below another's have none.
                var (begins, ends) = leader == level ? Edges(rows, row - data.Row, Math.Max(level, definition.RowFields.IndexOf(-2))) : (false, false);
                outline = Sides.Left | Sides.Right | (begins ? Sides.Top : 0) | (ends ? Sides.Bottom : 0);
                return true;
            }
        }
        return false;
    }

    /// <summary>Whether a line is the first of those of an item of a level, and whether it is the last.</summary>
    static (bool Begins, bool Ends) Edges(Line[] lines, int index, int level) => (lines[index].Begins(level), index == lines.Length - 1 || lines[index + 1].Begins(level));

    /// <summary>The last row, counted from the first of data, that shows an item of a field with others inside it.</summary>
    int LastItem(int level) => Array.FindLastIndex(rows, l => l.Kind == Kind.Data && l.Level == level);
}
