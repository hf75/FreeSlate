namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// A block of cells moved elsewhere, on its sheet or onto another, as Excel's Cut and Paste moves it (Range.Cut with a
/// destination). Measured against Excel 16:
/// <list type="bullet">
/// <item>A reference that lies in the block goes with it, to the other sheet where the block goes there.</item>
/// <item>A reference that lies in the cells the block is put onto becomes #REF!; an area those cells take an edge
/// of, all across, loses that edge where they reach out of the area across the lines the block moves along
/// (measured: B7:C8 is B7:C7 once B5:C6 is moved to B8; A5:A10 stays once A3:A4 is moved to A5, B8:C9 once B5:B6 is
/// moved to B8).</item>
/// <item>An area of whose edge the block is all across, the rest of it staying, takes the place of that edge with it
/// where it moves across that edge on the same sheet, the rest staying where it is: it reaches from the rest to the
/// edge's new place (measured: B5:C10 is B2:C10 once B5:C6 is moved to B2, B7:C10 once moved to B8, B1:C6 is B1:C9
/// once moved to B8); not where the edge comes to lie on the other side of the rest, apart from it (B4:C5 stays once
/// B5:C6 is moved to B2), and not where the block moves along the edge (B5:C10 stays once B5:C6 is moved to E5). Where
/// the block goes onto another sheet, the area keeps the rest (A1:A10 is A1:A4 once A5:A10 is moved to Sheet3). This
/// comes first where the block is put onto the rest (measured: B4:C5 is B4:C4 once B5:C6 is moved to B4, B5:C6 once
/// B1:C4 is moved to B3).</item>
/// <item>Other references stay as they are, areas the block takes a middle part of or part of an edge among them.</item>
/// </list>
/// A defined name's references follow the cells where their coordinates are all absolute; one with relative
/// coordinates stays as it is (measured: Rel, Sheet1!A5, stays once A1:A10 is moved).
/// </summary>
sealed class BlockMove : CellEdit
{
    /// <summary>The cells moved, on <see cref="CellEdit.Sheet"/>.</summary>
    public readonly RangeRef Block;

    /// <summary>The sheet the cells go to.</summary>
    public readonly Worksheet Target;

    /// <summary>The cells the block is put onto, on <see cref="Target"/>.</summary>
    public readonly RangeRef Destination;

    public BlockMove(Worksheet sheet, RangeRef block, Worksheet target, CellRef to) : base(sheet)
    {
        (Block, Target) = (block, target);
        Destination = new RangeRef(to.Row, to.Column, to.Row + block.Rows - 1, to.Column + block.Columns - 1);
    }

    /// <summary>How far the cells move down and right.</summary>
    public int Down => Destination.Row - Block.Row;

    public int Right => Destination.Column - Block.Column;

    /// <summary>Whether the block stays on its sheet.</summary>
    public bool OnItsSheet => ReferenceEquals(Sheet, Target);

    public override IEnumerable<Worksheet> Sheets => OnItsSheet ? [Sheet] : [Sheet, Target];

    public override IEnumerable<RangeRef> Cuts(Worksheet sheet)
    {
        if (ReferenceEquals(sheet, Sheet))
            yield return Block;
        if (ReferenceEquals(sheet, Target))
            yield return Destination;
    }

    public override Fate Map(ref Worksheet sheet, ref RangeRef area, bool single)
    {
        var source = ReferenceEquals(sheet, Sheet);
        var target = ReferenceEquals(sheet, Target);
        if (!source && !target)
            return Fate.Kept;
        if (source && Block.Contains(area))
        {
            area = Offset(area);
            sheet = Target;
            return Fate.Moved;
        }
        if (!single && source && Edge(area, Block) is { } edge && !Whole(area, edge.Rows))
        {
            if (Follow(ref area, edge))
                return Fate.Moved;
            return target && Destination.Contains(area) ? Fate.Lost : Fate.Kept;
        }
        if (target && Destination.Contains(area))
            return Fate.Lost;
        if (single)
            return Fate.Kept;
        // The cells written over take an edge of an area they reach out of, across the lines the block moves along
        // (measured: B7:C8 is B8:C8 once B5:C6 is moved to B6; A5:A10 stays once A3:A4 is moved to A5, B8:C9 once B5:B6
        // is moved to B8).
        if (target && Edge(area, Destination) is { } written && !Whole(area, written.Rows) && !area.Contains(Destination)
            && (!OnItsSheet || (written.Rows ? Right == 0 : Down == 0)))
        {
            area = Rest(area, written);
            return Fate.Moved;
        }
        return Fate.Kept;
    }

    /// <summary>An area whose edge the block takes all across, reaching from the rest of it to where the edge goes; false where it stays.</summary>
    bool Follow(ref RangeRef area, (RangeRef Part, bool Rows, bool Leading) edge)
    {
        if (!OnItsSheet)
        {
            area = Rest(area, edge);
            return true;
        }
        // Along the edge's lines alone: the block moves across them, not along them.
        if (edge.Rows ? Right != 0 : Down != 0)
            return false;
        var rest = Rest(area, edge);
        var moved = Offset(edge.Part);
        var (restFirst, restLast) = edge.Rows ? (rest.Row, rest.LastRow) : (rest.Column, rest.LastColumn);
        var (first, last) = edge.Rows ? (moved.Row, moved.LastRow) : (moved.Column, moved.LastColumn);
        var (areaFirst, areaLast) = edge.Rows ? (area.Row, area.LastRow) : (area.Column, area.LastColumn);
        // The edge on the other side of the rest, apart from the area: the area cannot reach there.
        if (edge.Leading ? first > restLast && first > areaLast + 1 : last < restFirst && last < areaFirst - 1)
            return false;
        var (from, to) = (Math.Min(restFirst, first), Math.Max(restLast, last));
        area = edge.Rows ? area with { Row = from, LastRow = to } : area with { Column = from, LastColumn = to };
        return true;
    }

    /// <summary>Whether an area reaches across all rows (all columns): its edges are the sheet's, which nothing moves.</summary>
    static bool Whole(RangeRef area, bool rows) => rows ? area.Row == 0 && area.LastRow == Grid.Rows - 1 : area.Column == 0 && area.LastColumn == Grid.Columns - 1;

    public override bool Place(ref Worksheet sheet, ref int row, ref int column)
    {
        if (ReferenceEquals(sheet, Sheet) && Block.Contains(row, column))
        {
            sheet = Target;
            row += Down;
            column += Right;
            return true;
        }
        return !(ReferenceEquals(sheet, Target) && Destination.Contains(row, column));
    }

    RangeRef Offset(RangeRef area) => new(area.Row + Down, area.Column + Right, area.LastRow + Down, area.LastColumn + Right);

    /// <summary>
    /// The part of an area at one of its edges that cells cover all across, the rest of the area beside it: rows at its
    /// top (Leading) or bottom, or columns at its left (Leading) or right. Null where they cover no such edge.
    /// </summary>
    static (RangeRef Part, bool Rows, bool Leading)? Edge(RangeRef area, RangeRef cells)
    {
        if (cells.Intersect(area) is not { } part)
            return null;
        if (cells.Column <= area.Column && cells.LastColumn >= area.LastColumn)
        {
            if (part.Row == area.Row && part.LastRow < area.LastRow)
                return (part, true, true);
            if (part.Row > area.Row && part.LastRow == area.LastRow)
                return (part, true, false);
        }
        if (cells.Row <= area.Row && cells.LastRow >= area.LastRow)
        {
            if (part.Column == area.Column && part.LastColumn < area.LastColumn)
                return (part, false, true);
            if (part.Column > area.Column && part.LastColumn == area.LastColumn)
                return (part, false, false);
        }
        return null;
    }

    /// <summary>An area without the part at its edge.</summary>
    static RangeRef Rest(RangeRef area, (RangeRef Part, bool Rows, bool Leading) edge) => edge switch
    {
        { Rows: true, Leading: true } => area with { Row = edge.Part.LastRow + 1 },
        { Rows: true, Leading: false } => area with { LastRow = edge.Part.Row - 1 },
        { Rows: false, Leading: true } => area with { Column = edge.Part.LastColumn + 1 },
        _ => area with { LastColumn = edge.Part.Column - 1 },
    };
}

/// <summary>
/// Cells written over or emptied where they are (Excel's Copy onto them, its Clear): references to them stay as they
/// are, the formats by condition and validations the cells had besides go from them.
/// </summary>
sealed class Overwrite(Worksheet sheet, RangeRef range) : CellEdit(sheet)
{
    public readonly RangeRef Range = range;

    public override Fate Map(ref Worksheet sheet, ref RangeRef area, bool single) => Fate.Kept;

    public override bool Place(ref Worksheet sheet, ref int row, ref int column) => !(ReferenceEquals(sheet, Sheet) && Range.Contains(row, column));

    public override IEnumerable<RangeRef> Cuts(Worksheet sheet) => ReferenceEquals(sheet, Sheet) ? [Range] : [];
}

/// <summary>
/// A formula of a cell in a table as Excel shows it there: a column of the cell's own table, or the column's cell in the
/// formula's row, goes without the table's name (measured: [Qty], [@Qty] for Own[Qty], Own[[#This Row],[Qty]]; every
/// other part of the table keeps it, Own[[#Headers],[Qty]], Own[[Qty]:[Price]], Own[@]).
/// </summary>
sealed class OwnTableNames(string own) : NodeRewriter
{
    protected override Node Reference(RefNode node) => node;

    protected override Node Table(TableRefNode table) =>
        string.Equals(table.Table, own, StringComparison.OrdinalIgnoreCase)
        && StructuredReference.Parse(table.Table, table.Specifier) is { FirstColumn: not null, LastColumn: null, All: false, Data: false, Headers: false, Totals: false }
            ? new TableRefNode(null, table.Specifier) { Space = table.Space } : table;

    public ParsedFormula Of(ParsedFormula formula)
    {
        var root = Visit(formula.Root);
        return ReferenceEquals(root, formula.Root) ? formula : new ParsedFormula(root, formula.Trailing);
    }
}

/// <summary>
/// A formula written for another cell, as Excel's Copy writes it there: relative coordinates keep their distance from
/// the cell, absolute ones stay; a reference that would come to lie off the sheet is #REF! (measured: =XFD1 copied two
/// columns to the right is =#REF!, SUM(FavoriteGUI!A:B) copied one column to the left is SUM(FavoriteGUI!#REF!)).
/// </summary>
sealed class Relocation : NodeRewriter
{
    int fromRow, fromColumn, toRow, toColumn;

    /// <summary>Tables copied, by their names, with the names of their copies: the formulas copied with them name the copies.</summary>
    public Dictionary<string, string>? Tables { get; init; }

    protected override Node Table(TableRefNode table) =>
        Tables != null && table.Table != null && Tables.TryGetValue(table.Table, out var name) ? new TableRefNode(name, table.Specifier) { Space = table.Space } : table;

    /// <summary>The formula for the other cell; null where it reads there as written.</summary>
    public ParsedFormula? At(ParsedFormula formula, int row, int column, int newRow, int newColumn)
    {
        (fromRow, fromColumn, toRow, toColumn) = (row, column, newRow, newColumn);
        var root = Visit(formula.Root);
        return ReferenceEquals(root, formula.Root) ? null : new ParsedFormula(root, formula.Trailing);
    }

    protected override Node Reference(RefNode node)
    {
        var off = node.Kind switch
        {
            RefKind.Columns => Off(node.Column1, node.ColumnAbsolute1, fromColumn, toColumn, Grid.Columns) || Off(node.Column2, node.ColumnAbsolute2, fromColumn, toColumn, Grid.Columns),
            RefKind.Rows => Off(node.Row1, node.RowAbsolute1, fromRow, toRow, Grid.Rows) || Off(node.Row2, node.RowAbsolute2, fromRow, toRow, Grid.Rows),
            RefKind.Cell => Off(node.Row1, node.RowAbsolute1, fromRow, toRow, Grid.Rows) || Off(node.Column1, node.ColumnAbsolute1, fromColumn, toColumn, Grid.Columns),
            _ => Off(node.Row1, node.RowAbsolute1, fromRow, toRow, Grid.Rows) || Off(node.Row2, node.RowAbsolute2, fromRow, toRow, Grid.Rows)
                 || Off(node.Column1, node.ColumnAbsolute1, fromColumn, toColumn, Grid.Columns) || Off(node.Column2, node.ColumnAbsolute2, fromColumn, toColumn, Grid.Columns),
        };
        return off ? new ErrorNode(CellError.Reference, node.Sheet == null ? "#REF!" : node.Sheet.Text + "!#REF!") { Space = node.Space } : node;
    }

    /// <summary>Whether a relative coordinate leaves the sheet once its formula is written for the other cell.</summary>
    static bool Off(int stored, bool absolute, int from, int to, int size)
    {
        if (absolute)
            return false;
        var at = RefNode.At(stored, false, from, size) - from + to;
        return at < 0 || at >= size;
    }
}

/// <summary>
/// Writes a formula for a cell copied with rows and columns exchanged: a cell two rows up is two columns to the left
/// there. A reference with a coordinate that stays exchanges that too (=$A1 reads a row that stays, =D$1); one all of
/// whose coordinates stay keeps naming its cell.
/// </summary>
sealed class Transposition : NodeRewriter
{
    int fromRow, fromColumn, toRow, toColumn;

    public ParsedFormula At(ParsedFormula formula, int row, int column, int newRow, int newColumn)
    {
        (fromRow, fromColumn, toRow, toColumn) = (row, column, newRow, newColumn);
        var root = Visit(formula.Root);
        return ReferenceEquals(root, formula.Root) ? formula : new ParsedFormula(root, formula.Trailing);
    }

    protected override Node Reference(RefNode node)
    {
        var made = new RefNode { Sheet = node.Sheet, Space = node.Space, Kind = node.Kind };
        var off = false;
        if (node.Kind == RefKind.Columns)
        {
            if (node.ColumnAbsolute1 && node.ColumnAbsolute2)
                return node;
            made.Kind = RefKind.Rows;
            (made.Row1, made.RowAbsolute1) = Row(node.Column1, node.ColumnAbsolute1);
            (made.Row2, made.RowAbsolute2) = Row(node.Column2, node.ColumnAbsolute2);
        }
        else if (node.Kind == RefKind.Rows)
        {
            if (node.RowAbsolute1 && node.RowAbsolute2)
                return node;
            made.Kind = RefKind.Columns;
            (made.Column1, made.ColumnAbsolute1) = Column(node.Row1, node.RowAbsolute1);
            (made.Column2, made.ColumnAbsolute2) = Column(node.Row2, node.RowAbsolute2);
        }
        else
        {
            if (node.RowAbsolute1 && node.ColumnAbsolute1 && (node.Kind == RefKind.Cell || node.RowAbsolute2 && node.ColumnAbsolute2))
                return node;
            (made.Row1, made.RowAbsolute1) = Row(node.Column1, node.ColumnAbsolute1);
            (made.Column1, made.ColumnAbsolute1) = Column(node.Row1, node.RowAbsolute1);
            (made.Row2, made.RowAbsolute2) = Row(node.Column2, node.ColumnAbsolute2);
            (made.Column2, made.ColumnAbsolute2) = Column(node.Row2, node.RowAbsolute2);
        }
        return off ? new ErrorNode(CellError.Reference, node.Sheet == null ? "#REF!" : node.Sheet.Text + "!#REF!") { Space = node.Space } : made;

        // The row a column becomes, and the column a row becomes: as far from the cell, or the one that stays.
        (int, bool) Row(int stored, bool absolute) => Turned(stored, absolute, fromColumn, toRow, Grid.Columns, Grid.Rows);
        (int, bool) Column(int stored, bool absolute) => Turned(stored, absolute, fromRow, toColumn, Grid.Rows, Grid.Columns);

        (int, bool) Turned(int stored, bool absolute, int from, int to, int size, int newSize)
        {
            var at = RefNode.At(stored, absolute, from, size);
            var there = absolute ? at : to + at - from;
            off |= there < 0 || there >= newSize;
            return (absolute ? at : at - from, absolute);
        }
    }
}
