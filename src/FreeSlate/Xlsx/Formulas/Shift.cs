namespace FreeSlate.Xlsx.Formulas;

/// <summary>What an edit does to a reference: keeps it, moves it to other cells (perhaps of another sheet), or loses it.</summary>
enum Fate : byte
{
    Kept,
    Moved,
    /// <summary>The cells are gone: the reference becomes #REF!.</summary>
    Lost,
}

/// <summary>
/// An edit that moves cells: rows or columns put in or taken out, cells shifted, a range moved elsewhere. Excel keeps
/// every reference of the workbook naming the cells it named, wherever they go, and makes one whose cells are gone
/// #REF!; an edit says what becomes of a reference and where a cell goes.
/// </summary>
abstract class CellEdit(Worksheet sheet)
{
    /// <summary>The sheet whose cells move.</summary>
    public readonly Worksheet Sheet = sheet;

    /// <summary>
    /// What becomes of a reference to an area of a sheet: kept, moved (to the area given back, of the sheet given
    /// back), or lost. A reference to one cell is <paramref name="single"/>: it moves as a cell, where the corners of
    /// an area may move apart.
    /// </summary>
    public abstract Fate Map(ref Worksheet sheet, ref RangeRef area, bool single);

    /// <summary>Where a cell of a sheet is after the edit; false for a cell the edit takes away.</summary>
    public abstract bool Place(ref Worksheet sheet, ref int row, ref int column);

    /// <summary>The sheets whose cells the edit moves, takes away or writes over.</summary>
    public virtual IEnumerable<Worksheet> Sheets => [Sheet];

    /// <summary>Whether the edit moves, takes away or writes over cells of a sheet.</summary>
    public bool Touches(Worksheet sheet) => Sheets.Contains(sheet);

    /// <summary>
    /// The rectangles of a sheet whose cells go elsewhere or are written over as a whole: the ranges of conditional
    /// formats and validations are cut at their edges. None for edits that cut along their lines instead.
    /// </summary>
    public virtual IEnumerable<RangeRef> Cuts(Worksheet sheet) => [];
}

/// <summary>
/// Rows or columns put in or taken out (Excel's Insert and Delete of whole rows and columns), or cells shifted down,
/// right, up or left (Insert and Delete of cells): the same, along a band of columns (of rows) instead of the whole
/// sheet. Measured against Excel:
/// <list type="bullet">
/// <item>Lines put in at a place move every reference at or after it; an area that begins before and ends at or
/// after it grows. A cell pushed beyond the sheet's last line is lost, the end of an area stops at the last line.</item>
/// <item>Lines taken out lose the references that lie in them; an area that reaches into them loses the lines it
/// had there, and an area that reaches to the sheet's last line keeps reaching there.</item>
/// <item>References that span all the lines (whole columns where rows move) stay as they are.</item>
/// <item>Cells shifted in a band move references that lie in the band's columns (rows) alone; a reference across the
/// band whose lines are all taken out loses the band's part where the band takes one side of it.</item>
/// </list>
/// </summary>
sealed class LineEdit : CellEdit
{
    /// <summary>Rows (true) or columns (false) move.</summary>
    public readonly bool Rows;

    /// <summary>Lines are put in (true) or taken out.</summary>
    public readonly bool Insert;

    /// <summary>The first line put in or taken out, counted from zero, and how many.</summary>
    public readonly int At, Count;

    /// <summary>The columns (where rows move) or rows (where columns move) that move: all of them for whole lines.</summary>
    public readonly int BandFirst, BandLast;

    /// <summary>Lines put in take nothing from the line before them: neither its formats nor those by condition and its validations.</summary>
    public bool Plain { get; init; }

    /// <summary>Lines put in take their formats from the line behind them; <see cref="Plain"/> goes with it.</summary>
    public bool Behind { get; init; }

    /// <summary>
    /// Lines put in among a table's take formats by condition and validations only of ranges that reach over them, not of
    /// those that end before them (measured: E3:E6 stays so when a row is put in before the last of the table B2:E7).
    /// </summary>
    public bool Within { get; init; }

    public LineEdit(Worksheet sheet, bool rows, bool insert, int at, int count, int bandFirst, int bandLast) : base(sheet)
    {
        (Rows, Insert, At, Count, BandFirst, BandLast) = (rows, insert, at, count, bandFirst, bandLast);
    }

    /// <summary>The last line of the sheet in the direction lines move.</summary>
    public int Max => Rows ? Grid.Rows - 1 : Grid.Columns - 1;

    /// <summary>The last line put in or taken out.</summary>
    public int Last => At + Count - 1;

    /// <summary>Whether whole rows or columns move, not cells of a band.</summary>
    public bool Whole => BandFirst == 0 && BandLast == (Rows ? Grid.Columns - 1 : Grid.Rows - 1);

    public override Fate Map(ref Worksheet sheet, ref RangeRef area, bool single)
    {
        if (!ReferenceEquals(sheet, Sheet))
            return Fate.Kept;
        var (a1, a2, b1, b2) = Rows ? (area.Row, area.LastRow, area.Column, area.LastColumn) : (area.Column, area.LastColumn, area.Row, area.LastRow);
        var max = Max;
        if (a1 == 0 && a2 == max)
            return Fate.Kept;
        var inBand = b1 >= BandFirst && b2 <= BandLast;
        var (n1, n2, m1, m2) = (a1, a2, b1, b2);
        if (Insert)
        {
            if (!inBand)
                return Fate.Kept;
            if (a1 >= At)
                n1 += Count;
            if (a2 >= At)
                n2 += Count;
            if (n1 > max)
                return Fate.Lost;
            n2 = Math.Min(n2, max);
        }
        else if (inBand)
        {
            var last = Last;
            if (a1 >= At && a2 <= last)
                return Fate.Lost;
            n1 = a1 > last ? a1 - Count : a1 >= At ? At : a1;
            n2 = single ? n1 : a2 == max ? max : a2 > last ? a2 - Count : a2 >= At ? At - 1 : a2;
        }
        else if (a1 >= At && a2 <= Last && b1 <= BandLast && b2 >= BandFirst && !(b1 == 0 && b2 == (Rows ? Grid.Columns - 1 : Grid.Rows - 1)))
        {
            // Across the band, in lines that are all taken out: the band's part goes where the band takes one side (but
            // whole rows stay whole rows where cells shift up, measured: SUM($5:$7) after A5:A10 is taken out).
            if (BandFirst <= b1 && BandLast < b2)
                m1 = BandLast + 1;
            else if (BandFirst > b1 && BandLast >= b2)
                m2 = BandFirst - 1;
            else
                return Fate.Kept;
        }
        else
            return Fate.Kept;
        if (n1 == a1 && n2 == a2 && m1 == b1 && m2 == b2)
            return Fate.Kept;
        area = Rows ? new RangeRef(n1, m1, n2, m2) : new RangeRef(m1, n1, m2, n2);
        return Fate.Moved;
    }

    public override bool Place(ref Worksheet sheet, ref int row, ref int column)
    {
        if (!ReferenceEquals(sheet, Sheet))
            return true;
        var across = Rows ? column : row;
        if (across < BandFirst || across > BandLast)
            return true;
        ref var along = ref (Rows ? ref row : ref column);
        if (Insert)
        {
            if (along >= At)
                along += Count;
            return along <= Max;
        }
        if (along < At)
            return true;
        if (along <= Last)
            return false;
        along -= Count;
        return true;
    }

    /// <summary>The place of a line after the edit: the same where the band does not reach it, -1 for a line taken out.</summary>
    public int Line(int line)
    {
        if (Insert)
            return line >= At ? line + Count : line;
        return line < At ? line : line <= Last ? -1 : line - Count;
    }
}

/// <summary>
/// Walks a formula's nodes and gives back the formula with the references a subclass changes in their place; nodes
/// nothing changed in are kept as they are, so that an unchanged formula is the same object.
/// </summary>
abstract class NodeRewriter
{
    /// <summary>What becomes of a reference to cells.</summary>
    protected abstract Node Reference(RefNode node);

    /// <summary>What becomes of a reference into a table; the reference itself where it stays.</summary>
    protected virtual Node Table(TableRefNode table) => table;

    /// <summary>What becomes of a defined name a formula uses; the name itself where it stays.</summary>
    protected virtual Node Named(NameNode node) => node;

    /// <summary>What becomes of an error value written into the formula, a lost reference among them; the error itself where it stays.</summary>
    protected virtual Node Error(ErrorNode node) => node;

    /// <summary>What becomes of a function whose arguments are rewritten; the function itself where it stays.</summary>
    protected virtual Node Called(FunctionNode function) => function;

    /// <summary>What stands in place of a part of any kind, with all that is in it; null where its parts are looked at one by one.</summary>
    protected virtual Node? Instead(Node node) => null;

    /// <summary>Told of every part that is written anew because something in it changed, with what was made of it.</summary>
    protected virtual void Changed(Node was, Node now)
    {
    }

    protected Node Visit(Node node)
    {
        if (Instead(node) is { } other)
            return other;
        var now = Parts(node);
        if (!ReferenceEquals(now, node))
            Changed(node, now);
        return now;
    }

    Node Parts(Node node)
    {
        switch (node)
        {
            case RefNode reference:
                return Reference(reference);
            case TableRefNode table:
                return Table(table);
            case NameNode named:
                return Named(named);
            case ErrorNode error:
                return Error(error);
            case BinaryNode binary:
                return Binary(binary);
            case UnaryNode unary:
            {
                var operand = Visit(unary.Operand);
                return ReferenceEquals(operand, unary.Operand) ? unary : new UnaryNode(unary.Op, operand) { Space = unary.Space };
            }
            case PostfixNode postfix:
            {
                var operand = Visit(postfix.Operand);
                return ReferenceEquals(operand, postfix.Operand) ? postfix : new PostfixNode(operand, postfix.Op, postfix.OpSpace) { Space = postfix.Space };
            }
            case ParenNode paren:
            {
                var inner = Visit(paren.Inner);
                return ReferenceEquals(inner, paren.Inner) ? paren : new ParenNode(inner, paren.CloseSpace) { Space = paren.Space };
            }
            case FunctionNode function:
                return Called(Arguments(function.Arguments) is { } passed
                    ? new FunctionNode(function.Name, passed, function.CloseSpace) { Space = function.Space, Gaps = function.Gaps }
                    : function);
            case CallNode call:
            {
                var target = Visit(call.Target);
                var arguments = Arguments(call.Arguments);
                return ReferenceEquals(target, call.Target) && arguments == null
                    ? call
                    : new CallNode(target, arguments ?? call.Arguments, call.CloseSpace) { Space = call.Space, Gaps = call.Gaps };
            }
            default:
                return node;
        }
    }

    Node[]? Arguments(Node[] arguments)
    {
        Node[]? changed = null;
        for (var i = 0; i < arguments.Length; i++)
        {
            var argument = Visit(arguments[i]);
            if (ReferenceEquals(argument, arguments[i]))
                continue;
            changed ??= (Node[])arguments.Clone();
            changed[i] = argument;
        }
        return changed;
    }

    /// <summary>Operators down the left side without calling itself: a sum of a thousand terms is a thousand operators deep.</summary>
    Node Binary(BinaryNode binary)
    {
        var chain = new List<BinaryNode>();
        Node first = binary;
        while (first is BinaryNode link && (chain.Count == 0 || Instead(link) == null))
        {
            chain.Add(link);
            first = link.Left;
        }
        var left = Visit(first);
        var changed = !ReferenceEquals(left, first);
        for (var i = chain.Count - 1; i >= 0; i--)
        {
            var link = chain[i];
            var right = Visit(link.Right);
            if (changed || !ReferenceEquals(right, link.Right))
            {
                left = new BinaryNode(link.Op, left, right, link.OpSpace) { Space = link.Space };
                changed = true;
                if (i > 0)
                    Changed(link, left);
            }
            else
                left = link;
        }
        return left;
    }
}

/// <summary>
/// Rewrites formulas for an edit of cells: each reference that names cells the edit moves names them where they are
/// now, one whose cells are gone becomes #REF! (with its sheet before it where it had one: Data!#REF!), and where the
/// formula's own cell moves, its relative references count from the new place. A reference whose area changes is
/// written as Excel writes it: an area across all columns as rows (1:3), one down all rows as columns (A:C).
/// References into other workbooks and across several sheets stay as they are.
/// </summary>
sealed class ReferenceRewriter(Workbook book, CellEdit edit) : NodeRewriter
{
    Worksheet? holder, newHolder;
    int row, column, newRow, newColumn;
    bool name;

    /// <summary>
    /// The formula of a cell for its place after the edit (on another sheet where a range moves there); null where it
    /// reads there as it reads now, its references counting from the cell.
    /// </summary>
    public ParsedFormula? Cell(ParsedFormula formula, Worksheet sheet, int row, int column, Worksheet newSheet, int newRow, int newColumn)
    {
        (holder, newHolder, this.row, this.column, this.newRow, this.newColumn, name) = (sheet, newSheet, row, column, newRow, newColumn, false);
        var root = Visit(formula.Root);
        return ReferenceEquals(root, formula.Root) ? null : new ParsedFormula(root, formula.Trailing);
    }

    /// <summary>
    /// A defined name's formula after the edit; null where it stays as it is. Excel moves the absolute coordinates of
    /// a name's references alone (measured: Sheet1!$A5:B$9 is Sheet1!$A5:B$10 after a row is put in at the top); a
    /// relative one is kept, as is a reference without a sheet.
    /// </summary>
    public ParsedFormula? Name(ParsedFormula formula)
    {
        (holder, newHolder, row, column, newRow, newColumn, name) = (null, null, 0, 0, 0, 0, true);
        var root = Visit(formula.Root);
        return ReferenceEquals(root, formula.Root) ? null : new ParsedFormula(root, formula.Trailing);
    }

    /// <summary>
    /// A formula whose references name the same cells wherever it is used (a chart's series, a sparkline's data),
    /// written as it reads at the sheet's first cell: every coordinate follows the cells. References without a sheet
    /// name cells of the sheet given, none where it is null.
    /// </summary>
    public ParsedFormula? Fixed(ParsedFormula formula, Worksheet? sheet)
    {
        (holder, newHolder, row, column, newRow, newColumn, name) = (sheet, sheet, 0, 0, 0, 0, false);
        var root = Visit(formula.Root);
        return ReferenceEquals(root, formula.Root) ? null : new ParsedFormula(root, formula.Trailing);
    }

    /// <summary>
    /// What becomes of a reference into a table, written in a formula of a sheet's cell (null for a defined name's):
    /// null where it stays, else what stands in its place (#REF! for a table or a column that is gone).
    /// </summary>
    public Func<TableRefNode, Worksheet?, int, int, Node?>? Tables { get; init; }

    protected override Node Table(TableRefNode table) => Tables?.Invoke(table, holder, row, column) ?? table;

    /// <summary>A coordinate of a reference: where it is at the cell, whether it is absolute, what the formula stores for it.</summary>
    record struct Coordinate(int Value, bool Absolute, int Stored);

    protected override Node Reference(RefNode node)
    {
        var prefix = node.Sheet;
        Worksheet? target;
        if (prefix == null)
            target = name ? null : holder;
        else if (prefix.Book != null || prefix.First == null || prefix.Last != null && !string.Equals(prefix.First, prefix.Last, StringComparison.OrdinalIgnoreCase))
            target = null;
        else
            target = book.Sheet(prefix.First);
        if (name && target != null && edit is LineEdit line)
            return ReferenceEquals(target, line.Sheet) ? NameReference(node, target, line) : node;
        // A name's reference with a relative coordinate names cells only from where the name is used: cells moved
        // elsewhere leave it as it is (measured: Rel, Sheet1!A5, stays once A1:A10 is moved).
        if (name && !Absolute(node))
            return node;

        // The corners at the cell, each with its dollar sign, the smaller first.
        var top = new Coordinate(node.Kind == RefKind.Columns ? 0 : RefNode.At(node.Row1, node.RowAbsolute1, row, Grid.Rows), node.RowAbsolute1, node.Row1);
        var bottom = node.Kind switch
        {
            RefKind.Columns => new Coordinate(Grid.Rows - 1, node.RowAbsolute2, node.Row2),
            RefKind.Cell => top,
            _ => new Coordinate(RefNode.At(node.Row2, node.RowAbsolute2, row, Grid.Rows), node.RowAbsolute2, node.Row2),
        };
        var left = new Coordinate(node.Kind == RefKind.Rows ? 0 : RefNode.At(node.Column1, node.ColumnAbsolute1, column, Grid.Columns), node.ColumnAbsolute1, node.Column1);
        var right = node.Kind switch
        {
            RefKind.Rows => new Coordinate(Grid.Columns - 1, node.ColumnAbsolute2, node.Column2),
            RefKind.Cell => left,
            _ => new Coordinate(RefNode.At(node.Column2, node.ColumnAbsolute2, column, Grid.Columns), node.ColumnAbsolute2, node.Column2),
        };
        if (top.Value > bottom.Value)
            (top, bottom) = (bottom, top);
        if (left.Value > right.Value)
            (left, right) = (right, left);

        var area = new RangeRef(top.Value, left.Value, bottom.Value, right.Value);
        var fate = Fate.Kept;
        var sheet = target;
        if (target != null)
        {
            var named = target;
            // A reference lost is #REF! without the blanks before it (measured: B1 & B2 is B1 &#REF! once B2 is gone).
            fate = edit.Map(ref named, ref area, node.Kind == RefKind.Cell);
            if (fate == Fate.Lost)
                return new ErrorNode(CellError.Reference, prefix == null ? "#REF!" : prefix.Text + "!#REF!");
            sheet = named;
        }
        if (fate == Fate.Kept && row == newRow && column == newColumn && ReferenceEquals(holder, newHolder))
            return node;

        // The sheet before the reference: the one it had, or one for cells that moved to another sheet, or for a formula
        // that moved away from the sheet its reference names.
        var newPrefix = prefix;
        if (sheet != null && !ReferenceEquals(sheet, target))
            newPrefix = prefix == null && ReferenceEquals(sheet, newHolder) ? null : Prefix(sheet);
        else if (prefix == null && target != null && !ReferenceEquals(target, newHolder))
            newPrefix = Prefix(target);

        var kind = node.Kind;
        if (fate == Fate.Moved && kind != RefKind.Cell)
            kind = area.IsWholeRows && left.Absolute == right.Absolute ? RefKind.Rows : area.IsWholeColumns && top.Absolute == bottom.Absolute ? RefKind.Columns : RefKind.Area;
        var made = new RefNode { Space = node.Space, Sheet = newPrefix, Kind = kind };
        (made.Row1, made.RowAbsolute1) = Value(top, area.Row, newRow);
        (made.Row2, made.RowAbsolute2) = Value(bottom, area.LastRow, newRow);
        (made.Column1, made.ColumnAbsolute1) = Value(left, area.Column, newColumn);
        (made.Column2, made.ColumnAbsolute2) = Value(right, area.LastColumn, newColumn);
        switch (kind)
        {
            case RefKind.Columns:
                (made.Row1, made.Row2, made.RowAbsolute1, made.RowAbsolute2) = (0, Grid.Rows - 1, true, true);
                break;
            case RefKind.Rows:
                (made.Column1, made.Column2, made.ColumnAbsolute1, made.ColumnAbsolute2) = (0, Grid.Columns - 1, true, true);
                break;
        }
        if (kind == node.Kind && ReferenceEquals(newPrefix, prefix)
            && (made.Row1, made.Row2, made.Column1, made.Column2) == (node.Row1, node.Row2, node.Column1, node.Column2)
            && (made.RowAbsolute1, made.RowAbsolute2, made.ColumnAbsolute1, made.ColumnAbsolute2) == (node.RowAbsolute1, node.RowAbsolute2, node.ColumnAbsolute1, node.ColumnAbsolute2))
            return node;
        return made;

        // An absolute coordinate is the line itself; a relative one its distance from the cell, and in a name what it was.
        (int Stored, bool Absolute) Value(Coordinate old, int value, int origin) =>
            old.Absolute ? (value, true) : name ? (old.Stored, false) : (value - origin, false);
    }

    /// <summary>
    /// A defined name's reference to cells of the sheet whose lines move. A relative coordinate is no line of its own
    /// in a name, which counts from the cell that uses it: Excel leaves it as it is and moves the absolute ones alone
    /// (measured: Sheet1!$A5:B$9 is Sheet1!$A5:B$10 after a row is put in at the top, Sheet1!A5 stays whatever is
    /// taken out). An absolute coordinate whose line is taken out with a relative one beside it makes the reference
    /// #REF! (Sheet1!$A5:B$9 when column A goes); two absolute ones are an area's edges and move as those do. Cells
    /// shifted in a band move a reference only where its coordinates across the band are absolute and lie in it.
    /// </summary>
    Node NameReference(RefNode node, Worksheet target, LineEdit line)
    {
        var rows = line.Rows;
        var acrossMax = rows ? Grid.Columns - 1 : Grid.Rows - 1;
        // The coordinates along the lines that move (p) and across them (q), each with its dollar sign.
        var (p1, pa1, p2, pa2) = rows
            ? node.Kind == RefKind.Columns ? (0, true, Grid.Rows - 1, true) : (node.Row1, node.RowAbsolute1, node.Row2, node.RowAbsolute2)
            : node.Kind == RefKind.Rows ? (0, true, Grid.Columns - 1, true) : (node.Column1, node.ColumnAbsolute1, node.Column2, node.ColumnAbsolute2);
        var (q1, qa1, q2, qa2) = rows
            ? node.Kind == RefKind.Rows ? (0, true, Grid.Columns - 1, true) : (node.Column1, node.ColumnAbsolute1, node.Column2, node.ColumnAbsolute2)
            : node.Kind == RefKind.Columns ? (0, true, Grid.Rows - 1, true) : (node.Row1, node.RowAbsolute1, node.Row2, node.RowAbsolute2);
        var (lo, hi) = (Math.Min(q1, q2), Math.Max(q1, q2));
        if (!line.Whole)
        {
            if (!qa1 || !qa2 || lo == 0 && hi == acrossMax)
                return node;
            if ((lo < line.BandFirst || hi > line.BandLast) && (line.Insert || !pa1 || !pa2))
                return node;
        }
        if (!pa1 && !pa2)
            return node;
        int n1 = p1, n2 = p2;
        var fate = Fate.Kept;
        if (pa1 && pa2)
        {
            var (a1, a2) = (Math.Min(p1, p2), Math.Max(p1, p2));
            var area = rows ? new RangeRef(a1, line.Whole ? 0 : lo, a2, line.Whole ? 0 : hi) : new RangeRef(line.Whole ? 0 : lo, a1, line.Whole ? 0 : hi, a2);
            var named = target;
            fate = line.Map(ref named, ref area, node.Kind == RefKind.Cell);
            if (fate == Fate.Kept)
                return node;
            if (fate == Fate.Moved)
            {
                // Across the band the area may have lost the band's part (Map's trim): the across coordinates change then.
                var (m1, m2) = rows ? (area.Row, area.LastRow) : (area.Column, area.LastColumn);
                (n1, n2) = p1 <= p2 ? (m1, m2) : (m2, m1);
                var (k1, k2) = rows ? (area.Column, area.LastColumn) : (area.Row, area.LastRow);
                if (!line.Whole && (k1, k2) != (lo, hi))
                    (q1, q2) = q1 <= q2 ? (k1, k2) : (k2, k1);
            }
        }
        else
        {
            // One absolute coordinate beside a relative one: it moves as a cell does.
            ref var moving = ref pa1 ? ref n1 : ref n2;
            var at = line.Line(moving);
            if (at < 0 || at > line.Max)
                fate = Fate.Lost;
            else if (at != moving)
            {
                moving = at;
                fate = Fate.Moved;
            }
        }
        if (fate == Fate.Lost)
            return new ErrorNode(CellError.Reference, node.Sheet!.Text + "!#REF!");
        if (fate == Fate.Kept)
            return node;
        var made = new RefNode
        {
            Space = node.Space, Sheet = node.Sheet, Kind = node.Kind,
            Row1 = node.Row1, Row2 = node.Row2, Column1 = node.Column1, Column2 = node.Column2,
            RowAbsolute1 = node.RowAbsolute1, RowAbsolute2 = node.RowAbsolute2, ColumnAbsolute1 = node.ColumnAbsolute1, ColumnAbsolute2 = node.ColumnAbsolute2,
        };
        if (rows)
            (made.Row1, made.Row2, made.Column1, made.Column2) = (n1, n2, node.Kind == RefKind.Rows ? node.Column1 : q1, node.Kind == RefKind.Rows ? node.Column2 : q2);
        else
            (made.Column1, made.Column2, made.Row1, made.Row2) = (n1, n2, node.Kind == RefKind.Columns ? node.Row1 : q1, node.Kind == RefKind.Columns ? node.Row2 : q2);
        // An area of absolute coordinates alone is written as Excel writes it: across all columns as rows, down all rows as columns.
        if (made.Kind != RefKind.Cell && made.RowAbsolute1 && made.RowAbsolute2 && made.ColumnAbsolute1 && made.ColumnAbsolute2)
        {
            var whole = new RangeRef(Math.Min(made.Row1, made.Row2), Math.Min(made.Column1, made.Column2), Math.Max(made.Row1, made.Row2), Math.Max(made.Column1, made.Column2));
            if (made.Kind is RefKind.Rows or RefKind.Columns)
                whole = made.Kind == RefKind.Rows ? whole with { Column = 0, LastColumn = Grid.Columns - 1 } : whole with { Row = 0, LastRow = Grid.Rows - 1 };
            made.Kind = whole.IsWholeRows ? RefKind.Rows : whole.IsWholeColumns ? RefKind.Columns : RefKind.Area;
            switch (made.Kind)
            {
                case RefKind.Columns:
                    (made.Row1, made.Row2) = (0, Grid.Rows - 1);
                    break;
                case RefKind.Rows:
                    (made.Column1, made.Column2) = (0, Grid.Columns - 1);
                    break;
            }
        }
        return made;
    }

    /// <summary>A sheet's name before the exclamation mark of a reference, between apostrophes where it needs them.</summary>
    internal static SheetPrefix Prefix(Worksheet sheet) => new(Culture.EnUS.SheetName(sheet.Name), null, sheet.Name, null);

    /// <summary>Whether all coordinates of a reference are absolute.</summary>
    static bool Absolute(RefNode node) => node.Kind switch
    {
        RefKind.Cell => node.RowAbsolute1 && node.ColumnAbsolute1,
        RefKind.Columns => node.ColumnAbsolute1 && node.ColumnAbsolute2,
        RefKind.Rows => node.RowAbsolute1 && node.RowAbsolute2,
        _ => node.RowAbsolute1 && node.RowAbsolute2 && node.ColumnAbsolute1 && node.ColumnAbsolute2,
    };
}
