using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// References: what a formula's references name for the cell being calculated, how ranges are joined and cut to one
// cell, and how the cells of a range are gone through.
sealed partial class Evaluator
{
    /// <summary>The cells a reference in the formula names.</summary>
    Value Refer(RefNode node)
    {
        var range = node.Resolve(Row, Column);
        if (node.Sheet is not { } prefix)
            return Value.Of(new Reference(Sheet, range));
        if (prefix.Book != null)
            return Calc.External(this, prefix, range);
        if (prefix.IsActive)
            return Sheet.Kind != SheetKind.Macro ? Value.Of(new Reference(Sheet, range)) : Book.ActiveSheet is { HasCells: true } front ? Value.Of(new Reference(front, range)) : Value.BadReference;
        if (Calc.Sheets(prefix, out var first, out var last))
            return Value.Of(new Reference(first, range, last));
        // Two sheets of which the workbook has not both are, without quotes, a name and a cell to Excel (measured:
        // =SUM(Data:Foo!A1) is #NAME?, ='Foo:Bar'!A1 is #REF!).
        return prefix.Last != null && !prefix.Text.StartsWith('\'') && (Book.Sheet(prefix.First!) == null || Book.Sheet(prefix.Last) == null) ? Value.BadName : Value.BadReference;
    }

    /// <summary>The reference operators: the colon (the rectangle around both), the comma (all cells of both), the blank (the cells both have).</summary>
    static Value Join(BinaryOp op, in Value left, in Value right)
    {
        if (left.IsError)
            return left;
        if (right.IsError)
            return right;
        if (!left.IsReference || !right.IsReference)
            return Value.BadValue;
        var (a, b) = (left.Reference, right.Reference);
        switch (op)
        {
            case BinaryOp.Range:
                {
                    // The rectangle around all the rectangles of both: (A1,C3):(A2,B1) is A1:C3.
                    var around = a.Range;
                    for (var side = 0; side < 2; side++)
                    {
                        for (var area = side == 0 ? a : b; area != null; area = area.Next)
                        {
                            if (area.LastSheet != null || !ReferenceEquals(area.Sheet, a.Sheet))
                                return Value.BadValue;
                            around = around.Union(area.Range);
                        }
                    }
                    return Value.Of(new Reference(a.Sheet, around));
                }
            case BinaryOp.Union:
                {
                    // The rectangles of both in their order; all on one sheet.
                    var areas = new List<Reference>();
                    for (var area = a; area != null; area = area.Next)
                        areas.Add(area);
                    for (var area = b; area != null; area = area.Next)
                        areas.Add(area);
                    Reference? joined = null;
                    for (var i = areas.Count - 1; i >= 0; i--)
                    {
                        if (areas[i].LastSheet != null || !ReferenceEquals(areas[i].Sheet, a.Sheet))
                            return Value.BadValue;
                        joined = new Reference(a.Sheet, areas[i].Range, null, joined);
                    }
                    return Value.Of(joined!);
                }
            default:
                {
                    if (a.IsSimple && b.IsSimple)
                    {
                        if (!ReferenceEquals(a.Sheet, b.Sheet))
                            return Value.BadValue;
                        return a.Range.Intersect(b.Range) is { } common ? Value.Of(new Reference(a.Sheet, common)) : Value.NoIntersection;
                    }
                    // Each rectangle of the one with each of the other: what the two have in common, as many rectangles
                    // as there are pairs that meet ((A1:B2,B2:C3) B2 is B2 twice).
                    var shared = new List<RangeRef>();
                    for (var one = a; one != null; one = one.Next)
                    {
                        for (var other = b; other != null; other = other.Next)
                        {
                            if (one.LastSheet != null || other.LastSheet != null || !ReferenceEquals(one.Sheet, other.Sheet))
                                return Value.BadValue;
                            if (one.Range.Intersect(other.Range) is { } common)
                                shared.Add(common);
                        }
                    }
                    if (shared.Count == 0)
                        return Value.NoIntersection;
                    Reference? joined = null;
                    for (var i = shared.Count - 1; i >= 0; i--)
                        joined = new Reference(a.Sheet, shared[i], null, joined);
                    return Value.Of(joined!);
                }
        }
    }

    /// <summary>The hash after a cell: all the cells the dynamic array formula in that cell fills.</summary>
    /// <summary>The cells a dynamic formula fills, named by its own cell: A1# as users write it, ANCHORARRAY(A1) as files do.</summary>
    public Value Spilled(Node anchor, State state)
    {
        var target = Operand(anchor, 'F', state);
        if (target.IsError)
            return target;
        if (!target.IsReference || !target.Reference.IsSingleCell)
            return Value.BadReference;
        var cell = target.Reference;
        var (sheet, row, column) = (cell.Sheet, cell.Range.Row, cell.Range.Column);
        // The formula there is calculated first: how far it reaches is part of its result.
        Calc.Read(sheet, row, column);
        // The cells of an array formula, of today's kind or the older, named by its first cell; a formula for one cell
        // fills that cell. A cell without a formula of its own, one a formula spills into too, is no such cell.
        if (sheet.Arrays.TryGetValue(Grid.Key(row, column), out var array))
            return Value.Of(new Reference(sheet, array.Range));
        return sheet.HasFormula(row, column) && sheet.ArrayRange(row, column) == null ? target : Value.BadReference;
    }

    Value Table(TableRefNode node)
    {
        if (node.Bound is not StructuredReference structured)
        {
            if (ReferenceEquals(node.Bound, NoFunction))
                return Value.BadReference;
            if (StructuredReference.Parse(node.Table, node.Specifier) is not { } read)
            {
                node.Bound = NoFunction;
                return Value.BadReference;
            }
            node.Bound = structured = read;
        }
        return structured.Resolve(this);
    }

    /// <summary>
    /// A range cut to one cell where a formula of the older kind asks for one value (implicit intersection): of a
    /// single column the cell in the formula's row, of a single row the cell in the formula's column, of a block the
    /// cell in both; #VALUE! where the formula's row or column does not cross the range.
    /// </summary>
    public Value Intersect(Reference reference) =>
        Crosses(reference, out var row, out var column, out var failure) ? Calc.Read(reference.Sheet, row, column) : failure;

    /// <summary>The cell itself that <see cref="Intersect"/> reads, a reference to it.</summary>
    public Value Crossing(Reference reference) =>
        !Crosses(reference, out var row, out var column, out var failure) ? failure
        : Value.Of(reference.IsSingleCell ? reference : new Reference(reference.Sheet, new RangeRef(row, column, row, column)));

    bool Crosses(Reference reference, out int row, out int column, out Value failure)
    {
        (row, column, failure) = (0, 0, default);
        if (!reference.IsSimple)
        {
            failure = reference.Next != null ? Value.BadValue : Value.BadReference;
            return false;
        }
        var range = reference.Range;
        if (range.IsSingleCell)
            (row, column) = (range.Row, range.Column);
        else
        {
            (row, column) = (range.Row == range.LastRow ? range.Row : Row, range.Column == range.LastColumn ? range.Column : Column);
            if (!range.Contains(row, column))
            {
                failure = Value.BadValue;
                return false;
            }
        }
        return true;
    }

    /// <summary>In an array formula: the cell of a range at the place the cell being calculated has in the formula's own range; a single row or column serves every place.</summary>
    Value AtPlace(Reference reference)
    {
        var cell = CellAtPlace(reference);
        return cell.IsReference ? One(cell) : cell;
    }

    /// <summary>The cell itself that <see cref="AtPlace"/> reads, a reference to it.</summary>
    Value CellAtPlace(Reference reference)
    {
        if (!reference.IsSimple)
            return reference.Next != null ? Value.BadValue : Value.BadReference;
        var range = reference.Range;
        if (range.IsSingleCell)
            return Value.Of(reference);
        Placed = true;
        var row = range.Row + (range.Rows == 1 ? 0 : PlaceRow);
        var column = range.Column + (range.Columns == 1 ? 0 : PlaceColumn);
        return range.Contains(row, column) ? Value.Of(new Reference(reference.Sheet, new RangeRef(row, column, row, column))) : Value.NA;
    }

    /// <summary>
    /// The values of a range as an array. Of whole columns and rows only the part the sheet has cells in is held item
    /// by item: the rest is empty cells.
    /// </summary>
    public Value ToArray(Reference reference)
    {
        // Several rectangles are no array of values; neither are the cells of several sheets, which Excel calls a wrong reference.
        if (!reference.IsSimple)
            return reference.Next != null ? Value.BadValue : Value.BadReference;
        var (sheet, range) = (reference.Sheet, reference.Range);
        sheet.Load();
        var cells = sheet.Cells;
        // How far the sheet's cells reach into the range.
        var heldRows = Math.Clamp(cells.RowCount - range.Row, 0, range.Rows);
        var heldColumns = 0;
        for (var r = range.Row; r < range.Row + heldRows; r++)
        {
            if (cells.Row(r) is not { Count: > 0 } row)
                continue;
            var last = row.Find(range.LastColumn);
            last = last < 0 ? ~last - 1 : last;
            if (last >= 0 && row.Cells[last].Column >= range.Column)
                heldColumns = Math.Max(heldColumns, row.Cells[last].Column - range.Column + 1);
        }
        if ((long)heldRows * heldColumns > ArrayValue.Largest)
            return Value.BadNumber;
        var array = new ArrayValue(range.Rows, range.Columns, heldRows, heldColumns, default);
        for (var r = range.Row; r < range.Row + array.HeldRows; r++)
        {
            if (cells.Row(r) is not { Count: > 0 } row)
                continue;
            var i = row.Find(range.Column);
            if (i < 0)
                i = ~i;
            while (i < row.Count)
            {
                int column = row.Cells[i].Column;
                if (column > range.LastColumn)
                    break;
                if ((row.Cells[i].Flags & (CellFlags.Dirty | CellFlags.Busy)) != 0)
                {
                    // The calculation may add cells: the row is looked up again after it.
                    Calc.Demand(sheet, r, column);
                    row = cells.Row(r);
                    if (row == null)
                        break;
                    i = row.Find(column);
                    if (i < 0)
                    {
                        i = ~i;
                        continue;
                    }
                }
                if (column - range.Column < array.HeldColumns)
                    array[r - range.Row, column - range.Column] = Calc.Seen(in row.Cells[i]);
                i++;
            }
        }
        return Value.Of(array);
    }

    /// <summary>What is done with each cell of a range that holds a value; false ends the walk.</summary>
    public delegate bool Visitor<T>(ref T state, in Value value);

    /// <summary>
    /// Goes through the cells of a reference that hold a value: rectangle by rectangle, sheet by sheet, row by row.
    /// Cells still to be calculated are calculated first. False where the visitor ended the walk.
    /// </summary>
    public bool Scan<T>(Reference reference, ref T state, Visitor<T> visit)
    {
        for (var area = reference; area != null; area = area.Next)
        {
            if (area.LastSheet == null)
            {
                if (!Scan(area.Sheet, area.Range, ref state, visit))
                    return false;
                continue;
            }
            var sheets = area.Sheet.Workbook.Sheets;
            var (first, last) = (area.Sheet.Index, area.LastSheet.Index);
            for (var s = Math.Min(first, last); s <= Math.Max(first, last); s++)
            {
                if (sheets[s].HasCells && !Scan(sheets[s], area.Range, ref state, visit))
                    return false;
            }
        }
        return true;
    }

    bool Scan<T>(Worksheet sheet, RangeRef range, ref T state, Visitor<T> visit)
    {
        sheet.Load();
        var cells = sheet.Cells;
        for (var r = range.Row; r <= Math.Min(range.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Row(r) is not { Count: > 0 } row)
                continue;
            var i = 0;
            if (range.Column > 0)
            {
                i = row.Find(range.Column);
                if (i < 0)
                    i = ~i;
            }
            while (i < row.Count)
            {
                int column = row.Cells[i].Column;
                if (column > range.LastColumn)
                    break;
                if ((row.Cells[i].Flags & (CellFlags.Dirty | CellFlags.Busy)) != 0)
                {
                    Calc.Demand(sheet, r, column);
                    row = cells.Row(r);
                    if (row == null)
                        break;
                    i = row.Find(column);
                    if (i < 0)
                    {
                        i = ~i;
                        continue;
                    }
                }
                if (row.Cells[i].Kind != ValueKind.Empty)
                {
                    var value = Calc.Seen(in row.Cells[i]);
                    if (!visit(ref state, cellsCount ? Counted(value) : value))
                        return false;
                }
                i++;
            }
        }
        return true;
    }

    /// <summary>The number of cells a reference names, on all its sheets and in all its rectangles.</summary>
    public long CountCells(Reference reference)
    {
        long count = 0;
        for (var area = reference; area != null; area = area.Next)
            count += area.Range.Count * (area.LastSheet == null ? 1 : Math.Abs(area.LastSheet.Index - area.Sheet.Index) + 1);
        return count;
    }

    /// <summary>What a function of numbers does with each number it is given.</summary>
    public delegate void Taker<T>(ref T state, double number);

    /// <summary>How the numbers among a function's arguments are counted.</summary>
    [Flags]
    public enum Counting
    {
        /// <summary>As SUM counts them.</summary>
        Plain = 0,

        /// <summary>Texts and logical values in ranges and arrays count too, as 0 and as 1 and 0 (the functions whose names end in A).</summary>
        All = 1,

        /// <summary>An argument left empty between two commas is passed over and not counted as zero (PRODUCT).</summary>
        SkipMissing = 2,

        /// <summary>Error values are passed over.</summary>
        SkipErrors = 4,

        /// <summary>The numbers are gathered to be put in order (MEDIAN, LARGE): among the items of an array there is no place for a range.</summary>
        Listed = 8,

        /// <summary>Of the texts and logical values <see cref="All"/> counts those in arrays do not count.</summary>
        NotItems = 16,

        /// <summary>Of the logical values <see cref="All"/> counts those in arrays do not count, the texts there do (AVERAGEA).</summary>
        NotLogicalItems = 32,
    }

    struct Walk<T>
    {
        public T State;
        public Taker<T> Take;
        public Counting How;
        public Value Failure;
    }

    /// <summary>
    /// Goes through the numbers a function of numbers is given (SUM, AVERAGE, STDEV), the way Excel counts them: a
    /// number, a logical value or a text written as an argument counts (the text must read as a number), and so does
    /// an empty value, as zero (measured: what VLOOKUP finds in an empty cell, +Z99, IFERROR(Z99,1)); in a range or an
    /// array only numbers count, texts, logical values and empty cells are passed over. An error value anywhere ends
    /// the walk: false, with the error.
    /// </summary>
    public bool EachNumber<T>(ReadOnlySpan<Value> arguments, ref T state, Taker<T> take, Counting how, out Value failure)
    {
        var walk = new Walk<T> { State = state, Take = take, How = how };
        var whole = true;
        foreach (ref readonly var argument in arguments)
        {
            if (Walked(argument, ref walk, direct: true))
                continue;
            whole = false;
            break;
        }
        state = walk.State;
        failure = walk.Failure;
        return whole;
    }

    /// <summary>The numbers a function of numbers is given, as a list (see <see cref="EachNumber"/>).</summary>
    public bool Numbers(ReadOnlySpan<Value> arguments, List<double> into, bool all, out Value failure) =>
        EachNumber(arguments, ref into, static (ref List<double> list, double number) => list.Add(number), (all ? Counting.All : Counting.Plain) | Counting.Listed, out failure);

    bool Walked<T>(in Value value, ref Walk<T> walk, bool direct)
    {
        switch (value.Kind)
        {
            case Kind.Number:
                walk.Take(ref walk.State, value.Number);
                return true;
            case Kind.Logical:
                if (direct || itemsCount || (walk.How & (Counting.All | Counting.NotItems | Counting.NotLogicalItems)) == Counting.All)
                    walk.Take(ref walk.State, value.Number);
                return true;
            case Kind.Text:
                if (direct)
                {
                    var number = 0.0;
                    if (!Lotus && !Calc.TryNumber(value.Text, out number))
                    {
                        walk.Failure = Value.BadValue;
                        return false;
                    }
                    walk.Take(ref walk.State, number);
                }
                else if (itemsCount || (walk.How & (Counting.All | Counting.NotItems)) == Counting.All)
                    walk.Take(ref walk.State, 0);
                return true;
            case Kind.Missing:
                // An argument left empty between two commas counts as zero.
                if ((walk.How & Counting.SkipMissing) == 0)
                    walk.Take(ref walk.State, 0);
                return true;
            case Kind.Empty when direct:
                walk.Take(ref walk.State, 0);
                return true;
            case Kind.Error:
                if ((walk.How & Counting.SkipErrors) != 0)
                    return true;
                walk.Failure = value;
                return false;
            case Kind.Reference:
                return Scan(value.Reference, ref walk, static (ref Walk<T> w, in Value cell) =>
                {
                    switch (cell.Kind)
                    {
                        case Kind.Number:
                            w.Take(ref w.State, cell.Number);
                            return true;
                        case Kind.Error:
                            if ((w.How & Counting.SkipErrors) != 0)
                                return true;
                            w.Failure = cell;
                            return false;
                        case Kind.Logical when (w.How & Counting.All) != 0:
                            w.Take(ref w.State, cell.Number);
                            return true;
                        case Kind.Text when (w.How & Counting.All) != 0:
                            w.Take(ref w.State, 0);
                            return true;
                        default:
                            return true;
                    }
                });
            case Kind.Array:
                {
                    var array = value.Array;
                    foreach (ref readonly var item in array.Held)
                    {
                        if (!Walked(item.IsReference ? Among(item.Reference, ref walk) : item, ref walk, direct: false))
                            return false;
                    }
                    // What the array does not hold item by item is one value many times.
                    if (!array.IsDense && array.Rest.Kind is not (Kind.Empty or Kind.Reference))
                    {
                        var times = array.Count - (long)array.HeldRows * array.HeldColumns;
                        if (times > ArrayValue.Largest && array.Rest.Kind != Kind.Text)
                        {
                            walk.Failure = Value.BadNumber;
                            return false;
                        }
                        for (long i = 0; i < Math.Min(times, ArrayValue.Largest); i++)
                        {
                            if (!Walked(array.Rest, ref walk, direct: false))
                                return false;
                        }
                    }
                    return true;
                }
            case Kind.Lambda:
                walk.Failure = Value.BadValue;
                return false;
            default:
                return true;
        }
    }

    /// <summary>
    /// A range among the items of an array (what OFFSET gives for several rows at once) as SUM, AVERAGE, MAX and
    /// their like take it: the value of its first cell (measured: SUM(OFFSET(A1,{0;1},0,2,1)) is A1+A2); in a formula
    /// of the older kind the cell in the formula's row or column, and #VALUE! where there is none; in an array formula
    /// the cell at the place the cell being calculated has in the formula's range. The functions that put their
    /// numbers in order take none.
    /// </summary>
    Value Among<T>(Reference reference, ref Walk<T> walk)
    {
        if ((walk.How & Counting.Listed) != 0)
            return Value.BadValue;
        return Mode switch
        {
            FormulaKind.Plain => Intersect(reference),
            FormulaKind.Array => AtPlace(reference),
            _ => Calc.Read(reference.Sheet, reference.Range.Row, reference.Range.Column),
        };
    }

    /// <summary>
    /// A reference or an array as an array of values, for functions that work on rows and columns; a single value is
    /// an array of one. False with the error where there is none (several rectangles, too many cells, an error value
    /// given in place of the array).
    /// </summary>
    public bool ToArray(in Value value, out ArrayValue array, out Value failure)
    {
        failure = default;
        switch (value.Kind)
        {
            case Kind.Array:
                array = value.Array;
                return true;
            case Kind.Reference:
                var made = ToArray(value.Reference);
                if (made.IsArray)
                {
                    array = made.Array;
                    return true;
                }
                (array, failure) = (null!, made);
                return false;
            case Kind.Error:
                (array, failure) = (null!, value);
                return false;
            case Kind.Lambda:
                (array, failure) = (null!, Value.BadValue);
                return false;
            default:
                array = new ArrayValue(1, 1);
                array[0, 0] = value.IsMissing ? Value.Empty : value;
                return true;
        }
    }

    /// <summary>
    /// The same for the functions that hold the items of arrays against one another (SUMPRODUCT, CORREL, F.TEST): an
    /// argument left empty, an empty value and a single empty cell are no array to them but #VALUE! (measured:
    /// SUMPRODUCT(Z99,5), SUMPRODUCT(5,), CORREL(Z99,Z98)), where several empty cells are one without numbers.
    /// </summary>
    public bool ToItems(in Value value, out ArrayValue array, out Value failure)
    {
        if (!IsNoItem(value))
            return ToArray(value, out array, out failure);
        (array, failure) = (null!, Value.BadValue);
        return false;
    }

    /// <summary>Whether a value is nothing at all: an argument left empty, an empty value or a single empty cell.</summary>
    public bool IsNoItem(in Value value) => value.Kind switch
    {
        Kind.Missing or Kind.Empty => true,
        Kind.Reference when value.Reference.IsSingleCell => Calc.Read(value.Reference.Sheet, value.Reference.Range.Row, value.Reference.Range.Column).Kind == Kind.Empty,
        _ => false,
    };

    /// <summary>The number of rows and columns of what a function was given: of a range, an array, or one for a single value.</summary>
    public static (int Rows, int Columns) Shape(in Value value) => value.Kind switch
    {
        Kind.Array => (value.Array.Rows, value.Array.Columns),
        Kind.Reference => (value.Reference.Range.Rows, value.Reference.Range.Columns),
        _ => (1, 1),
    };
}
