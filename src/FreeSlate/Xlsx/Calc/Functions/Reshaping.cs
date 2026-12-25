namespace FreeSlate.Xlsx.Calc;

// TAKE, DROP, CHOOSEROWS, CHOOSECOLS, EXPAND, HSTACK, VSTACK, TOCOL, TOROW, WRAPROWS, WRAPCOLS and TRIMRANGE: the
// functions that cut arrays apart, put them together and lay their items out anew. Empty cells stay empty in what
// they give (measured: ISBLANK is TRUE for them, &"" gives "").
static partial class Functions
{
    static void RegisterReshaping()
    {
        // Given several counts at once, each result stays the cells it is (measured: ROW(TAKE(A1:B3,{1;2})) is 1 and 1,
        // and TAKE(A1:C4,{1;2}) shows #VALUE! for both, as OFFSET with several rows does).
        Set("TAKE", static (ref Args a) => Cut(ref a, take: true), FunctionFlags.KeepsReferences);
        Set("DROP", static (ref Args a) => Cut(ref a, take: false), FunctionFlags.KeepsReferences);
        Set("CHOOSEROWS", static (ref Args a) => Choose(ref a, rows: true));
        Set("CHOOSECOLS", static (ref Args a) => Choose(ref a, rows: false));
        // EXPAND, WRAPROWS and WRAPCOLS pad with an error only where something is padded (measured: EXPAND(A1:B2,2,2,1/0)
        // is A1:B2 as it is).
        Set("EXPAND", Expand, FunctionFlags.TakesErrors | FunctionFlags.TakesNothing);
        Set("HSTACK", static (ref Args a) => Stack(ref a, across: true));
        Set("VSTACK", static (ref Args a) => Stack(ref a, across: false));
        Set("TOCOL", static (ref Args a) => Flatten(ref a, column: true));
        Set("TOROW", static (ref Args a) => Flatten(ref a, column: false));
        Set("WRAPROWS", static (ref Args a) => Wrap(ref a, rows: true), FunctionFlags.TakesErrors);
        Set("WRAPCOLS", static (ref Args a) => Wrap(ref a, rows: false), FunctionFlags.TakesErrors);
        Set("TRIMRANGE", TrimRange, FunctionFlags.KeepsReferences);
    }

    /// <summary>
    /// The array a function of this family works on, as a block: a range, an array or a single value. A function in its
    /// place is an item as it is, shown as #CALC! (measured: EXPAND(LAMBDA(x,x),2) is #CALC! and #N/A, and
    /// INDEX(HSTACK(SUM,AVERAGE),1,2)({1,2,3}) is 2); an error is that error and an argument left empty #VALUE!. Several
    /// rectangles are #VALUE!; the cells of several sheets are <paramref name="sheets"/> (#VALUE! to TAKE, #REF! to
    /// EXPAND, measured).
    /// </summary>
    static bool Source(Evaluator e, in Value value, in Value sheets, out Block block, out Value failure)
    {
        if (value.IsReference && !value.Reference.IsSimple)
        {
            (block, failure) = (default, value.Reference.LastSheet != null ? sheets : Value.BadValue);
            return false;
        }
        if (value.IsMissing)
        {
            (block, failure) = (default, Value.BadValue);
            return false;
        }
        return Block.From(e, value.IsLambda ? OneItem(value) : value, out block, out failure);
    }

    /// <summary>
    /// An error given for the array a function works on, noted at its place: it comes before an error in a later
    /// argument, which the evaluator finds before the function is called (measured: TAKE(NA(),1/0) is #N/A).
    /// </summary>
    static Value Noted(ref Args a, int index)
    {
        a.Number(index);
        return a.Failure;
    }

    /// <summary>One value as an array of one item.</summary>
    static Value OneItem(in Value item)
    {
        var array = new ArrayValue(1, 1);
        array[0, 0] = item;
        return Value.Of(array);
    }

    /// <summary>Whether a value is an array some of whose items are references (OFFSET given several rows): what is made of its items holds them too.</summary>
    static bool HoldsReferences(in Value value) => value.IsArray && value.Array.HasReferences;

    /// <summary>
    /// The rectangles of an argument of VSTACK, HSTACK, TOCOL or TOROW, added one after another: the areas of a union,
    /// the sheets of a 3-D range in their order (measured: VSTACK(Two:Three!A1:B2) is Two's rows above Three's), or the
    /// one block of anything else (see <see cref="Source"/>).
    /// </summary>
    static bool Pieces(Evaluator e, in Value value, List<Block> pieces, out Value failure)
    {
        failure = default;
        if (value.IsReference && !value.Reference.IsSimple)
        {
            for (var area = value.Reference; area != null; area = area.Next)
            {
                var sheets = area.Sheet.Workbook.Sheets;
                var (first, last) = area.LastSheet == null ? (-1, -1)
                    : (Math.Min(area.Sheet.Index, area.LastSheet.Index), Math.Max(area.Sheet.Index, area.LastSheet.Index));
                for (var s = first; s <= last; s++)
                {
                    var sheet = s < 0 ? area.Sheet : sheets[s];
                    Block.From(e, Value.Of(new Reference(sheet, area.Range)), out var piece, out _);
                    pieces.Add(piece);
                }
            }
            return true;
        }
        if (!Source(e, value, Value.BadValue, out var block, out failure))
            return false;
        pieces.Add(block);
        return true;
    }

    /// <summary>A rectangle out of a block: the cells where the block is a range, else an array of its items.</summary>
    static Value Part(in Block block, int row, int column, int lastRow, int lastColumn, bool references)
    {
        if (block.Cells(row, column, lastRow, lastColumn) is { } cells)
            return Value.Of(cells);
        var part = new ArrayValue(lastRow - row + 1, lastColumn - column + 1);
        for (var r = row; r <= lastRow; r++)
        {
            for (var c = column; c <= lastColumn; c++)
                part[r - row, c - column] = block[r, c];
        }
        part.HasReferences = references;
        return Value.Of(part);
    }

    /// <summary>
    /// TAKE and DROP(array, rows, columns): the first rows and columns of an array, or the last ones for a count below
    /// zero, or all but those; a count left out takes or drops nothing. What lies behind the decimal point is cut off
    /// (measured: -1.9 rows are the last one, 2.9999999 rows two). A range gives the cells it keeps; nothing kept is
    /// #CALC!.
    /// </summary>
    static Value Cut(ref Args a, bool take)
    {
        var source = Ranges(a.E, a[0]);
        if (source.IsError)
            return Noted(ref a, 0);
        if (!Source(a.E, source, Value.BadValue, out var block, out var failure))
            return failure;
        // A function for a count is no value here (measured: TAKE(A1:C4,LAMBDA(x,x)) is #VALUE!).
        if (a.Count > 1 && a[1].IsLambda || a.Count > 2 && a[2].IsLambda)
            return Value.BadValue;
        var rows = a.Has(1) ? Math.Truncate(a.Number(1)) : double.NaN;
        var columns = a.Has(2) ? Math.Truncate(a.Number(2)) : double.NaN;
        if (a.Failed)
            return a.Failure;
        if (!Kept(rows, block.Rows, take, out var row, out var lastRow) || !Kept(columns, block.Columns, take, out var column, out var lastColumn))
            return Value.BadCalculation;
        return Part(block, row, column, lastRow, lastColumn, HoldsReferences(source));
    }

    /// <summary>The first and last of a block's rows (columns) TAKE or DROP keeps for a count (NaN where it was left out); false where none is left.</summary>
    static bool Kept(double count, int length, bool take, out int first, out int last)
    {
        (first, last) = (0, length - 1);
        if (double.IsNaN(count))
            return true;
        if (take)
        {
            if (count == 0)
                return false;
            if (count > 0)
                last = (int)Math.Min(count, length) - 1;
            else
                first = length - (int)Math.Min(-count, length);
            return true;
        }
        if (Math.Abs(count) >= length)
            return false;
        if (count > 0)
            first = (int)count;
        else
            last = length - 1 + (int)count;
        return true;
    }

    /// <summary>
    /// CHOOSEROWS and CHOOSECOLS(array, number, …): the rows (columns) of the numbers, as values. A number may be a row
    /// or a column of them; it is cut toward zero, counts from the end below zero, and is #VALUE! where it is 0 or
    /// beyond the array. Every number is read before any is held against the array (measured: CHOOSEROWS(A1:C4,5,1/0)
    /// is #DIV/0!); a single value that is no number comes before an error written after it, an item of an array does
    /// not (measured: CHOOSEROWS(A1:C4,"a",1/0) is #VALUE!, CHOOSEROWS(A1:C4,{1,"a"},1/0) #DIV/0!).
    /// </summary>
    static Value Choose(ref Args a, bool rows)
    {
        var e = a.E;
        var source = Ranges(e, a[0]);
        if (source.IsError)
            return Noted(ref a, 0);
        if (!Source(e, source, Value.BadValue, out var block, out var failure))
            return failure;
        var picks = new List<double>();
        for (var i = 1; i < a.Count; i++)
        {
            var value = a[i];
            if (value.IsLambda)
                return Value.BadCalculation;
            if (value.IsReference)
            {
                if (!e.ToArray(value, out var cells, out failure))
                    return failure;
                value = Value.Of(cells);
            }
            if (!value.IsArray)
            {
                var number = a.Number(i);
                if (a.Failed)
                    return a.Failure;
                picks.Add(Math.Truncate(number));
                continue;
            }
            var array = value.Array;
            if (array.Rows > 1 && array.Columns > 1)
                return Value.BadValue;
            for (var k = 0; k < array.Count; k++)
            {
                if (!e.ToNumber(array.At(k), out var number, out failure))
                    return failure;
                picks.Add(Math.Truncate(number));
            }
        }
        var length = rows ? block.Rows : block.Columns;
        var places = new int[picks.Count];
        for (var i = 0; i < picks.Count; i++)
        {
            var pick = picks[i];
            if (pick == 0 || Math.Abs(pick) > length)
                return Value.BadValue;
            places[i] = pick > 0 ? (int)pick - 1 : length + (int)pick;
        }
        var (other, filled) = rows ? (block.Columns, block.FilledColumns) : (block.Rows, block.FilledRows);
        if ((long)places.Length * other > ArrayValue.Largest)
            return Value.BadNumber;
        // Beyond the rows (columns) that may hold something, every item is empty.
        var result = rows ? new ArrayValue(places.Length, other, places.Length, filled, Value.Empty)
            : new ArrayValue(other, places.Length, filled, places.Length, Value.Empty);
        for (var i = 0; i < places.Length; i++)
        {
            for (var k = 0; k < filled; k++)
            {
                if (rows)
                    result[i, k] = block[places[i], k];
                else
                    result[k, i] = block[k, places[i]];
            }
        }
        result.HasReferences = HoldsReferences(source);
        return Value.Of(result);
    }

    /// <summary>
    /// EXPAND(array, rows, columns, pad): the array made larger, the new items the pad value (#N/A where none is given,
    /// empty where it was left empty or is an empty cell: ISBLANK is TRUE for them). Sizes are cut toward zero; a size
    /// smaller than the array's is #VALUE!, more rows than a sheet has #NUM!. A pad value that is several values is
    /// #VALUE!, and an array left empty one empty item (measured).
    /// </summary>
    static Value Expand(ref Args a)
    {
        if (!Source(a.E, a[0].IsMissing ? OneItem(Value.Empty) : a[0], Value.BadReference, out var block, out var failure))
            return failure;
        var rows = a.Has(1) ? Math.Truncate(a.Number(1)) : block.Rows;
        var columns = a.Has(2) ? Math.Truncate(a.Number(2)) : block.Columns;
        if (a.Failed)
            return a.Failure;
        var pad = a.Absent(3) ? Value.NA : a[3].IsMissing ? Value.Empty : a.E.Spreadable(a[3]);
        if (pad.IsArray)
            return Value.BadValue;
        if (rows < block.Rows || columns < block.Columns)
            return Value.BadValue;
        if (rows > Grid.Rows || rows * columns > ArrayValue.Largest)
            return Value.BadNumber;
        // The array's own items are held one by one; every item beyond them is the pad value.
        var result = new ArrayValue((int)rows, (int)columns, block.Rows, block.Columns, pad);
        for (var r = 0; r < block.Rows; r++)
        {
            for (var c = 0; c < block.Columns; c++)
                result[r, c] = r < block.FilledRows ? block[r, c] : Value.Empty;
        }
        result.HasReferences = HoldsReferences(a[0]);
        return Value.Of(result);
    }

    /// <summary>
    /// HSTACK and VSTACK(array, …): the arrays side by side or one below the other, the shorter ones made as long as
    /// the longest with #N/A. Several rectangles and several sheets count as arrays one after another; more rows than a
    /// sheet has are #NUM! (measured; columns may be more than a sheet has).
    /// </summary>
    static Value Stack(ref Args a, bool across)
    {
        var e = a.E;
        var pieces = new List<Block>();
        var references = false;
        for (var i = 0; i < a.Count; i++)
        {
            var value = Ranges(e, a[i]);
            references |= HoldsReferences(value);
            if (!Pieces(e, value, pieces, out var failure))
                return failure;
        }
        // The length along which the arrays follow one another, and the breadth of the widest.
        long length = 0;
        var breadth = 0;
        foreach (var piece in pieces)
        {
            length += across ? piece.Columns : piece.Rows;
            breadth = Math.Max(breadth, across ? piece.Rows : piece.Columns);
        }
        var (rows, columns) = across ? ((long)breadth, length) : (length, (long)breadth);
        if (rows > Grid.Rows || rows * columns > ArrayValue.Largest)
            return Value.BadNumber;
        // Rows beyond those any array may fill and none pads are empty all along.
        var held = 0;
        long offset = 0;
        foreach (var piece in pieces)
        {
            var padded = across ? piece.Rows < rows : piece.Columns < columns;
            var reach = padded ? (across ? rows : offset + piece.Rows) : (across ? 0 : offset) + piece.FilledRows;
            held = (int)Math.Max(held, reach);
            offset += across ? piece.Columns : piece.Rows;
        }
        var result = new ArrayValue((int)rows, (int)columns, held, (int)columns, Value.Empty);
        offset = 0;
        foreach (var piece in pieces)
        {
            for (var r = 0; r < (across ? held : Math.Min(piece.Rows, held - offset)); r++)
            {
                for (var c = 0; c < (across ? piece.Columns : columns); c++)
                {
                    var item = r >= piece.Rows || c >= piece.Columns ? Value.NA : r < piece.FilledRows ? piece[r, c] : Value.Empty;
                    if (across)
                        result[r, (int)offset + c] = item;
                    else
                        result[(int)offset + r, c] = item;
                }
            }
            offset += across ? piece.Columns : piece.Rows;
        }
        result.HasReferences = references;
        return Value.Of(result);
    }

    /// <summary>
    /// TOCOL and TOROW(array, ignore, by columns): the items in one column or row, row by row or column by column, the
    /// empty ones (ignore 1), the errors (2) or both (3) left out; nothing left is #CALC!. Several rectangles and
    /// several sheets follow one another, each read on its own. Ignore is cut toward zero and must be 0 to 3.
    /// </summary>
    static Value Flatten(ref Args a, bool column)
    {
        var e = a.E;
        var source = Ranges(e, a[0]);
        if (source.IsError)
            return Noted(ref a, 0);
        var pieces = new List<Block>();
        if (!Pieces(e, source, pieces, out var failure))
            return failure;
        var ignore = a.Has(1) ? Math.Truncate(a.Number(1)) : 0;
        var byColumn = a.Has(2) && a.Bool(2);
        if (a.Failed)
            return a.Failure;
        if (ignore < 0 || ignore > 3)
            return Value.BadValue;
        var (blanks, errors) = (((int)ignore & 1) != 0, ((int)ignore & 2) != 0);
        var items = new List<Value>();
        // Empty items not yet held: at the end they need not be.
        long pending = 0;
        foreach (var piece in pieces)
        {
            var (outer, inner) = byColumn ? (piece.Columns, piece.Rows) : (piece.Rows, piece.Columns);
            var (filledOuter, filledInner) = byColumn ? (piece.Columns, piece.FilledRows) : (piece.FilledRows, piece.Columns);
            for (var o = 0; o < filledOuter; o++)
            {
                for (var i = 0; i < filledInner; i++)
                {
                    var item = byColumn ? piece[i, o] : piece[o, i];
                    if (item.IsEmpty)
                    {
                        if (!blanks)
                            pending++;
                        continue;
                    }
                    // An entity or a picture is left out with the errors, though it is none (measured).
                    if ((item.IsError || item.IsRich) && errors)
                        continue;
                    if (pending > 0)
                    {
                        if (items.Count + pending > ArrayValue.Largest)
                            return Value.BadNumber;
                        for (; pending > 0; pending--)
                            items.Add(Value.Empty);
                    }
                    items.Add(item);
                }
                if (!blanks)
                    pending += inner - filledInner;
            }
            if (!blanks)
                pending += (long)(outer - filledOuter) * inner;
        }
        var count = items.Count + pending;
        if (count == 0)
            return Value.BadCalculation;
        if (count > ArrayValue.Largest || column && count > Grid.Rows)
            return Value.BadNumber;
        var result = column ? new ArrayValue((int)count, 1, items.Count, 1, Value.Empty) : new ArrayValue(1, (int)count, 1, items.Count, Value.Empty);
        for (var i = 0; i < items.Count; i++)
            result.Held[i] = items[i];
        result.HasReferences = HoldsReferences(source);
        return Value.Of(result);
    }

    /// <summary>
    /// WRAPROWS and WRAPCOLS(vector, count, pad): the items of a row or column laid out so many to a row (column), the
    /// last one padded with the pad value (#N/A where none is given); fewer items than the count make one line of
    /// them. The count is cut toward zero; below 1 it is #NUM!. Several rows and columns at once are #VALUE!, and so is
    /// one empty cell before the count is looked at (measured: WRAPROWS(Z99,1/0)), where several are items.
    /// </summary>
    static Value Wrap(ref Args a, bool rows)
    {
        if (a.E.IsNoItem(a[0]))
            return Value.BadValue;
        if (!Source(a.E, a[0], Value.BadReference, out var block, out var failure))
            return failure;
        var count = Math.Truncate(a.Number(1));
        if (a.Failed)
            return a.Failure;
        if (block.Rows > 1 && block.Columns > 1)
            return Value.BadValue;
        if (count < 1)
            return Value.BadNumber;
        var pad = a.Has(2) ? a[2] : Value.NA;
        var vertical = block.Columns == 1 && block.Rows > 1;
        var (n, filled) = vertical ? (block.Rows, block.FilledRows) : (block.Columns, block.FilledColumns);
        var per = (int)Math.Min(count, n);
        var lines = (n + per - 1) / per;
        if ((long)lines * per > ArrayValue.Largest)
            return Value.BadNumber;
        // Where nothing pads the last line, the items beyond the filled ones need not be held.
        var held = n % per != 0 ? lines : (filled + per - 1) / per;
        var result = rows ? new ArrayValue(lines, per, held, per, Value.Empty) : new ArrayValue(per, lines, per, held, Value.Empty);
        for (var k = 0; k < held * per; k++)
        {
            var item = k >= n ? pad : k >= filled ? Value.Empty : vertical ? block[k, 0] : block[0, k];
            if (rows)
                result[k / per, k % per] = item;
            else
                result[k % per, k / per] = item;
        }
        result.HasReferences = HoldsReferences(a[0]);
        return Value.Of(result);
    }

    /// <summary>
    /// TRIMRANGE(range, rows, columns): the range without its empty rows and columns at the start (1), at the end (2)
    /// or both (3, as when left out); 0 keeps them. A cell with a formula is not empty, though it shows nothing. Only
    /// whole numbers from 0 to 3 are taken (measured: 1.9 is #VALUE!). Nothing left of a range that is trimmed is
    /// #REF!; an array or a value is given back as it is.
    /// </summary>
    static Value TrimRange(ref Args a)
    {
        var e = a.E;
        var value = Ranges(e, a[0]);
        if (value.IsError)
            return Noted(ref a, 0);
        if (value.IsLambda)
            return Value.BadCalculation;
        if (value.IsMissing || value.IsReference && !value.Reference.IsSimple)
            return Value.BadValue;
        var trimRows = a.Has(1) ? a.Number(1) : 3;
        var trimColumns = a.Has(2) ? a.Number(2) : 3;
        if (a.Failed)
            return a.Failure;
        if (trimRows is not (0 or 1 or 2 or 3) || trimColumns is not (0 or 1 or 2 or 3))
            return Value.BadValue;
        if (!value.IsReference)
            return value;
        var (sheet, range) = (value.Reference.Sheet, value.Reference.Range);
        var (top, bottom, left, right) = (-1, -1, int.MaxValue, -1);
        sheet.Load();
        var cells = sheet.Cells;
        for (var r = range.Row; r <= Math.Min(range.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Row(r) is not { Count: > 0 } row)
                continue;
            var i = row.Find(range.Column);
            for (i = i < 0 ? ~i : i; i < row.Count; i++)
            {
                var c = row.Cells[i].Column;
                if (c > range.LastColumn)
                    break;
                var empty = e.Calc.Read(sheet, r, c).IsEmpty;
                // Reading a cell may calculate it, and calculating may add cells to the row: its place is found anew.
                if (cells.Row(r) is not { } now)
                    break;
                row = now;
                i = row.Find(c);
                if (i < 0)
                    i = ~i - 1;
                if (empty)
                    continue;
                if (top < 0)
                    top = r;
                bottom = r;
                (left, right) = (Math.Min(left, c), Math.Max(right, c));
            }
        }
        if (top < 0)
            return trimRows == 0 && trimColumns == 0 ? value : Value.BadReference;
        var (firstRow, lastRow) = ((int)trimRows & 1) != 0 ? (top, range.LastRow) : (range.Row, range.LastRow);
        if (((int)trimRows & 2) != 0)
            lastRow = bottom;
        var (firstColumn, lastColumn) = ((int)trimColumns & 1) != 0 ? (left, range.LastColumn) : (range.Column, range.LastColumn);
        if (((int)trimColumns & 2) != 0)
            lastColumn = right;
        return Value.Of(new Reference(sheet, new RangeRef(firstRow, firstColumn, lastRow, lastColumn)));
    }
}
