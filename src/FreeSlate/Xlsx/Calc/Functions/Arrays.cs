namespace FreeSlate.Xlsx.Calc;

// Functions that make arrays, and the functions that call a LAMBDA for the items of one.
static partial class Functions
{
    static void RegisterArrays()
    {
        Set("SEQUENCE", static (ref Args a) =>
        {
            var rows = a.Has(0) ? a.Number(0) : 1;
            var columns = a.Has(1) ? a.Number(1) : 1;
            var start = a.Has(2) ? a.Number(2) : 1;
            var step = a.Has(3) ? a.Number(3) : 1;
            if (a.Failed)
                return a.Failure;
            // Whole numbers, a number just below one being that one; none below zero and none beyond 32 binary digits.
            (rows, columns) = (Arithmetic.Near(rows), Arithmetic.Near(columns));
            if (rows < 0 || columns < 0 || rows >= 2147483648.0 || columns >= 2147483648.0)
                return Value.BadValue;
            if (rows == 0 || columns == 0)
                return Value.BadCalculation;
            // Not more rows than a sheet has; more columns are taken (measured: COLUMNS(SEQUENCE(1,16385)) is 16385).
            if (rows > Grid.Rows)
                return Value.BadValue;
            if (rows * columns > ArrayValue.Largest)
                return ArrayValue.Beyond(rows, columns);
            var result = new ArrayValue((int)rows, (int)columns);
            var held = result.Held;
            for (var i = 0; i < held.Length; i++)
                held[i] = Value.Of(start + step * i);
            return Value.Of(result);
        });
        Set("MAP", Map);
        // Anything else in place of the function is #VALUE!, an error too (measured: =BYROW({1,2},#N/A), =MAP({1,2},#N/A)
        // and =REDUCE(0,{1,2},nobody), where nobody is no name; GROUPBY gives the error itself).
        Set("REDUCE", static (ref Args a) => Fold(ref a, scan: false), FunctionFlags.TakesErrors);
        Set("SCAN", static (ref Args a) => Fold(ref a, scan: true), FunctionFlags.TakesErrors);
        Set("BYROW", static (ref Args a) => ByLine(ref a, rows: true), FunctionFlags.TakesErrors);
        Set("BYCOL", static (ref Args a) => ByLine(ref a, rows: false), FunctionFlags.TakesErrors);
        Set("MAKEARRAY", static (ref Args a) =>
        {
            var (state, e) = (a.E.Here, a.E);
            // A size left empty is 1 (measured: MAKEARRAY(,2,…) is a row of two).
            var (rows, columns) = (a.Has(0) ? a.Number(0) : 1, a.Has(1) ? a.Number(1) : 1);
            if (a.Failed)
                return a.Failure;
            if (!a[2].IsLambda)
                return Value.BadValue;
            // The sizes are whole numbers as they stand: one and a half rows are none, and neither are 1.99999999999 (measured).
            if (rows < 1 || columns < 1 || rows != Math.Floor(rows) || columns != Math.Floor(columns))
                return Value.BadValue;
            if (!Takes(a[2].Lambda, 2))
                return Miscalled(2);
            // It may be larger than a sheet, where it is #SPILL! (measured).
            if (rows * columns > ArrayValue.Largest)
                return Value.BadNumber;
            var result = new ArrayValue((int)rows, (int)columns);
            Span<Value> place = new Value[2];
            for (var r = 0; r < result.Rows; r++)
            {
                for (var c = 0; c < result.Columns; c++)
                {
                    (place[0], place[1]) = (Value.Raw(r + 1), Value.Raw(c + 1));
                    if (!Item(e, e.Invoke(a[2].Lambda, place, state), out var item))
                        return item;
                    result[r, c] = item;
                }
            }
            return Value.Of(result);
        });
    }

    /// <summary>Whether a function made by LAMBDA can be called with so many values; where it cannot, the whole result is #VALUE!, not every item of it.</summary>
    static bool Takes(Lambda lambda, int values) => values >= lambda.Required && values <= lambda.Parameters.Length;

    /// <summary>What a LAMBDA called for one place gives as that place's item: one value; several are #CALC!.</summary>
    static bool Item(Evaluator e, in Value result, out Value item)
    {
        switch (result.Kind)
        {
            case Kind.Array when result.Array.Count == 1:
                item = e.One(result);
                return true;
            case Kind.Reference when result.Reference.IsSingleCell:
                item = e.One(result);
                return true;
            case Kind.Array:
            case Kind.Reference:
            case Kind.Lambda:
                item = Value.BadCalculation;
                return false;
            case Kind.Missing:
                item = Value.Empty;
                return true;
            default:
                item = result;
                return true;
        }
    }

    /// <summary>MAP(array, …, LAMBDA): the function's result for the items at each place of the arrays.</summary>
    static Value Map(ref Args a)
    {
        var (state, e) = (a.E.Here, a.E);
        var count = a.Count - 1;
        if (count < 1 || !a[count].IsLambda)
            return Value.BadValue;
        var arrays = new Block[count];
        for (var i = 0; i < count; i++)
        {
            if (a[i].Kind is Kind.Missing or Kind.Empty)
                return Value.BadValue;
            if (!Block.From(e, a[i], out arrays[i], out var failure))
                return failure;
        }
        if (!Takes(a[count].Lambda, count))
            return Miscalled(count);
        var (rows, columns) = (arrays[0].Rows, arrays[0].Columns);
        foreach (var array in arrays)
            (rows, columns) = (Math.Max(rows, array.Rows), Math.Max(columns, array.Columns));
        if ((long)rows * columns > ArrayValue.Largest)
            return Value.BadNumber;
        var result = new ArrayValue(rows, columns);
        var items = new Value[count];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                // Where one of the arrays has no item the function is not called (measured: MAP(A1:A3,B1:B2,LAMBDA(v,w,ISREF(w)))
                // ends in #N/A).
                var there = true;
                for (var i = 0; there && i < count; i++)
                {
                    there = r < arrays[i].Rows && c < arrays[i].Columns;
                    if (there)
                        items[i] = arrays[i].Handed(r, c);
                }
                if (!there)
                {
                    result[r, c] = Value.NA;
                    continue;
                }
                if (!Item(e, e.Invoke(a[count].Lambda, items, state), out var item))
                    return item;
                result[r, c] = item;
            }
        }
        return Value.Of(result);
    }

    /// <summary>
    /// REDUCE and SCAN(start, array, LAMBDA(sum, item)): the function called item by item, each time with what it gave
    /// before; SCAN gives every step. With the start left out the first item is the start, and the function is called
    /// from the second on (measured: REDUCE(,{2,3},LAMBDA(a,b,a*b)) is 6, SCAN(,{1,2},LAMBDA(a,b,a)) 1 and 1). REDUCE hands
    /// on and gives what the function gave, cells too, SCAN its value (measured: ISREF(REDUCE(0,A1:A3,LAMBDA(a,b,A1:A2))) is
    /// TRUE, SCAN(B1,A1:A3,LAMBDA(a,b,ISREF(a))) TRUE, FALSE, FALSE).
    /// </summary>
    static Value Fold(ref Args a, bool scan)
    {
        var (state, e) = (a.E.Here, a.E);
        if (!a[2].IsLambda)
            return Value.BadValue;
        if (!Block.From(e, a[1], out var array, out var failure))
            return failure;
        if (!Takes(a[2].Lambda, 2))
            return Miscalled(2);
        if ((long)array.Rows * array.Columns > ArrayValue.Largest)
            return Value.BadNumber;
        var sum = a[0];
        var started = !sum.IsMissing;
        var steps = scan ? new ArrayValue(array.Rows, array.Columns) : null;
        Span<Value> pair = new Value[2];
        for (var r = 0; r < array.Rows; r++)
        {
            for (var c = 0; c < array.Columns; c++)
            {
                if (started)
                {
                    (pair[0], pair[1]) = (sum, array.Handed(r, c));
                    sum = e.Invoke(a[2].Lambda, pair, state);
                }
                else
                    (sum, started) = (array.Handed(r, c), true);
                if (steps == null)
                    continue;
                if (!Item(e, sum, out var item))
                    return item;
                steps[r, c] = sum = item;
            }
        }
        return steps != null ? Value.Of(steps) : sum.IsMissing ? Value.Empty : sum;
    }

    /// <summary>BYROW and BYCOL(array, LAMBDA(line)): the function's result for each row or column, given as a range where the array is one.</summary>
    static Value ByLine(ref Args a, bool rows)
    {
        var (state, e) = (a.E.Here, a.E);
        // Without a function to work on the lines there is nothing to calculate.
        if (a.Count < 2)
            return Value.BadCalculation;
        if (!a[1].IsLambda)
            return Value.BadValue;
        if (!Block.From(e, a[0], out var block, out var failure))
            return failure;
        if (!Takes(a[1].Lambda, 1))
            return Miscalled(1);
        var count = rows ? block.Rows : block.Columns;
        var length = rows ? block.Columns : block.Rows;
        if (count > ArrayValue.Largest)
            return Value.BadNumber;
        var result = rows ? new ArrayValue(count, 1) : new ArrayValue(1, count);
        Span<Value> line = new Value[1];
        for (var i = 0; i < count; i++)
        {
            if (block.Cells(rows ? i : 0, rows ? 0 : i, rows ? i : block.Rows - 1, rows ? block.Columns - 1 : i) is { } cells)
                line[0] = Value.Of(cells);
            else
            {
                var items = rows ? new ArrayValue(1, length) : new ArrayValue(length, 1);
                for (var k = 0; k < length; k++)
                    items.Held[k] = rows ? block[i, k] : block[k, i];
                line[0] = Value.Of(items);
            }
            if (!Item(e, e.Invoke(a[1].Lambda, line, state), out var item))
                return item;
            result.Held[i] = item;
        }
        return Value.Of(result);
    }
}
