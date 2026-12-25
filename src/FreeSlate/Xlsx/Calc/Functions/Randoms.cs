namespace FreeSlate.Xlsx.Calc;

// Random numbers. Where the calculation is pinned (checks against another program's values) a draw is not made and
// the formula keeps its value; what comes out the same with every calculation (an error, a range of one number) is
// still given.
static partial class Functions
{
    static void RegisterRandoms()
    {
        Set("RAND", static (ref Args a) => a.E.Calc.Pinned ? a.E.NotAvailable("random numbers") : a.E.Calc.Random.NextDouble());
        Set("RANDBETWEEN", RandomBetween, FunctionFlags.TakesErrors);
        Set("RANDARRAY", RandomArray);
    }

    static Value RandomBetween(ref Args a)
    {
        // Excel reads the top before the bottom (measured: RANDBETWEEN("a",1/0) is #DIV/0!, RANDBETWEEN(1/0,"a") #VALUE!).
        if (a[1].IsError)
            return a[1];
        var top = a.Number(1);
        if (a.Failed)
            return a.Failure;
        if (a[0].IsError)
            return a[0];
        var bottom = a.Number(0);
        if (a.Failed)
            return a.Failure;
        if (bottom > top)
            return Value.BadNumber;
        // The whole numbers from the bottom up to the top; where there is none between them, the one above the bottom
        // (measured: RANDBETWEEN(1.2,1.8) is always 2). A number that counts as nothing is 0 (RANDBETWEEN(EXP(-740),1)
        // gives 0 and 1), unlike a tiny one below zero (RANDBETWEEN(-1,0-EXP(-740)) is always -1).
        var low = Math.Ceiling(Arithmetic.IsNothing(bottom) ? 0 : bottom);
        var high = Math.Floor(Arithmetic.IsNothing(top) ? 0 : top);
        if (high <= low)
            return low;
        if (a.E.Calc.Pinned)
            return a.E.NotAvailable("random numbers");
        return low + Math.Floor(a.E.Calc.Random.NextDouble() * (high - low + 1));
    }

    static Value RandomArray(ref Args a)
    {
        var rows = a.Has(0) ? a.Number(0) : 1;
        var columns = a.Has(1) ? a.Number(1) : 1;
        var least = a.Has(2) ? a.Number(2) : 0;
        var most = a.Has(3) ? a.Number(3) : 1;
        var whole = a.Has(4) && a.Bool(4);
        if (a.Failed)
            return a.Failure;
        // The sizes as SEQUENCE reads them, a number just below a whole one being that one (measured: 2.9999999 rows are 3).
        (rows, columns) = (Arithmetic.Near(rows), Arithmetic.Near(columns));
        if (rows < 0 || columns < 0 || rows > Grid.Rows)
            return Value.BadValue;
        if (rows == 0 || columns == 0)
            return Value.BadCalculation;
        if (columns >= 2147483648.0)
            return Value.BadNumber;
        // Whole numbers need whole bounds, exactly (measured: RANDARRAY(1,1,1,1.99999999999,TRUE) is #VALUE!).
        if (least > most || whole && (least != Math.Floor(least) || most != Math.Floor(most)))
            return Value.BadValue;
        if (rows * columns > ArrayValue.Largest)
            return ArrayValue.Beyond(rows, columns);
        // Bounds that are one number give it everywhere, without a draw (measured: RANDARRAY(1,1,EXP(-740),EXP(-740)) is that number).
        if (least == most)
            return new ArrayValue((int)rows, (int)columns, 0, 0, Value.Of(least));
        if (a.E.Calc.Pinned)
            return a.E.NotAvailable("random numbers");
        var result = new ArrayValue((int)rows, (int)columns);
        var held = result.Held;
        var random = a.E.Calc.Random;
        for (var i = 0; i < held.Length; i++)
            held[i] = whole ? least + Math.Floor(random.NextDouble() * (most - least + 1)) : least + random.NextDouble() * (most - least);
        return result;
    }
}
