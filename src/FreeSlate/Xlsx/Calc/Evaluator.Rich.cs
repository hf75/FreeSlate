namespace FreeSlate.Xlsx.Calc;

// Functions that have no use for rich values.
sealed partial class Evaluator
{
    /// <summary>
    /// Calls a function that knows nothing of rich values. An entity, a picture or a link is #VALUE! to it, among its
    /// arguments as well as in the ranges and arrays it goes through (measured for some hundred functions: SUM, LEN, AND,
    /// SMALL, TEXTJOIN; COUNT passes over them and COUNTA counts them, as errors); a number, a text and a logical value
    /// with fields are what they are without them.
    /// </summary>
    Value InvokePlainly(Function function, ReadOnlySpan<Value> arguments)
    {
        var mark = Mark();
        var plain = Rent(arguments.Length);
        for (var i = 0; i < arguments.Length; i++)
            plain[i] = Shielded(arguments[i]);
        Calc.Plainly = true;
        Value result;
        try
        {
            result = Invoke(function, plain);
        }
        finally
        {
            Calc.Plainly = false;
        }
        Release(mark);
        return result;
    }

    /// <summary>A value without the rich ones in it; cells a reference names are seen so when they are read (<see cref="Calculator.Seen"/>).</summary>
    static Value Shielded(in Value value)
    {
        if (value.Kind != Kind.Array)
            return value.Plain;
        var array = value.Array;
        var items = array.Held;
        var at = 0;
        while (at < items.Length && items[at].Rich == null)
            at++;
        if (at == items.Length && array.Rest.Rich == null)
            return value;
        var copy = new ArrayValue(array.Rows, array.Columns, array.HeldRows, array.HeldColumns, array.Rest.Plain) { HasReferences = array.HasReferences };
        for (var i = 0; i < items.Length; i++)
            copy.Held[i] = items[i].Plain;
        return Value.Of(copy);
    }
}
