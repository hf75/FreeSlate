using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>The functions that worksheets have as well, calculated by those.</summary>
sealed partial class Run
{
    /// <summary>What the functions of worksheets are calculated in: an empty workbook, of which they see nothing but how it counts days.</summary>
    static readonly Lazy<Workbook> empty = new(Workbook.Create);

    Evaluator? sheet;

    /// <summary>A function of worksheets for some numbers.</summary>
    /// <exception cref="DaxException">It has no value for them.</exception>
    public double Sheet(string name, params ReadOnlySpan<double> numbers)
    {
        var values = new Value[numbers.Length];
        for (var i = 0; i < values.Length; i++)
        {
            // An infinite number, or none, is nothing a cell could hold.
            values[i] = Value.Of(numbers[i]);
        }
        return Number(name, Sheet(name, values));
    }

    /// <summary>The same for values and lists of values.</summary>
    public Value Sheet(string name, Value[] values)
    {
        foreach (var value in values)
        {
            if (value.IsError)
                throw Failed(name);
        }
        sheet ??= new Evaluator(new Calculator(empty.Value));
        var function = Functions.Find(name) ?? throw new InvalidOperationException($"There is no function {name}.");
        var arguments = new Args(sheet, values);
        var result = function.Call!(ref arguments);
        return arguments.Failed || result.IsError ? throw Failed(name) : result;
    }

    static double Number(string name, in Value value) => value.Kind == Kind.Number ? value.Number : throw Failed(name);

    static DaxException Failed(string name) => new(DaxError.Value, $"{name} has no value for these arguments.");
}
