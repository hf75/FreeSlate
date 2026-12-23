using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// Functions called with values, which stand in no formula.
sealed partial class Calculator
{
    /// <summary>
    /// What a function gives for values handed to it, as today's formulas calculate: a function of single values does so for each item of an array. Cells come as references, which may be those of other
    /// workbooks where these are calculated. The result is as the function gives it, a reference stays one and an array of one value an array; null where the engine cannot calculate it.
    /// </summary>
    public Value? Call(Function function, ReadOnlySpan<Value> arguments, Worksheet sheet)
    {
        var mine = level;
        var evaluator = Take();
        try
        {
            evaluator.Begin(sheet, 0, 0, FormulaKind.Dynamic);
            return evaluator.Call(function, arguments);
        }
        catch (TooDeepException)
        {
            return null;
        }
        finally
        {
            level = mine;
        }
    }
}

sealed partial class Evaluator
{
    /// <inheritdoc cref="Calculator.Call"/>
    public Value? Call(Function function, ReadOnlySpan<Value> arguments)
    {
        // Each value has a name for the time of the call, as LET gives one.
        TakesAnyBook = true;
        var written = new Node[arguments.Length];
        for (var i = 0; i < written.Length; i++)
        {
            if (arguments[i].Kind == Kind.Missing)
            {
                written[i] = new MissingNode();
                continue;
            }
            var name = i < Handed.Length ? Handed[i] : "#" + i.ToString(System.Globalization.CultureInfo.InvariantCulture);
            Push(name, arguments[i]);
            written[i] = new NameNode(null, name);
        }
        try
        {
            var value = Eval(new FunctionNode(function.Name, written, "") { Bound = function }, State.Dynamic);
            return Unavailable ? default(Value?) : value;
        }
        finally
        {
            Pop(null);
            TakesAnyBook = false;
        }
    }

    /// <summary>Whether functions that need the cells themselves take those of any workbook: they are handed over by whoever has it open.</summary>
    public bool TakesAnyBook { get; private set; }

    /// <summary>Names no name of a workbook can be mistaken for.</summary>
    static readonly string[] Handed = ["#0", "#1", "#2", "#3", "#4", "#5", "#6", "#7"];
}
