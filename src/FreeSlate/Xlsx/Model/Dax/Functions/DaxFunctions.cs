namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>An argument as a function describes it.</summary>
/// <param name="Kind">What it is turned into before the function sees it: n a number of any type, d a decimal number, i a whole number, s a text, t a
/// date, b true or false; a for anything as it is.</param>
readonly record struct DaxArgument(string Name, char Kind, bool Optional);

/// <summary>What a function does with the values of its arguments.</summary>
delegate ModelValue PlainFunction(ReadOnlySpan<ModelValue> arguments, Run run);

/// <summary>A function of the language: what it is called, which arguments it takes, and what makes of a call what calculates it.</summary>
sealed class DaxFunction
{
    public readonly string Name;
    public readonly DaxArgument[] Arguments;

    /// <summary>How many of the last arguments come again and again; 0 where there is an end.</summary>
    public readonly int Repeats;

    /// <summary>Whether the engine in Excel does not know it: then it is written from the documentation of the newer ones and not measured.</summary>
    public bool IsNewer { get; init; }

    /// <summary>Whether it gives a table.</summary>
    public bool GivesTable { get; init; }

    public readonly Func<Binder, CallSyntax, Node> Bind;

    /// <param name="arguments">The arguments, "d number, [i digits]": kind and name, in brackets those that may be missing; "..." at the end repeats
    /// the last, "...2" the last two.</param>
    public DaxFunction(string name, string arguments, Func<Binder, CallSyntax, Node> bind)
    {
        (Name, Bind) = (name, bind);
        var list = new List<DaxArgument>();
        foreach (var part in arguments.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            if (part.StartsWith("...", StringComparison.Ordinal))
            {
                Repeats = part.Length > 3 ? part[3] - '0' : 1;
                continue;
            }
            var optional = part[0] == '[';
            var inner = part.Trim('[', ']');
            list.Add(new DaxArgument(inner[2..], inner[0], optional));
        }
        Arguments = [.. list];
    }

    /// <summary>The argument at a place of a call.</summary>
    public DaxArgument At(int place) => place < Arguments.Length ? Arguments[place] : Arguments[Arguments.Length - Repeats + (place - Arguments.Length) % Repeats];

    /// <summary>Whether single arguments may be left out between commas: only the functions that say so check them themselves.</summary>
    public bool LeavesOut { get; init; }

    /// <summary>Refuses calls with too many or too few arguments.</summary>
    public void Check(CallSyntax call)
    {
        var given = call.Arguments;
        var least = Array.FindLastIndex(Arguments, a => !a.Optional) + 1;
        if (given.Length < least)
            throw new DaxException(DaxError.Meaning, $"{Name} needs {least} {(least == 1 ? "argument" : "arguments")}, {Arguments[given.Length].Name} is missing.", call.Start, call.Length);
        if (given.Length > Arguments.Length && Repeats == 0)
        {
            throw new DaxException(DaxError.Meaning, Arguments.Length == 0 ? $"{Name} takes no arguments." : $"{Name} takes {Arguments.Length} {(Arguments.Length == 1 ? "argument" : "arguments")} at the most.",
                call.Start, call.Length);
        }
        if (LeavesOut)
            return;
        for (var i = 0; i < given.Length; i++)
        {
            // Nothing between two commas is an error (measured: DIVIDE(1,2,)).
            if (given[i] == null)
                throw new DaxException(DaxError.Meaning, $"{Name} needs a value for {At(i).Name}.", call.Start, call.Length);
        }
    }
}

/// <summary>The functions of the language by their names.</summary>
static partial class DaxFunctions
{
    static readonly Dictionary<string, DaxFunction> functions = Build();

    /// <summary>The function of a name (case does not count); null where there is none.</summary>
    public static DaxFunction? Find(string name) => functions.GetValueOrDefault(name);

    public static IEnumerable<DaxFunction> Every => functions.Values;

    static Dictionary<string, DaxFunction> Build()
    {
        var all = new Dictionary<string, DaxFunction>(StringComparer.OrdinalIgnoreCase);
        AddAggregations(all);
        AddFilters(all);
        AddTables(all);
        AddLogic(all);
        AddInformation(all);
        AddMath(all);
        AddTexts(all);
        AddDates(all);
        AddTime(all);
        AddStatistics(all);
        AddFinance(all);
        AddParents(all);
        AddWindows(all);
        AddVisuals(all);
        AddInfo(all);
        return all;
    }

    static void Add(this Dictionary<string, DaxFunction> all, DaxFunction function) => all.Add(function.Name, function);

    /// <summary>A function that only looks at the values of its arguments.</summary>
    static void Plain(this Dictionary<string, DaxFunction> all, string name, string arguments, DaxType type, PlainFunction calculate, bool newer = false) =>
        all.Plain(name, arguments, _ => type, calculate, newer);

    /// <param name="known">How many of the arguments the engine in Excel knows; the others came later.</param>
    static void Plain(this Dictionary<string, DaxFunction> all, string name, string arguments, DaxType type, PlainFunction calculate, int known)
    {
        DaxFunction function = null!;
        all.Add(function = new DaxFunction(name, arguments, (binder, call) =>
        {
            binder.Program.Newer |= call.Arguments.Length > known;
            return PlainNode.Of(function, binder, call, _ => type, calculate);
        }));
    }

    /// <param name="type">The type of the result by those of the arguments.</param>
    static void Plain(this Dictionary<string, DaxFunction> all, string name, string arguments, Func<DaxType[], DaxType> type, PlainFunction calculate, bool newer = false)
    {
        DaxFunction function = null!;
        all.Add(function = new DaxFunction(name, arguments, (binder, call) => PlainNode.Of(function, binder, call, type, calculate)) { IsNewer = newer });
    }

    /// <summary>A function that needs more than values: a table, a column, the filters.</summary>
    static void Special(this Dictionary<string, DaxFunction> all, string name, string arguments, Func<Binder, CallSyntax, Node> bind, bool newer = false, bool leavesOut = false) =>
        all.Add(new DaxFunction(name, arguments, bind) { IsNewer = newer, LeavesOut = leavesOut });

    static void Table(this Dictionary<string, DaxFunction> all, string name, string arguments, Func<Binder, CallSyntax, Node> bind, bool newer = false, bool leavesOut = false) =>
        all.Add(new DaxFunction(name, arguments, bind) { IsNewer = newer, LeavesOut = leavesOut, GivesTable = true });
}

/// <summary>A function of the values of its arguments.</summary>
sealed class PlainNode : ScalarNode
{
    readonly ScalarNode[] arguments;
    readonly PlainFunction calculate;

    PlainNode(DaxType type, ScalarNode[] arguments, PlainFunction calculate) : base(type)
    {
        (this.arguments, this.calculate) = (arguments, calculate);
        foreach (var argument in arguments)
            Uses(argument);
    }

    public static PlainNode Of(DaxFunction function, Binder binder, CallSyntax call, Func<DaxType[], DaxType> type, PlainFunction calculate)
    {
        var arguments = new ScalarNode[call.Arguments.Length];
        for (var i = 0; i < arguments.Length; i++)
            arguments[i] = Argument(binder, call.Arguments[i]!, function.At(i).Kind);
        return new PlainNode(type(Array.ConvertAll(arguments, a => a.Type)), arguments, calculate);
    }

    /// <summary>An argument as the function wants it.</summary>
    public static ScalarNode Argument(Binder binder, Syntax syntax, char kind)
    {
        switch (kind)
        {
            case 'n':
                {
                    // A number of its own type: a text counts as a decimal one, true and false as whole ones.
                    var node = binder.Scalar(syntax);
                    return node.Type switch
                    {
                        DaxType.Text => ConvertNode.To(node, DaxType.Decimal),
                        DaxType.Logical => ConvertNode.To(node, DaxType.Whole),
                        DaxType.Binary => throw Binder.Wrong("Bytes are nothing to reckon with.", syntax),
                        DaxType.Variant => ConvertNode.To(node, DaxType.Decimal),
                        _ => node,
                    };
                }
            case 'd': return binder.Scalar(syntax, DaxType.Decimal);
            case 'i': return binder.Scalar(syntax, DaxType.Whole);
            case 's': return binder.Scalar(syntax, DaxType.Text);
            case 't': return binder.Scalar(syntax, DaxType.Date);
            case 'b': return binder.Scalar(syntax, DaxType.Logical);
            default: return binder.Scalar(syntax);
        }
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var values = arguments.Length == 0 ? [] : new ModelValue[arguments.Length];
        for (var i = 0; i < values.Length; i++)
            values[i] = arguments[i].Evaluate(frame, filters);
        try
        {
            return calculate(values, frame.Run);
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || arguments.Length == 0)
        {
            base.Fill(block, values);
            return;
        }
        var columns = Array.ConvertAll(arguments, argument =>
        {
            var filled = new ModelValue[block.Count];
            argument.Fill(block, filled);
            return filled;
        });
        var row = new ModelValue[columns.Length];
        try
        {
            for (var i = 0; i < block.Count; i++)
            {
                for (var k = 0; k < row.Length; k++)
                    row[k] = columns[k][i];
                values[i] = calculate(row, block.Frame.Run);
            }
        }
        catch (DaxException e)
        {
            throw Placed(e);
        }
    }

    public override Origin? From(Origins all) => all.Made(Array.ConvertAll(arguments, all.Of), v => calculate(v, all.Run));
}
