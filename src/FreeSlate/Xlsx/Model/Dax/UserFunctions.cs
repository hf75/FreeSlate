namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>A part of a formula that is written in one place and calculated in another: its variables are those of where it is written.</summary>
sealed class ForeignSyntax(Syntax inner, (string Name, int Place, Node Value)[] variables) : Syntax(inner.Start, inner.End)
{
    public readonly Syntax Inner = inner;
    public readonly (string Name, int Place, Node Value)[] Variables = variables;
}

/// <summary>
/// Functions that a query defines in the language itself: FUNCTION AddTax = (amount : NUMERIC, rate = 0.1) => amount * (1 + rate). Written from the
/// documentation; the engine in Excel does not know them. A call becomes the body of the function: parameters that are values are variables of it,
/// calculated before; those that are expressions are put where they are named.
/// </summary>
sealed partial class Binder
{
    readonly HashSet<FunctionSyntax> calls = [];

    Node Written(CallSyntax call, FunctionSyntax function)
    {
        Program.Newer = true;
        if (call.Arguments.Length > function.Parameters.Length)
            throw new DaxException(DaxError.Meaning, $"{function.Name} takes {function.Parameters.Length} arguments at the most.", call.Start, call.Length);
        if (!calls.Add(function))
            throw new DaxException(DaxError.Circle, $"The function {function.Name} needs its own result.", call.Start, call.Length);
        try
        {
            var expressions = new Dictionary<string, Syntax>(StringComparer.OrdinalIgnoreCase);
            var values = new List<(string Name, int Place, Node Value)>();
            for (var i = 0; i < function.Parameters.Length; i++)
            {
                var parameter = function.Parameters[i];
                var given = i < call.Arguments.Length ? call.Arguments[i] : null;
                var argument = given ?? parameter.Default ?? throw new DaxException(DaxError.Meaning, $"{function.Name} needs a value for {parameter.Name}.", call.Start, call.Length);
                var (kind, type, late) = Hints(parameter, function);
                if (late)
                {
                    Check(argument, kind, function, parameter);
                    // The names of columns, tables and measures mean the same everywhere, those of variables only here.
                    expressions[parameter.Name] = argument is NameSyntax name && (name.Column != null || Variable(name.Table!) == null) ? argument
                        : new ForeignSyntax(argument, given == null ? [] : [.. variables]);
                    continue;
                }
                var value = given == null ? Apart([], () => Bind(argument)) : Bind(argument);
                if (kind == "TABLE" && value is not TableNode)
                    throw Wrong($"{function.Name} needs a table for {parameter.Name}.", argument);
                if (kind == "SCALAR" || type != null)
                    value = Typed(value as ScalarNode ?? Scalar(argument), type, argument);
                values.Add((parameter.Name, places++, value));
            }
            var body = Replaced(function.Body, expressions);
            // The body sees the filters there are, not the rows: an expression is calculated anew inside.
            var node = Apart(values, () => Bind(body));
            if (values.Count == 0)
                return node;
            var own = values.Select(v => (v.Place, v.Value)).ToArray();
            return node is TableNode table ? new LetTableNode(own, table) : new LetNode(own, (ScalarNode)node);
        }
        finally
        {
            calls.Remove(function);
        }
    }

    /// <summary>Makes a part ready that sees only some variables and none of the rows at hand.</summary>
    Node Apart(IEnumerable<(string, int, Node)> own, Func<Node> make)
    {
        var (outer, before) = (scopes.ToArray(), variables.ToArray());
        scopes.Clear();
        variables.Clear();
        variables.AddRange(own);
        try
        {
            return make();
        }
        finally
        {
            scopes.Clear();
            scopes.AddRange(outer);
            variables.Clear();
            variables.AddRange(before);
        }
    }

    /// <summary>A part from elsewhere: with the rows at hand here, and the variables from there.</summary>
    Node Foreign(ForeignSyntax syntax)
    {
        var before = variables.ToArray();
        variables.Clear();
        variables.AddRange(syntax.Variables);
        try
        {
            return Bind(syntax.Inner);
        }
        finally
        {
            variables.Clear();
            variables.AddRange(before);
        }
    }

    static (string Kind, DaxType? Type, bool Late) Hints(ParameterDefinition parameter, FunctionSyntax function)
    {
        var (kind, type, late) = ("ANYVAL", (DaxType?)null, (bool?)null);
        foreach (var hint in parameter.Hints)
        {
            var word = hint.ToUpperInvariant();
            switch (word)
            {
                case "ANYVAL" or "SCALAR" or "TABLE": kind = word; break;
                case "ANYREF" or "CALENDARREF" or "COLUMNREF" or "MEASUREREF" or "TABLEREF": (kind, late) = (word, true); break;
                case "VARIANT": kind = "SCALAR"; break;
                case "INT64": type = DaxType.Whole; break;
                case "DECIMAL": type = DaxType.Currency; break;
                case "DOUBLE": type = DaxType.Decimal; break;
                case "STRING": type = DaxType.Text; break;
                case "DATETIME": type = DaxType.Date; break;
                case "BOOLEAN": type = DaxType.Logical; break;
                case "NUMERIC": type = DaxType.Variant; break;
                case "VAL": late = false; break;
                case "EXPR": late = true; break;
                default:
                    throw new DaxException(DaxError.Meaning, $"{hint} says nothing about the parameter {parameter.Name}: a kind (SCALAR, TABLE, COLUMNREF), a type (INT64, STRING) or VAL or EXPR may stand there.",
                        function.Start, function.Length);
            }
        }
        return (kind, type, late ?? false);
    }

    /// <summary>A value of the type a parameter asks for; <see cref="DaxType.Variant"/> stands for a number of any type.</summary>
    static ScalarNode Typed(ScalarNode value, DaxType? type, Syntax at) => type switch
    {
        null => value,
        DaxType.Variant => value.Type.IsNumber() || value.Type is DaxType.Blank or DaxType.Variant ? value
            : value.Type == DaxType.Binary ? throw Wrong("A number is expected here.", at) : ConvertNode.To(value, DaxType.Decimal),
        _ => ConvertNode.To(value, type.Value),
    };

    void Check(Syntax argument, string kind, FunctionSyntax function, ParameterDefinition parameter)
    {
        var name = argument as NameSyntax;
        var fits = kind switch
        {
            "COLUMNREF" => name != null && Find(name) != null,
            "MEASUREREF" => name is { Column: { } measure } && Program.Find(measure) != null && Find(name) == null,
            "TABLEREF" => name is { Column: null } && (Store[name.Table!] != null || Program.Tables.ContainsKey(name.Table!)),
            "ANYREF" => name != null,
            "CALENDARREF" => false,
            _ => true,
        };
        if (!fits)
            throw Wrong($"{function.Name} needs the name of a {kind.ToLowerInvariant()[..^3]} for {parameter.Name}.", argument);
    }

    /// <summary>A formula with parts in the place of names.</summary>
    static Syntax Replaced(Syntax syntax, Dictionary<string, Syntax> by)
    {
        if (by.Count == 0)
            return syntax;
        Run.EnoughStack();
        switch (syntax)
        {
            case NameSyntax { Column: null, Quoted: false } name when by.TryGetValue(name.Table!, out var other):
                return other;
            case CallSyntax call:
                return new CallSyntax(call.Start, call.End, call.Name, call.NameLength, Array.ConvertAll(call.Arguments, a => a == null ? null : Replaced(a, by)));
            case UnarySyntax unary:
                return new UnarySyntax(unary.Start, unary.End, unary.Op, Replaced(unary.Operand, by));
            case ChainSyntax chain:
                return new ChainSyntax(chain.Start, chain.End, Replaced(chain.First, by), Array.ConvertAll(chain.Rest, r => (r.Op, r.At, Replaced(r.Operand, by))));
            case TupleSyntax tuple:
                return new TupleSyntax(tuple.Start, tuple.End, Array.ConvertAll(tuple.Items, i => Replaced(i, by)));
            case RowsSyntax rows:
                return new RowsSyntax(rows.Start, rows.End, Array.ConvertAll(rows.Rows, r => Replaced(r, by)));
            case LetSyntax let:
                {
                    // A variable of the body hides a parameter of its name.
                    var left = new Dictionary<string, Syntax>(by, by.Comparer);
                    var variables = new VariableSyntax[let.Variables.Length];
                    for (var i = 0; i < variables.Length; i++)
                    {
                        var own = let.Variables[i];
                        variables[i] = new VariableSyntax(own.Start, own.End, own.Name, own.NameStart, Replaced(own.Value, left));
                        left.Remove(own.Name);
                    }
                    return new LetSyntax(let.Start, let.End, variables, Replaced(let.Body, left));
                }
            default:
                return syntax;
        }
    }
}
