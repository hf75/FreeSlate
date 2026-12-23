using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// The logical functions. IF, CHOOSE and their like calculate only the argument they choose, so they are given their
// arguments as written; given several conditions at once, they choose place by place.
static partial class Functions
{
    static void RegisterLogical()
    {
        SetForm("IF", If);
        SetForm("IFS", Ifs);
        SetForm("CHOOSE", Choose);
        SetForm("SWITCH", Switch);
        SetForm("IFERROR", static (e, node, state, single) => IfError(e, node, state, single, onlyNotAvailable: false));
        SetForm("IFNA", static (e, node, state, single) => IfError(e, node, state, single, onlyNotAvailable: true));
        SetForm("LET", Let);
        SetForm("LAMBDA", MakeLambda);
        SetForm("SINGLE", static (e, node, state, _) => node.Arguments.Length == 1 ? e.Single(node.Arguments[0], state) : Value.BadValue);
        SetForm("ANCHORARRAY", static (e, node, state, _) => node.Arguments.Length == 1 ? e.Spilled(node.Arguments[0], state) : Value.BadValue);
        SetForm("ISOMITTED", static (e, node, state, _) =>
            node.Arguments.Length == 1 ? Value.Of(e.Operand(node.Arguments[0], 'R', state).IsMissing) : Value.BadValue);
        Set("AND", static (ref Args a) => Truths(ref a) is var (trues, falses) ? Value.Of(falses == 0) : a.Failure);
        Set("OR", static (ref Args a) => Truths(ref a) is var (trues, falses) ? Value.Of(trues > 0) : a.Failure);
        Set("XOR", static (ref Args a) => Truths(ref a) is var (trues, falses) ? Value.Of((trues & 1) != 0) : a.Failure);
        Set("NOT", static (ref Args a) => !a.Bool(0));
        Set("TRUE", static (ref Args a) => Value.True);
        Set("FALSE", static (ref Args a) => Value.False);
    }

    /// <summary>An argument IF or CHOOSE gives back: as it is, a reference still a reference; an argument left empty is an empty value.</summary>
    static Value Branch(Evaluator e, Node node, State state, bool rootSlot)
    {
        var value = e.Operand(node, 'R', state, rootSlot);
        // The cells of several sheets are nothing IF can give back.
        if (value.IsReference && value.Reference.LastSheet != null)
            return Value.BadValue;
        return value.IsMissing ? Value.Empty : value;
    }

    /// <summary>
    /// IF(condition, then, else). With one condition only the chosen argument is calculated and given back as it is
    /// (a range stays a range). With an array of conditions the result is an array chosen place by place; but where
    /// the result is cut to one value anyway (an older formula's cell), the first condition alone decides.
    /// </summary>
    static Value If(Evaluator e, FunctionNode node, State state, bool single)
    {
        var written = node.Arguments;
        if (written.Length is < 2 or > 3)
            return Value.BadValue;
        var rootSlot = e.IsRoot(node);
        var condition = e.Operand(written[0], 'T', state, rootSlot);
        if (condition.IsArray && single)
            condition = e.One(condition);
        if (!condition.IsArray)
        {
            if (!e.ToLogical(condition, out var truth, out var failure))
                return failure;
            return truth ? Branch(e, written[1], state, rootSlot) : written.Length > 2 ? Branch(e, written[2], state, rootSlot) : Value.False;
        }
        var (anyTrue, anyFalse) = Mixture(e, condition.Array);
        Span<Value> operands =
        [
            condition,
            anyTrue ? e.Spreadable(Branch(e, written[1], state, rootSlot)) : Value.Empty,
            !anyFalse ? Value.Empty : written.Length > 2 ? e.Spreadable(Branch(e, written[2], state, rootSlot)) : Value.False,
        ];
        var nothing = 0;
        return e.Broadcast(operands, ref nothing, static (Evaluator e, ref int _, ReadOnlySpan<Value> items) =>
            !e.ToLogical(items[0], out var truth, out var failure) ? failure : truth ? items[1] : items[2]);
    }

    /// <summary>Whether an array of conditions has true ones and false ones (what cannot be read as a condition counts as both).</summary>
    static (bool True, bool False) Mixture(Evaluator e, ArrayValue conditions)
    {
        var (anyTrue, anyFalse) = (false, false);
        foreach (ref readonly var item in conditions.Held)
            Count(e, item, ref anyTrue, ref anyFalse);
        if (!conditions.IsDense)
            Count(e, conditions.Rest, ref anyTrue, ref anyFalse);
        return (anyTrue, anyFalse);

        static void Count(Evaluator e, in Value item, ref bool anyTrue, ref bool anyFalse)
        {
            if (!e.ToLogical(item, out var truth, out _))
                return;
            if (truth)
                anyTrue = true;
            else
                anyFalse = true;
        }
    }

    /// <summary>IFERROR(value, otherwise) and IFNA: the value, or the second argument where the value is an error (for IFNA: #N/A).</summary>
    static Value IfError(Evaluator e, FunctionNode node, State state, bool single, bool onlyNotAvailable)
    {
        var written = node.Arguments;
        if (written.Length != 2)
            return Value.BadValue;
        var rootSlot = e.IsRoot(node);
        var value = e.Operand(written[0], 'T', state, rootSlot);
        // Where the result is cut to one value anyway, the first of several values decides.
        if (value.IsArray && single)
            value = e.One(value);
        if (!value.IsArray)
        {
            if (value.IsError && (!onlyNotAvailable || value.Error == CellError.NotAvailable))
                return Branch(e, written[1], state, rootSlot);
            return value.IsMissing ? Value.Empty : value;
        }
        var array = value.Array;
        var failed = !array.IsDense && Caught(array.Rest, onlyNotAvailable);
        foreach (ref readonly var item in array.Held)
        {
            if (failed)
                break;
            failed = Caught(item, onlyNotAvailable);
        }
        if (!failed)
            return value;
        Span<Value> operands = [value, e.Spreadable(Branch(e, written[1], state, rootSlot))];
        return e.Broadcast(operands, ref onlyNotAvailable, static (Evaluator _, ref bool only, ReadOnlySpan<Value> items) =>
            Caught(items[0], only) ? items[1] : items[0]);

        static bool Caught(in Value item, bool onlyNotAvailable) => item.IsError && (!onlyNotAvailable || item.Error == CellError.NotAvailable);
    }

    /// <summary>CHOOSE(number, first, second, …): the argument of that number, as it is.</summary>
    static Value Choose(Evaluator e, FunctionNode node, State state, bool single)
    {
        var written = node.Arguments;
        if (written.Length < 2)
            return Value.BadValue;
        var rootSlot = e.IsRoot(node);
        var index = e.Operand(written[0], 'T', state, rootSlot);
        if (index.IsArray && single)
            index = e.One(index);
        if (!index.IsArray)
        {
            if (!e.ToNumber(index, out var number, out var failure))
                return failure;
            var chosen = Evaluator.Whole(number);
            return chosen < 1 || chosen >= written.Length ? Value.BadValue : Branch(e, written[chosen], state, rootSlot);
        }
        var operands = new Value[written.Length];
        operands[0] = index;
        for (var i = 1; i < written.Length; i++)
            operands[i] = e.Spreadable(Branch(e, written[i], state, rootSlot));
        var nothing = 0;
        return e.Broadcast(operands, ref nothing, static (Evaluator e, ref int _, ReadOnlySpan<Value> items) =>
        {
            if (!e.ToNumber(items[0], out var number, out var failure))
                return failure;
            var chosen = Evaluator.Whole(number);
            return chosen < 1 || chosen >= items.Length ? Value.BadValue : items[chosen];
        });
    }

    /// <summary>IFS(condition, value, condition, value, …): the value after the first condition that is true; #N/A where none is.</summary>
    static Value Ifs(Evaluator e, FunctionNode node, State state, bool single)
    {
        var written = node.Arguments;
        if (written.Length < 2 || (written.Length & 1) != 0)
            return Value.NA;
        var rootSlot = e.IsRoot(node);
        for (var i = 0; i < written.Length; i += 2)
        {
            var condition = e.Operand(written[i], 'T', state, rootSlot);
            if (condition.IsArray && single)
                condition = e.One(condition);
            if (condition.IsArray)
            {
                // Conditions for many places: the pairs from here on are chosen from place by place (the ones before were all false).
                var operands = new Value[written.Length - i];
                operands[0] = condition;
                for (var k = 1; k < operands.Length; k++)
                    operands[k] = (k & 1) == 0 ? e.Operand(written[i + k], 'T', state, rootSlot) : e.Spreadable(Branch(e, written[i + k], state, rootSlot));
                var nothing = 0;
                return e.Broadcast(operands, ref nothing, static (Evaluator e, ref int _, ReadOnlySpan<Value> items) =>
                {
                    for (var k = 0; k < items.Length; k += 2)
                    {
                        if (!e.ToLogical(items[k], out var truth, out var failure))
                            return failure;
                        if (truth)
                            return items[k + 1];
                    }
                    return Value.NA;
                });
            }
            if (!e.ToLogical(condition, out var chosen, out var bad))
                return bad;
            if (chosen)
                return Branch(e, written[i + 1], state, rootSlot);
        }
        return Value.NA;
    }

    /// <summary>SWITCH(value, case, result, case, result, …, otherwise): the result after the first case equal to the value.</summary>
    static Value Switch(Evaluator e, FunctionNode node, State state, bool single)
    {
        var written = node.Arguments;
        if (written.Length < 3)
            return Value.BadValue;
        var rootSlot = e.IsRoot(node);
        var value = e.Operand(written[0], 'T', state, rootSlot);
        if (value.IsArray && single)
            value = e.One(value);
        var cases = (written.Length - 1) / 2;
        var fallback = (written.Length & 1) == 0 ? written[^1] : null;
        if (!value.IsArray)
        {
            if (value.IsError)
                return value;
            // A number that counts as nothing is zero here, as the value and as a case (measured: SWITCH(EXP(-740),0,"zero") finds its case).
            if (value.Kind == Kind.Number && Arithmetic.IsNothing(value.Number))
                value = Value.Zero;
            var plain = true;
            for (var i = 0; i < cases && plain; i++)
            {
                var candidate = e.Operand(written[1 + 2 * i], 'T', state, rootSlot);
                if (candidate.IsArray)
                {
                    plain = false;
                    break;
                }
                if (candidate.IsError)
                    return candidate;
                if (candidate.Kind == Kind.Number && Arithmetic.IsNothing(candidate.Number))
                    candidate = Value.Zero;
                if (e.Same(value, candidate))
                    return Branch(e, written[2 + 2 * i], state, rootSlot);
            }
            if (plain)
                return fallback != null ? Branch(e, fallback, state, rootSlot) : Value.NA;
        }
        // Place by place: every case and result is needed.
        var operands = new Value[written.Length + (fallback == null ? 1 : 0)];
        operands[0] = value;
        for (var i = 0; i < cases; i++)
        {
            operands[1 + 2 * i] = e.Operand(written[1 + 2 * i], 'T', state, rootSlot);
            operands[2 + 2 * i] = e.Spreadable(Branch(e, written[2 + 2 * i], state, rootSlot));
        }
        operands[^1] = fallback != null ? e.Spreadable(Branch(e, fallback, state, rootSlot)) : Value.NA;
        var none = 0;
        return e.Broadcast(operands, ref none, static (Evaluator e, ref int _, ReadOnlySpan<Value> items) =>
        {
            if (items[0].IsError)
                return items[0];
            for (var k = 1; k + 1 < items.Length; k += 2)
            {
                if (items[k].IsError)
                    return items[k];
                if (e.Same(items[0], items[k]))
                    return items[k + 1];
            }
            return items[^1];
        });
    }

    /// <summary>LET(name, value, name, value, …, calculation): the calculation's result with the names standing for their values.</summary>
    static Value Let(Evaluator e, FunctionNode node, State state, bool single)
    {
        var written = node.Arguments;
        if (written.Length < 3 || (written.Length & 1) == 0)
            return Value.BadValue;
        var before = e.Names;
        try
        {
            // A name like a cell's makes every cell's reference of the calculation a name, from its start on.
            for (var i = 0; i + 1 < written.Length; i += 2)
            {
                if (written[i] is RefNode)
                {
                    e.Push(Evaluator.CellMark.ToString(), Value.Empty);
                    break;
                }
            }
            for (var i = 0; i + 1 < written.Length; i += 2)
            {
                // A name's value is calculated with the names before it in reach. A cell's reference gives a name too.
                var name = written[i] switch
                {
                    NameNode { Sheet: null } plain => Evaluator.Parameter(plain.Name),
                    RefNode { Sheet: null, Kind: RefKind.Cell } cell => e.CellName(cell),
                    _ => null,
                };
                if (name == null)
                    return Value.BadValue;
                e.Push(name, e.Operand(written[i + 1], 'R', state));
            }
            return e.Eval(written[^1], state, single);
        }
        finally
        {
            e.Pop(before);
        }
    }

    /// <summary>LAMBDA(parameter, …, calculation): a function, to be called with values for its parameters.</summary>
    static Value MakeLambda(Evaluator e, FunctionNode node, State state, bool single)
    {
        var written = node.Arguments;
        if (written.Length < 1)
            return Value.BadValue;
        var parameters = new string[written.Length - 1];
        var required = parameters.Length;
        for (var i = 0; i < parameters.Length; i++)
        {
            // A parameter that may be left out is written in brackets; files give it a prefix of its own instead.
            var (name, optional) = written[i] switch
            {
                NameNode { Sheet: null } plain when plain.Name.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase)
                    => (CellRef.TryParse(plain.Name.AsSpan(6), out var at) ? Evaluator.CellName(at.Row, at.Column) : plain.Name[6..], true),
                NameNode { Sheet: null } plain => (Evaluator.Parameter(plain.Name), false),
                RefNode { Sheet: null, Kind: RefKind.Cell } cell => (e.CellName(cell), false),
                TableRefNode { Table: null or "" } typed when typed.Specifier is ['[', .. var inner, ']'] && inner.Length > 0 && inner.AsSpan().IndexOfAny(" []#@,") < 0
                    => (CellRef.TryParse(inner, out var cell) ? Evaluator.CellName(cell.Row, cell.Column) : inner, true),
                _ => (null, false),
            };
            // Those that may be left out come last, and no name comes twice (Excel takes no other).
            if (name == null || !optional && required < i || System.Array.FindIndex(parameters, 0, i, p => string.Equals(p, name, StringComparison.OrdinalIgnoreCase)) >= 0)
                return Value.BadValue;
            if (optional && required > i)
                required = i;
            parameters[i] = name;
        }
        return Value.Of(new Lambda(parameters, required, written[^1], e.Names));
    }

    /// <summary>
    /// How many true and false values AND, OR and XOR are given. A logical value, a number, and a text that is the
    /// word for TRUE or FALSE count where written as an argument; in ranges and arrays only logical values and
    /// numbers count. Null (and the arguments failed) for an error value, and where nothing counts at all.
    /// </summary>
    static (int True, int False)? Truths(ref Args a)
    {
        var tally = new TruthTally { Culture = a.E.Culture };
        for (var i = 0; i < a.Count; i++)
        {
            ref readonly var value = ref a[i];
            switch (value.Kind)
            {
                case Kind.Logical:
                case Kind.Number:
                    tally.Add(!Arithmetic.IsNothing(value.Number));
                    break;
                case Kind.Missing:
                    tally.Add(false);
                    break;
                case Kind.Text:
                    if (a.E.Lotus)
                        tally.Add(false);
                    else if (string.Equals(value.Text, tally.Culture.TrueText, StringComparison.OrdinalIgnoreCase))
                        tally.Add(true);
                    else if (string.Equals(value.Text, tally.Culture.FalseText, StringComparison.OrdinalIgnoreCase))
                        tally.Add(false);
                    break;
                case Kind.Error:
                    a.Fail(value);
                    return null;
                case Kind.Reference:
                    if (!a.E.Scan(value.Reference, ref tally, static (ref TruthTally t, in Value cell) => t.Cell(cell)))
                    {
                        a.Fail(tally.Failure);
                        return null;
                    }
                    break;
                case Kind.Array:
                    {
                        var array = value.Array;
                        // Ranges among the items of an array are nothing to AND (measured: #N/A).
                        if (array.HasReferences)
                        {
                            a.Fail(CellError.NotAvailable);
                            return null;
                        }
                        foreach (ref readonly var item in array.Held)
                        {
                            if (tally.Cell(item))
                                continue;
                            a.Fail(tally.Failure);
                            return null;
                        }
                        if (!array.IsDense && !tally.Cell(array.Rest))
                        {
                            a.Fail(tally.Failure);
                            return null;
                        }
                        break;
                    }
                case Kind.Lambda:
                    a.Fail(CellError.Value);
                    return null;
            }
        }
        if (tally.True + tally.False == 0)
        {
            a.Fail(CellError.Value);
            return null;
        }
        return (tally.True, tally.False);
    }

    struct TruthTally
    {
        public Culture Culture;
        public int True, False;
        public Value Failure;

        public void Add(bool truth)
        {
            if (truth)
                True++;
            else
                False++;
        }

        /// <summary>A value from a range or an array; false for an error value.</summary>
        public bool Cell(in Value cell)
        {
            switch (cell.Kind)
            {
                case Kind.Logical:
                case Kind.Number:
                    Add(!Arithmetic.IsNothing(cell.Number));
                    return true;
                case Kind.Error:
                    Failure = cell;
                    return false;
                default:
                    return true;
            }
        }
    }
}
