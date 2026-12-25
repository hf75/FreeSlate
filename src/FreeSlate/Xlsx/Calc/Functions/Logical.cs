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

    /// <summary>
    /// An argument IF or CHOOSE gives back: as it is, a reference still a reference, and one left empty still left empty
    /// (measured: PRODUCT(IF(TRUE,),5) is 5 as PRODUCT(,5) is, EDATE(45000,IF(TRUE,)) #N/A, SORT({3;1;2},,IF(TRUE,)) sorts
    /// upwards).
    /// </summary>
    static Value Branch(Evaluator e, Node node, State state, bool rootSlot)
    {
        var value = e.Operand(node, 'R', state, rootSlot);
        // The cells of several sheets are nothing IF can give back.
        if (value.IsReference && value.Reference.LastSheet != null)
            return Value.BadValue;
        return value;
    }

    /// <summary>
    /// IF(condition, then, else). With one condition only the chosen argument is calculated and given back as it is
    /// (a range stays a range). With an array of conditions the result is an array chosen place by place; but where
    /// the result is cut to one value anyway (an older formula's cell), the first condition alone decides. Chosen place by
    /// place, by any of the functions here, nothing is 0 (measured: IF({1,0},Z99,2)&"|" is "0|" and "2|", and AVERAGE
    /// counts such a 0), where chosen alone it stays what it is.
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
            !e.ToLogical(items[0], out var truth, out var failure) ? failure : Something(truth ? items[1] : items[2]));
    }

    /// <summary>An item chosen for one place of several: nothing is 0 there.</summary>
    static Value Something(in Value item) => item.Kind is Kind.Empty or Kind.Missing ? Value.Zero : item;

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
            return value;
        }
        var array = value.Array;
        var failed = !array.IsDense && Caught(array.Rest, onlyNotAvailable);
        var holes = !array.IsDense && array.Rest.IsEmpty;
        foreach (ref readonly var item in array.Held)
        {
            if (failed)
                break;
            failed = Caught(item, onlyNotAvailable);
            holes |= item.IsEmpty;
        }
        if (!failed && !holes)
            return value;
        // The other argument is calculated only where a value failed; an empty item is 0 either way (measured:
        // IFERROR(Z98:Z99,1)&"|" is "0|" twice).
        Span<Value> operands = [value, failed ? e.Spreadable(Branch(e, written[1], state, rootSlot)) : Value.Zero];
        return e.Broadcast(operands, ref onlyNotAvailable, static (Evaluator _, ref bool only, ReadOnlySpan<Value> items) =>
            Something(Caught(items[0], only) ? items[1] : items[0]));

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
            return chosen < 1 || chosen >= items.Length ? Value.BadValue : Something(items[chosen]);
        });
    }

    /// <summary>
    /// IFS(condition, value, condition, value, …): the value after the first condition that is true; #N/A where none is.
    /// One left empty is 0, to SWITCH too (measured: PRODUCT(IFS(TRUE,),5) is 0 where PRODUCT(IF(TRUE,),5) is 5).
    /// </summary>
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
                            return Something(items[k + 1]);
                    }
                    return Value.NA;
                });
            }
            if (!e.ToLogical(condition, out var chosen, out var bad))
                return bad;
            if (chosen)
                return Written(Branch(e, written[i + 1], state, rootSlot));
        }
        return Value.NA;
    }

    /// <summary>What IFS and SWITCH choose: 0 where it is nothing; an empty cell stays the cell (measured: ISBLANK(IFS(TRUE,Z99)) is TRUE, ISBLANK(IFS(TRUE,+Z99)) FALSE).</summary>
    static Value Written(in Value chosen) => Something(chosen);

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
            value = Plain(value);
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
                if (e.Same(value, Plain(candidate)))
                    return Written(Branch(e, written[2 + 2 * i], state, rootSlot));
            }
            if (plain)
                return fallback != null ? Written(Branch(e, fallback, state, rootSlot)) : Value.NA;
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
                if (e.Same(Plain(items[0]), Plain(items[k])))
                    return Something(items[k + 1]);
            }
            return Something(items[^1]);
        });

        // A number that counts as nothing is zero here, as the value and as a case (measured: SWITCH(EXP(-740),0,"zero")
        // finds its case), and so is nothing at all, which is neither an empty text nor FALSE (measured: SWITCH(Z99,"",1,0,2)
        // is 2, SWITCH("",Z99,1,2) 2).
        static Value Plain(in Value value) =>
            value.Kind is Kind.Empty or Kind.Missing || value.Kind == Kind.Number && Arithmetic.IsNothing(value.Number) ? Value.Zero : value;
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
            for (var i = 0; i + 1 < written.Length; i += 2)
            {
                // A name's value is calculated with the names before it in reach.
                if (written[i] is not NameNode { Sheet: null } name)
                    return Value.BadValue;
                e.Push(Evaluator.Key(name.Name), e.Operand(written[i + 1], 'R', state));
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
                NameNode { Sheet: null } plain => (Evaluator.Key(plain.Name), plain.Name.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase)),
                TableRefNode { Table: null or "" } typed when typed.Specifier is ['[', .. var inner, ']'] && inner.Length > 0 && inner.AsSpan().IndexOfAny(" []#@,") < 0
                    => (inner, true),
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
    /// word for TRUE or FALSE count where written as an argument, and an empty value there is FALSE (measured:
    /// AND(TRUE,+Z99), AND(TRUE,VLOOKUP(…)) of an empty cell); in ranges and arrays only logical values and numbers
    /// count. Null (and the arguments failed) for an error value, and where nothing counts at all.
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
                case Kind.Empty:
                    tally.Add(false);
                    break;
                case Kind.Text:
                    if (a.E.Lotus)
                        tally.Add(false);
                    else if (tally.Culture.IsTrue(value.Text))
                        tally.Add(true);
                    else if (tally.Culture.IsFalse(value.Text))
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
