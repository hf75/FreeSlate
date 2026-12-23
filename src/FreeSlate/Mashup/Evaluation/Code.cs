namespace FreeSlate.Mashup;

/// <summary>The values of the names an expression sees: those of a function's parameters, of the steps of a let, of the fields of a record.</summary>
sealed class Frame(Frame? parent, MReference[] slots)
{
    public readonly Frame? Parent = parent;
    public readonly MReference[] Slots = slots;
}

/// <summary>
/// An expression made ready to be worked out: names are places in frames, types are values, and what is always the same
/// was worked out already.
/// </summary>
abstract class Code
{
    public abstract MValue Evaluate(Frame? frame);

    /// <summary>What will give the value when somebody asks; nothing is worked out now unless that takes no work.</summary>
    public virtual MReference Refer(Frame? frame) => new Later(this, frame);

    /// <summary>The value of an expression that has the same one always; null for others.</summary>
    public virtual MValue? Constant => null;

    /// <summary>What its text says of it, for whoever wants to know what a function looks at without calling it.</summary>
    public virtual Meaning Read(Reading reading) => Meaning.Unknown;

    /// <summary>Two conditions both of which have to be met for this one to be; null for others.</summary>
    public virtual (Code Left, Code Right)? Both => null;

    /// <summary>
    /// What <c>ItemExpression.From</c> tells of the expression: its value where that does not depend on the argument of
    /// the function, else a <see cref="Tree"/>; null where there are no words for it.
    /// </summary>
    public virtual MReference? Describe(Frame? frame) => Sees(frame, 0) ? null : Tree.Worked(() => Evaluate(frame));

    /// <summary>Whether the expression, standing so many frames further in, mentions something in a frame that is only described.</summary>
    public virtual bool Sees(Frame? frame, int inner) => false;

    sealed class Later(Code code, Frame? frame) : MDelayed
    {
        Code? code = code;
        Frame? frame = frame;

        protected override MValue Work() => code!.Evaluate(frame);

        protected override void Forget() => (code, frame) = (null, null);
    }
}

sealed class ConstantCode(MValue value) : Code
{
    public override MValue Evaluate(Frame? frame) => value;
    public override MReference Refer(Frame? frame) => value;
    public override MValue Constant => value;
    public override Meaning Read(Reading reading) => Meaning.Fixed;
    public override MReference Describe(Frame? frame) => value;
}

/// <summary>A value the outside gives by a name, worked out when it is needed.</summary>
sealed class GivenCode(MReference reference) : Code
{
    public override MValue Evaluate(Frame? frame) => reference.Value;
    public override MReference Refer(Frame? frame) => reference;
    public override Meaning Read(Reading reading) => Meaning.Fixed;
    public override MReference Describe(Frame? frame) => reference.Value;
}

/// <summary>A name: a place in the frame so many steps out.</summary>
sealed class NameCode(string name) : Code
{
    public int Depth;
    public int Slot;

    public override MValue Evaluate(Frame? frame)
    {
        for (var i = Depth; i > 0; i--)
            frame = frame!.Parent;
        return frame!.Slots[Slot].Value;
    }

    public override MReference Refer(Frame? frame)
    {
        var at = frame;
        for (var i = Depth; i > 0; i--)
            at = at!.Parent;
        // A step that is still to come: the frame is being filled.
        return at!.Slots[Slot] ?? base.Refer(frame);
    }

    public override Meaning Read(Reading reading) => reading.Name(Depth, Slot);

    /// <summary>What stands for the name; one whose value is an error is told as a field of a record that has it (measured).</summary>
    public override MReference Describe(Frame? frame) =>
        Refer(frame) is var piece && piece is Tree ? piece : (MReference?)Tree.Worked(() => piece.Value) ?? Tree.Field(new MRecord(MKeys.Of(name), piece), name);

    public override bool Sees(Frame? frame, int inner)
    {
        for (var i = Depth - inner; i > 0; i--)
            frame = frame!.Parent;
        return Depth >= inner && frame!.Slots[Slot] is Tree;
    }
}

/// <summary>Steps or fields that see each other: a frame of their own, then the result.</summary>
sealed class LetCode(Code[] steps, Code result) : Code
{
    public override MValue Evaluate(Frame? frame)
    {
        var slots = new MReference[steps.Length];
        var inner = new Frame(frame, slots);
        for (var i = 0; i < steps.Length; i++)
            slots[i] = steps[i].Refer(inner);
        return result.Evaluate(inner);
    }

    // Excel does not look into it unless nothing in it depends on the argument (measured).
    public override Meaning Read(Reading reading) => reading.IsFixed(steps, result) ? Meaning.Fixed : Meaning.Unknown;

    /// <summary>
    /// Steps have words only where each is known on its own and the result is one of them or known as well (measured: let
    /// x = 1 + 1, y = 2 in x is told; x + 1 as the result is not, nor y = x or y = 1 + "a" as another step).
    /// </summary>
    public override MReference? Describe(Frame? frame)
    {
        // A tree in the place of every step tells who looks at one.
        var slots = new MReference[steps.Length];
        Array.Fill(slots, Tree.Item);
        var inner = new Frame(frame, slots);
        var values = new MValue[steps.Length];
        for (var i = 0; i < steps.Length; i++)
        {
            if (steps[i].Sees(inner, 0) || steps[i].Describe(inner) is not MValue value)
                return null;
            values[i] = value;
        }
        return result is NameCode { Depth: 0 } name ? values[name.Slot] : result.Sees(inner, 0) ? null : result.Describe(inner) as MValue;
    }

    public override bool Sees(Frame? frame, int inner) => result.Sees(frame, inner + 1) || Array.Exists(steps, s => s.Sees(frame, inner + 1));
}

sealed class RecordCode(MKeys names, Code[] fields) : Code
{
    /// <summary>Whether a field names another, so that they need a frame.</summary>
    public bool SeesItself;

    public override MValue Evaluate(Frame? frame)
    {
        var slots = new MReference[fields.Length];
        if (SeesItself)
            frame = new Frame(frame, slots);
        for (var i = 0; i < fields.Length; i++)
            slots[i] = fields[i].Refer(frame);
        return new MRecord(names, slots, null);
    }

    public override Meaning Read(Reading reading) =>
        (SeesItself ? reading.IsFixed(fields, null) : reading.Read(fields) == Meaning.Fixed) ? Meaning.Fixed : Meaning.Unknown;

    public override bool Sees(Frame? frame, int inner) => Array.Exists(fields, f => f.Sees(frame, SeesItself ? inner + 1 : inner));
}

sealed class ListCode(Code[] items) : Code
{
    /// <summary>What <c>ItemExpression.From</c> tells of each item; null where there are no words for one.</summary>
    public MReference[]? DescribeItems(Frame? frame)
    {
        var pieces = new MReference[items.Length];
        for (var i = 0; i < pieces.Length; i++)
        {
            if (items[i].Describe(frame) is not { } piece)
                return null;
            pieces[i] = piece;
        }
        return pieces;
    }

    public override MValue Evaluate(Frame? frame)
    {
        var values = new MReference[items.Length];
        for (var i = 0; i < items.Length; i++)
            values[i] = items[i].Refer(frame);
        return MList.Of(values);
    }

    public override Meaning Read(Reading reading) => reading.Read(items) == Meaning.Fixed ? Meaning.Fixed : Meaning.Unknown;

    public Code[] Items => items;

    public override bool Sees(Frame? frame, int inner) => Array.Exists(items, i => i.Sees(frame, inner));
}

/// <summary>A list with runs in it: {1, 5..9}.</summary>
sealed class RunsCode(MashupEngine engine, (Code From, Code? To)[] items) : Code
{
    public override MValue Evaluate(Frame? frame)
    {
        if (items.Length == 1)
            return Run(frame, 0);
        var parts = new MList[items.Length];
        for (var i = 0; i < items.Length; i++)
            parts[i] = items[i].To == null ? MList.Of(items[i].From.Refer(frame)) : Run(frame, i);
        return MList.Stream(() => parts.SelectMany(p => p.Items));
    }

    public override Meaning Read(Reading reading) =>
        Array.TrueForAll(items, i => reading.Read(i.From) == Meaning.Fixed && (i.To == null || reading.Read(i.To) == Meaning.Fixed)) ? Meaning.Fixed : Meaning.Unknown;

    MList Run(Frame? frame, int item)
    {
        var (from, to) = (items[item].From.Evaluate(frame), items[item].To!.Evaluate(frame));
        if (from is MNumber first && to is MNumber last)
        {
            var (start, end) = (Whole(first), Whole(last));
            return MList.Range(start, end - start + 1, engine.Cancellation);
        }
        if (from is MText one && to is MText other)
        {
            var (start, end) = (Character(one), Character(other));
            var characters = new List<MReference>();
            for (var c = start; c <= end; c++)
                characters.Add(MText.Of(((char)c).ToString()));
            return MList.Of([.. characters]);
        }
        throw MException.Operator("..", from, to);
    }

    public override bool Sees(Frame? frame, int inner) => Array.Exists(items, i => i.From.Sees(frame, inner) || i.To?.Sees(frame, inner) == true);

    static int Whole(MNumber number) =>
        number.TryWhole(out var whole) && whole is >= int.MinValue and <= int.MaxValue ? (int)whole : throw MException.Expression("The number is no whole one of 32 bits.", number);

    static int Character(MText text) =>
        text.Text.Length == 1 ? text.Text[0] : throw MException.Expression("A run goes from one character to another.", new MRecord(("Value", text)));
}

sealed class FunctionCode(MashupEngine engine, MFunctionType signature, Code body, bool claimsResult) : Code
{
    public override MValue Evaluate(Frame? frame) => new Closure(engine, signature, body, claimsResult, frame);

    public override MReference Refer(Frame? frame) => Evaluate(frame);

    public MFunctionType Signature => signature;

    public Code Body => body;

    // One that is only handed on is not looked into.
    public override Meaning Read(Reading reading) => reading.Call(this, []) == Meaning.Fixed ? Meaning.Fixed : Meaning.Unknown;

    /// <summary>A function in a function is told as a value, whatever it sees (measured with (x) =&gt; x + _).</summary>
    public override MReference Describe(Frame? frame) => Evaluate(frame);

    public override bool Sees(Frame? frame, int inner) => body.Sees(frame, inner + 1);
}

/// <summary>A function a formula defines, with the names it saw where it was written.</summary>
sealed class Closure(MashupEngine engine, MFunctionType signature, Code body, bool claimsResult, Frame? frame) : MFunction
{
    readonly object identity = new();

    public override MFunctionType Signature => signature;

    internal override object Identity => identity;

    internal override MValue? Constant => body.Constant is { } value && (!claimsResult || signature.Result.Accepts(value)) ? value : null;

    internal override bool IsIdentity => signature.Names.Count == 1 && body is NameCode { Depth: 0, Slot: 0 };

    internal override string? Field => signature is { Required: < 2, Names.Count: > 0 } && body is FieldCode { Target: NameCode { Depth: 0, Slot: 0 }, IsOptional: false } asked ? asked.Name : null;

    internal override Reading? Reads => Reading.Of(body, signature.Names.Count, frame);

    // In the order Excel looks at them: those that lie deeper come later (measured: of "(a and b) and c" c is the first, then a and b).
    internal override IReadOnlyList<MFunction> Conjuncts
    {
        get
        {
            var (open, found) = (new Queue<Code>([body]), new List<MFunction>());
            while (open.TryDequeue(out var next))
            {
                if (next.Both is var (left, right))
                {
                    open.Enqueue(left);
                    open.Enqueue(right);
                }
                else
                {
                    found.Add(new Closure(engine, signature, next, false, frame));
                }
            }
            return found;
        }
    }

    internal Code Body => body;

    internal Frame? Frame => frame;

    public override MValue Invoke(params MValue[] arguments)
    {
        engine.Cancellation.ThrowIfCancellationRequested();
        var inner = new Frame(frame, Checked(arguments));
        var value = DeepStack.IsLow ? DeepStack.Go(() => body.Evaluate(inner), MException.TooDeep) : body.Evaluate(inner);
        if (claimsResult && !signature.Result.Accepts(value))
            throw MException.NotOfType(value, signature.Result);
        return value;
    }

    /// <summary>
    /// What a call with these arguments gives, as <c>ItemExpression.From</c> tells it: the function is told by what it does
    /// with them, unless that is being told already (a function that calls itself). Null where there are no words for it.
    /// </summary>
    public MReference? Describe(MReference[] arguments)
    {
        engine.Cancellation.ThrowIfCancellationRequested();
        if (arguments.Length < signature.Required || arguments.Length > signature.Names.Count || !engine.Described.Add(body))
            return Tree.Invocation(this, arguments);
        try
        {
            var slots = new MReference[signature.Names.Count];
            Array.Fill(slots, MNull.Value);
            arguments.CopyTo(slots, 0);
            for (var i = 0; i < arguments.Length; i++)
            {
                // A claim about an argument is told as a call of what is left of the function with the claim's result (measured).
                if (arguments[i] is MValue value ? !signature.Types[i].Accepts(value) : signature.Types[i].Base != MTypeBase.AnyNonNull || !signature.Types[i].IsNullable)
                    return Claim(Tree.Invocation(Unclaimed(), [.. arguments.Select((a, i) => Claim(a, signature.Types[i]))]), claimsResult ? signature.Result : MType.Any);
            }
            var inner = new Frame(frame, slots);
            var piece = DeepStack.IsLow ? DeepStack.Go(() => body.Describe(inner), MException.TooDeep) : body.Describe(inner);
            return piece == null || !claimsResult ? piece : Claim(piece, signature.Result);
        }
        finally
        {
            engine.Described.Remove(body);
        }
    }

    /// <summary>The function without what it claims of its parameters.</summary>
    Closure Unclaimed() => new(engine, new MFunctionType(signature.Names, [.. signature.Types.Select(_ => MType.Any)], signature.Required, MType.Any), body, false, frame);

    MReference Claim(MReference piece, MType type) => piece is MValue value && type.Accepts(value) || type.Base == MTypeBase.AnyNonNull && type.IsNullable
        ? piece : Tree.Invocation(engine.Named("Value.As")!.Value, [piece, type]);
}

sealed class CallCode(Code function, Code[] arguments) : Code
{
    public override MValue Evaluate(Frame? frame)
    {
        var value = function.Evaluate(frame);
        if (value is not MFunction called)
            throw MException.NotOfType(value, MType.Function);
        var values = new MValue[arguments.Length];
        for (var i = 0; i < values.Length; i++)
            values[i] = arguments[i].Evaluate(frame);
        return called.Invoke(values);
    }

    public override Meaning Read(Reading reading) => reading.Call(function, arguments);

    /// <summary>A call that depends on nothing is worked out; a function of a formula is told by what it does with the arguments, any other by its call.</summary>
    public override MReference? Describe(Frame? frame)
    {
        if (function.Describe(frame) is not { } called)
            return null;
        // Three functions are told by what they do with the items of a list that stands in the formula.
        if (called is LibraryFunction { Name: "List.Sum" or "List.Product" or "Text.Combine" } row && arguments.Length is 1 or 2 && arguments[0] is ListCode list && list.Sees(frame, 0))
        {
            var second = arguments.Length == 2 ? arguments[1].Describe(frame) : MNull.Value;
            if (second == null || list.DescribeItems(frame) is not { } items)
                return null;
            if (row.Name == "Text.Combine")
                return second is MText or MNull ? Tree.Joined(items, second as MText) : null;
            var isProduct = row.Name == "List.Product";
            return Tree.Reckoned(items, isProduct, arguments.Length == 1 ? null : (a, b) => Tree.Invocation(row.Other(isProduct ? "Value.Multiply" : "Value.Add"), [a, b, second]));
        }
        var pieces = new MReference[arguments.Length];
        for (var i = 0; i < pieces.Length; i++)
        {
            if (arguments[i].Describe(frame) is not { } piece)
                return null;
            pieces[i] = piece;
        }
        if (called is MFunction known && Array.TrueForAll(pieces, p => p is MValue) && Tree.Worked(() => known.Invoke([.. pieces.Select(p => p.Value)])) is { } value)
            return value;
        if (called is LibraryFunction { Name: "Record.Field" } && pieces is [Tree record, MText field])
            return Tree.Field(record, field.Text);
        return called is Closure closure ? closure.Describe(pieces) : Tree.Invocation(called, pieces);
    }

    public override bool Sees(Frame? frame, int inner) => function.Sees(frame, inner) || Array.Exists(arguments, a => a.Sees(frame, inner));
}

sealed class IfCode(Code condition, Code then, Code otherwise) : Code
{
    public override MValue? Constant => condition.Constant is MLogical known ? (known.IsTrue ? then : otherwise).Constant : null;

    public override MValue Evaluate(Frame? frame)
    {
        // Rows of "else if" may be long: gone through in a loop.
        var next = Chosen(frame);
        while (next is IfCode other)
            next = other.Chosen(frame);
        return next.Evaluate(frame);
    }

    Code Chosen(Frame? frame) => Truth.Of(condition.Evaluate(frame)) ? then : otherwise;

    public override Meaning Read(Reading reading) => reading.Read(condition, then, otherwise);

    public override MReference? Describe(Frame? frame)
    {
        var test = condition.Describe(frame);
        if (test is MLogical known)
            return (known.IsTrue ? then : otherwise).Describe(frame);
        return test != null && then.Describe(frame) is { } one && otherwise.Describe(frame) is { } other ? Tree.If(test, one, other) : null;
    }

    public override bool Sees(Frame? frame, int inner) => condition.Sees(frame, inner) || then.Sees(frame, inner) || otherwise.Sees(frame, inner);
}

static class Truth
{
    /// <summary>Whether a value that has to be logical is true.</summary>
    public static bool Of(MValue value) => value is MLogical logical ? logical.IsTrue : throw MException.NotOfType(value, MType.Logical);
}

/// <summary>An operator with two operands, of which the left one is worked out first.</summary>
abstract class OperatorCode(Code left) : Code
{
    public sealed override MValue Evaluate(Frame? frame) => Follow(left.Evaluate(frame), frame);

    /// <summary>What the operator makes of a left operand that is there and its right one.</summary>
    public abstract MValue Follow(MValue left, Frame? frame);

    public Code Left => left;

    public abstract Code Right { get; }

    public sealed override Meaning Read(Reading reading) => reading.Read(left, Right);

    /// <summary>What <c>ItemExpression.From</c> calls the operator; null where it has no name for it.</summary>
    protected virtual string? Name => null;

    public sealed override MReference? Describe(Frame? frame) => left.Describe(frame) is { } first ? Follow(first, frame) : null;

    public virtual MReference? Follow(MReference left, Frame? frame)
    {
        if (Right.Describe(frame) is not { } right)
            return null;
        if (left is MValue first && right is MValue && Tree.Worked(() => Follow(first, frame)) is { } value)
            return value;
        return Name == null ? null : Tree.Binary(Name, left, right);
    }

    public sealed override bool Sees(Frame? frame, int inner) => left.Sees(frame, inner) || Right.Sees(frame, inner);
}

/// <summary>Operators in a row, each with what came out before it as its left operand: "a" &amp; "b" &amp; "c". A loop, however long.</summary>
sealed class ChainCode(Code first, OperatorCode[] operators) : Code
{
    public override MValue Evaluate(Frame? frame)
    {
        var value = first.Evaluate(frame);
        foreach (var next in operators)
            value = next.Follow(value, frame);
        return value;
    }

    public override Meaning Read(Reading reading) => reading.Read([first, .. operators.Select(o => o.Right)]);

    /// <summary>The most operators in a row that are looked at one by one.</summary>
    const int MostApart = 64;

    /// <summary>A row of <c>and</c> lies in Excel's hands like a match of tournament: by twos, those by twos again (measured with two to seven).</summary>
    public override (Code Left, Code Right)? Both
    {
        get
        {
            var from = operators.Length;
            while (from > 0 && operators[from - 1] is JunctionCode { Settles: false })
                from--;
            if (from == operators.Length || operators.Length - from > MostApart)
                return null;
            var half = 1;
            while (half * 2 <= operators.Length - from)
                half *= 2;
            return (Chain(first, operators[..(from + half - 1)]), Chain(operators[from + half - 1].Right, operators[(from + half)..]));
        }
    }

    static Code Chain(Code first, OperatorCode[] operators) => operators.Length == 0 ? first : new ChainCode(first, operators);

    public override MReference? Describe(Frame? frame)
    {
        var piece = first.Describe(frame);
        foreach (var next in operators)
        {
            if (piece == null)
                break;
            piece = next.Follow(piece, frame);
        }
        return piece;
    }

    public override bool Sees(Frame? frame, int inner) => first.Sees(frame, inner) || Array.Exists(operators, o => o.Right.Sees(frame, inner));
}

/// <summary>The operators and, or: false and true, once seen, settle the matter whatever stands behind; null leaves it open.</summary>
sealed class JunctionCode(Code left, Code right, bool settles) : OperatorCode(left)
{
    public bool Settles => settles;

    protected override string Name => settles ? "Or" : "And";
    public override Code Right => right;

    public override (Code Left, Code Right)? Both => settles ? null : (Left, right);

    public override MValue Follow(MValue left, Frame? frame)
    {
        if (left is MLogical logical && logical.IsTrue == settles)
            return MLogical.Of(settles);
        if (left is not (MLogical or MNull))
            throw MException.NotOfType(left, MType.Logical);
        var second = right.Evaluate(frame);
        return second switch
        {
            MLogical other when other.IsTrue == settles => MLogical.Of(settles),
            MLogical => left is MNull ? MNull.Value : MLogical.Of(!settles),
            MNull => MNull.Value,
            _ => throw MException.NotOfType(second, MType.Logical),
        };
    }

    public override MReference? Follow(MReference left, Frame? frame) => left is MLogical known && known.IsTrue == settles ? known : base.Follow(left, frame);
}

sealed class CoalesceCode(Code left, Code right) : OperatorCode(left)
{
    protected override string Name => "Coalesce";
    public override Code Right => right;

    public override MValue Follow(MValue left, Frame? frame) => left.IsNull ? right.Evaluate(frame) : left;

    public override MReference? Follow(MReference left, Frame? frame) => left is not MValue known ? base.Follow(left, frame) : known.IsNull ? right.Describe(frame) : known;
}

sealed class BinaryCode(string name, Func<MValue, MValue, MValue> operation, Code left, Code right) : OperatorCode(left)
{
    protected override string Name => name;
    public override Code Right => right;

    public override MValue Follow(MValue left, Frame? frame) => operation(left, right.Evaluate(frame));
}

/// <summary>A value with metadata: those it had, and over them those of the record.</summary>
sealed class MetadataCode(Code value, Code metadata) : OperatorCode(value)
{
    public override Code Right => metadata;

    public override MValue Follow(MValue left, Frame? frame)
    {
        var record = metadata.Evaluate(frame);
        return record is MRecord notes ? left.WithMetadata(left.Metadata.With(notes)) : throw MException.Operator("&", left.Metadata, record);
    }
}

/// <param name="name">What <c>ItemExpression.From</c> calls the operator; null where it has no name for it.</param>
/// <param name="operation">What it does.</param>
/// <param name="operand">What with.</param>
sealed class UnaryCode(string? name, Func<MValue, MValue> operation, Code operand) : Code
{
    public override MValue Evaluate(Frame? frame) => operation(operand.Evaluate(frame));

    public override Meaning Read(Reading reading) => reading.Read([operand]);

    public override MReference? Describe(Frame? frame)
    {
        if (operand.Describe(frame) is not { } piece)
            return null;
        return piece is MValue value && Tree.Worked(() => operation(value)) is { } known ? known : name == null ? null : Tree.Unary(name, piece);
    }

    public override bool Sees(Frame? frame, int inner) => operand.Sees(frame, inner);
}

sealed class FieldCode(Code target, string name, bool optional) : Code
{
    // The names of the record seen last and the field's place in it: rows of a table share their names.
    MKeys? seen;
    int place;

    public override MValue Evaluate(Frame? frame)
    {
        var value = target.Evaluate(frame);
        if (value is not MRecord record)
            return MOperators.Field(value, name, optional);
        var at = place;
        if (!ReferenceEquals(record.Names, seen))
        {
            at = record.Names.IndexOf(name);
            if (at < 0)
                return MOperators.Field(value, name, optional);
            // Two threads never run one formula at once.
            (place, seen) = (at, record.Names);
        }
        return record[at].Value;
    }

    public Code Target => target;

    public string Name => name;

    public bool IsOptional => optional;

    public override Meaning Read(Reading reading) => reading.Field(target, name);

    public override MReference? Describe(Frame? frame)
    {
        if (target.Describe(frame) is not { } piece)
            return null;
        return piece is MValue value && Tree.Worked(() => MOperators.Field(value, name, optional)) is { } known ? known : optional ? null : Tree.Field(piece, name);
    }

    public override bool Sees(Frame? frame, int inner) => target.Sees(frame, inner);
}

sealed class FieldsCode(Code target, MKeys names, bool optional) : Code
{
    public override MValue Evaluate(Frame? frame) => MOperators.Fields(target.Evaluate(frame), names, optional);

    public override Meaning Read(Reading reading) => reading.Read([target]) == Meaning.Fixed ? Meaning.Fixed : Meaning.Unknown;
    public override bool Sees(Frame? frame, int inner) => target.Sees(frame, inner);
}

sealed class ItemCode(Code target, Code selector, bool optional) : Code
{
    public override MValue Evaluate(Frame? frame) => MOperators.Item(target.Evaluate(frame), selector.Evaluate(frame), optional);

    public override Meaning Read(Reading reading) => reading.Read(target, selector);
    public override bool Sees(Frame? frame, int inner) => target.Sees(frame, inner) || selector.Sees(frame, inner);
}

sealed class TestCode(MashupEngine engine, Code value, MType type, bool claim) : Code
{
    public override MValue Evaluate(Frame? frame)
    {
        var tested = value.Evaluate(frame);
        var fits = type.Accepts(tested);
        return !claim ? MLogical.Of(fits) : fits ? tested : throw MException.NotOfType(tested, type);
    }

    public override Meaning Read(Reading reading) => reading.Read([value]);

    /// <summary>Told as calls of Value.Is and Value.As.</summary>
    public override MReference? Describe(Frame? frame)
    {
        if (value.Describe(frame) is not { } piece)
            return null;
        return piece is MValue && Tree.Worked(() => Evaluate(frame)) is { } known ? known : Tree.Invocation(engine.Named(claim ? "Value.As" : "Value.Is")!.Value, [piece, type]);
    }

    public override bool Sees(Frame? frame, int inner) => value.Sees(frame, inner);
}

/// <summary>An error raised: a text is its message, a record says all of it.</summary>
sealed class ErrorCode(Code value) : Code
{
    public override MValue Evaluate(Frame? frame) => throw Errors.Raised(value.Evaluate(frame));

    public override bool Sees(Frame? frame, int inner) => value.Sees(frame, inner);
}

sealed class FailingCode(Func<MException> error) : Code
{
    public override MValue Evaluate(Frame? frame) => throw error();
}

sealed class TryCode(Code value, Code? otherwise, Code? handler) : Code
{
    static readonly MKeys Good = MKeys.Of("HasError", "Value"), Bad = MKeys.Of("HasError", "Error");

    public override MValue Evaluate(Frame? frame)
    {
        MRecord error;
        try
        {
            var result = value.Evaluate(frame);
            return otherwise != null || handler != null ? result : new MRecord(Good, MLogical.False, result);
        }
        catch (MException wrong) when (!wrong.EndsRun)
        {
            error = wrong.Error;
        }
        if (otherwise != null)
            return otherwise.Evaluate(frame);
        if (handler == null)
            return new MRecord(Bad, MLogical.True, error);
        var function = (MFunction)handler.Evaluate(frame);
        return function.Signature.Names.Count == 0 ? function.Invoke() : function.Invoke(error);
    }

    /// <summary>There are no words for try, not even where nothing depends on the argument (measured with try 1).</summary>
    public override MReference? Describe(Frame? frame) => null;

    public override bool Sees(Frame? frame, int inner) => value.Sees(frame, inner) || otherwise?.Sees(frame, inner) == true || handler?.Sees(frame, inner) == true;
}

/// <summary>A type an expression names in the middle of another: type {Int64.Type}.</summary>
sealed class TypeOfCode(Code value) : Code
{
    public override MValue Evaluate(Frame? frame) => value.Evaluate(frame) is var type && type is MType ? type : throw MException.NotOfType(type, MType.TypeType);

    public override Meaning Read(Reading reading) => reading.Read([value]);
    public override bool Sees(Frame? frame, int inner) => value.Sees(frame, inner);
}

/// <summary>A type made of others.</summary>
sealed class TypeCode(Code[] parts, Func<MType[], MType> made) : Code
{
    public override MValue Evaluate(Frame? frame)
    {
        var types = new MType[parts.Length];
        for (var i = 0; i < parts.Length; i++)
            types[i] = (MType)parts[i].Evaluate(frame);
        return made(types);
    }

    public override Meaning Read(Reading reading) => reading.Read(parts);
    public override bool Sees(Frame? frame, int inner) => Array.Exists(parts, p => p.Sees(frame, inner));
}

/// <summary>An expression with many others in it: looks whether the stack still holds them.</summary>
sealed class DeepCode(Code code) : Code
{
    public override MValue Evaluate(Frame? frame) => DeepStack.IsLow ? DeepStack.Go(() => code.Evaluate(frame), MException.TooDeep) : code.Evaluate(frame);

    public override Meaning Read(Reading reading) => reading.Read(code);

    public override (Code Left, Code Right)? Both => code.Both;

    public override MReference? Describe(Frame? frame) => DeepStack.IsLow ? DeepStack.Go(() => code.Describe(frame), MException.TooDeep) : code.Describe(frame);

    public override bool Sees(Frame? frame, int inner) => DeepStack.IsLow ? DeepStack.Go(() => code.Sees(frame, inner), MException.TooDeep) : code.Sees(frame, inner);
}
