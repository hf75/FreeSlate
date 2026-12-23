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
}

/// <summary>A value the outside gives by a name, worked out when it is needed.</summary>
sealed class GivenCode(MReference reference) : Code
{
    public override MValue Evaluate(Frame? frame) => reference.Value;
    public override MReference Refer(Frame? frame) => reference;
}

/// <summary>A name: a place in the frame so many steps out.</summary>
sealed class NameCode : Code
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
}

sealed class ListCode(Code[] items) : Code
{
    public override MValue Evaluate(Frame? frame)
    {
        var values = new MReference[items.Length];
        for (var i = 0; i < items.Length; i++)
            values[i] = items[i].Refer(frame);
        return MList.Of(values);
    }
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

    static int Whole(MNumber number) =>
        number.TryWhole(out var whole) && whole is >= int.MinValue and <= int.MaxValue ? (int)whole : throw MException.Expression("The number is no whole one of 32 bits.", number);

    static int Character(MText text) =>
        text.Text.Length == 1 ? text.Text[0] : throw MException.Expression("A run goes from one character to another.", new MRecord(("Value", text)));
}

sealed class FunctionCode(MashupEngine engine, MFunctionType signature, Code body, bool claimsResult) : Code
{
    public override MValue Evaluate(Frame? frame) => new Closure(engine, signature, body, claimsResult, frame);

    public override MReference Refer(Frame? frame) => Evaluate(frame);
}

/// <summary>A function a formula defines, with the names it saw where it was written.</summary>
sealed class Closure(MashupEngine engine, MFunctionType signature, Code body, bool claimsResult, Frame? frame) : MFunction
{
    readonly object identity = new();

    public override MFunctionType Signature => signature;

    internal override object Identity => identity;

    public override MValue Invoke(params MValue[] arguments)
    {
        engine.Cancellation.ThrowIfCancellationRequested();
        var inner = new Frame(frame, Checked(arguments));
        var value = DeepStack.IsLow ? DeepStack.Go(() => body.Evaluate(inner), MException.TooDeep) : body.Evaluate(inner);
        if (claimsResult && !signature.Result.Accepts(value))
            throw MException.NotOfType(value, signature.Result);
        return value;
    }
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
}

sealed class IfCode(Code condition, Code then, Code otherwise) : Code
{
    public override MValue Evaluate(Frame? frame)
    {
        // Rows of "else if" may be long: gone through in a loop.
        var next = Chosen(frame);
        while (next is IfCode other)
            next = other.Chosen(frame);
        return next.Evaluate(frame);
    }

    Code Chosen(Frame? frame) => Truth.Of(condition.Evaluate(frame)) ? then : otherwise;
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
}

/// <summary>The operators and, or: false and true, once seen, settle the matter whatever stands behind; null leaves it open.</summary>
sealed class JunctionCode(Code left, Code right, bool settles) : OperatorCode(left)
{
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
}

sealed class CoalesceCode(Code left, Code right) : OperatorCode(left)
{
    public override MValue Follow(MValue left, Frame? frame) => left.IsNull ? right.Evaluate(frame) : left;
}

sealed class BinaryCode(Func<MValue, MValue, MValue> operation, Code left, Code right) : OperatorCode(left)
{
    public override MValue Follow(MValue left, Frame? frame) => operation(left, right.Evaluate(frame));
}

/// <summary>A value with metadata: those it had, and over them those of the record.</summary>
sealed class MetadataCode(Code value, Code metadata) : OperatorCode(value)
{
    public override MValue Follow(MValue left, Frame? frame)
    {
        var record = metadata.Evaluate(frame);
        return record is MRecord notes ? left.WithMetadata(left.Metadata.With(notes)) : throw MException.Operator("&", left.Metadata, record);
    }
}

sealed class UnaryCode(Func<MValue, MValue> operation, Code operand) : Code
{
    public override MValue Evaluate(Frame? frame) => operation(operand.Evaluate(frame));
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
}

sealed class FieldsCode(Code target, MKeys names, bool optional) : Code
{
    public override MValue Evaluate(Frame? frame) => MOperators.Fields(target.Evaluate(frame), names, optional);
}

sealed class ItemCode(Code target, Code selector, bool optional) : Code
{
    public override MValue Evaluate(Frame? frame) => MOperators.Item(target.Evaluate(frame), selector.Evaluate(frame), optional);
}

sealed class TestCode(Code value, MType type, bool claim) : Code
{
    public override MValue Evaluate(Frame? frame)
    {
        var tested = value.Evaluate(frame);
        var fits = type.Accepts(tested);
        return !claim ? MLogical.Of(fits) : fits ? tested : throw MException.NotOfType(tested, type);
    }
}

/// <summary>An error raised: a text is its message, a record says all of it.</summary>
sealed class ErrorCode(Code value) : Code
{
    public override MValue Evaluate(Frame? frame) => throw Errors.Raised(value.Evaluate(frame));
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
}

/// <summary>A type an expression names in the middle of another: type {Int64.Type}.</summary>
sealed class TypeOfCode(Code value) : Code
{
    public override MValue Evaluate(Frame? frame) => value.Evaluate(frame) is var type && type is MType ? type : throw MException.NotOfType(type, MType.TypeType);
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
}

/// <summary>An expression with many others in it: looks whether the stack still holds them.</summary>
sealed class DeepCode(Code code) : Code
{
    public override MValue Evaluate(Frame? frame) => DeepStack.IsLow ? DeepStack.Go(() => code.Evaluate(frame), MException.TooDeep) : code.Evaluate(frame);
}
