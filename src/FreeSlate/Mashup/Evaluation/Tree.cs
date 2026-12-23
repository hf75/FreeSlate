namespace FreeSlate.Mashup;

/// <summary>
/// A piece of a function that depends on its argument, as the records tell it that <c>ItemExpression.From</c> gives
/// ([Kind = "Binary", Operator = "Add", …]). While a function is described a tree stands in the place of its argument;
/// what does not depend on it is worked out and told as a constant.
/// </summary>
sealed class Tree(MRecord record) : MReference
{
    static readonly MKeys Constants = MKeys.Of("Kind", "Value"), Unaries = MKeys.Of("Kind", "Operator", "Expression"), Binaries = MKeys.Of("Kind", "Operator", "Left", "Right"),
        Ifs = MKeys.Of("Kind", "Condition", "TrueCase", "FalseCase"), Fields = MKeys.Of("Kind", "MemberName", "Expression"), Invocations = MKeys.Of("Kind", "Function", "Arguments");

    public MRecord Record => record;

    /// <summary>What is only described has no value.</summary>
    public override MValue Value => throw NoCall();

    /// <summary>A value worked out while a function is described; null where that ends in an error: the tree then tells what raises it (measured with 1 + "a").</summary>
    public static MValue? Worked(Func<MValue> work)
    {
        try
        {
            return work();
        }
        catch (MException error) when (!error.EndsRun)
        {
            return null;
        }
    }

    /// <summary>The argument itself: the call of a function that nobody can call.</summary>
    public static Tree Item { get; } = Invocation(MFunction.Of(new MFunctionType(MKeys.Empty, [], 0, MType.Any), _ => throw NoCall()), []);

    static MException NoCall() => MException.Expression("The function stands for the argument of another and cannot be called.", ((MRecord)Item.Record["Function"])["Value"]);

    public static MRecord Of(MReference piece) => piece is Tree tree ? tree.Record : new MRecord(Constants, MText.Of("Constant"), piece.Value);

    public static Tree Unary(string op, MReference operand) => new(new MRecord(Unaries, MText.Of("Unary"), MText.Of(op), Of(operand)));

    public static Tree Binary(string op, MReference left, MReference right) => new(new MRecord(Binaries, MText.Of("Binary"), MText.Of(op), Of(left), Of(right)));

    public static Tree If(MReference condition, MReference then, MReference otherwise) => new(new MRecord(Ifs, MText.Of("If"), Of(condition), Of(then), Of(otherwise)));

    public static Tree Field(MReference target, string name) => new(new MRecord(Fields, MText.Of("FieldAccess"), MText.Of(name), Of(target)));

    /// <summary>
    /// The sum of items as <c>List.Sum</c> makes it: null where all are null, else those are left out (measured with one
    /// item that is known and one that is not, and with two of these).
    /// </summary>
    public static MReference Sum(MReference[] items)
    {
        var (none, sum) = (IsNull(items[0]), Counted(items[0]));
        foreach (var item in items.AsSpan(1))
        {
            none = none is MLogical { IsTrue: false } ? none : Both("And", none, IsNull(item), (a, b) => MLogical.Of(((MLogical)a).IsTrue && ((MLogical)b).IsTrue));
            sum = Both("Add", sum, Counted(item), MOperators.Add);
        }
        return none is MLogical known ? known.IsTrue ? MNull.Value : sum : If(none, MNull.Value, sum);

        static MReference IsNull(MReference item) => item is MValue value ? MLogical.Of(value.IsNull) : (MReference)Binary("Equals", item, MNull.Value);

        static MReference Counted(MReference item) => item is MValue value ? value.IsNull ? MNumber.Of(0) : value : (MReference)If(IsNull(item), MNumber.Of(0), item);
    }

    /// <summary>Texts in a row as <c>Text.Combine</c> puts them together: nothing stands for null.</summary>
    public static MReference Joined(MReference[] items)
    {
        MReference? all = null;
        foreach (var item in items)
        {
            var text = item is MValue value ? value.IsNull ? MText.Of("") : value : (MReference)If(Binary("NotEquals", item, MNull.Value), item, MText.Of(""));
            all = all == null ? text : Both("Concatenate", all, text, MOperators.Combine);
        }
        return all ?? MText.Of("");
    }

    /// <summary>What an operator makes of two pieces; it is worked out where both are known.</summary>
    static MReference Both(string op, MReference left, MReference right, Func<MValue, MValue, MValue> operation) =>
        left is MValue a && right is MValue b && Worked(() => operation(a, b)) is { } value ? value : Binary(op, left, right);

    public static Tree Invocation(MReference function, MReference[] arguments) =>
        new(new MRecord(Invocations, MText.Of("Invocation"), Of(function), MList.Of([.. arguments.Select(Of)])));
}
