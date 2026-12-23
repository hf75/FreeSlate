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

    public static Tree Invocation(MReference function, MReference[] arguments) =>
        new(new MRecord(Invocations, MText.Of("Invocation"), Of(function), MList.Of([.. arguments.Select(Of)])));
}
