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
    /// The sum of items as <c>List.Sum</c> makes it, the product as <c>List.Product</c>: null where all are null, else
    /// those are left out, which 0 or 1 does. Nulls that are known are not told of, and with a number that is known it
    /// cannot be null; known neighbours are reckoned up first (all measured: _, 1, 2 makes _ + 3; 1, _, 2 is not put together).
    /// </summary>
    /// <param name="items">The items.</param>
    /// <param name="isProduct">Whether they are multiplied.</param>
    /// <param name="call">What makes a call of two pieces, where a precision is given (measured: with null too).</param>
    public static MReference Reckoned(MReference[] items, bool isProduct, Func<MReference, MReference, MReference>? call)
    {
        items = Array.FindAll(items, i => i is not MNull);
        if (items.Length == 0)
            return MNull.Value;
        var pieces = Merged(items.Select(i => i is MValue ? i : If(Binary("Equals", i, MNull.Value), MNumber.Of(isProduct ? 1 : 0), i)), isProduct ? MOperators.Multiply : MOperators.Add);
        var all = pieces.Aggregate((a, b) => call != null ? call(a, b) : Binary(isProduct ? "Multiply" : "Add", a, b));
        return Array.Exists(items, i => i is MValue) ? all
            : If(items.Select(i => (MReference)Binary("Equals", i, MNull.Value)).Aggregate((a, b) => Binary("And", a, b)), MNull.Value, all);
    }

    /// <summary>
    /// Texts in a row as <c>Text.Combine</c> puts them together, the last two first. Nothing stands for null, and a
    /// separator behind a text only where another follows (measured with "a", _, _ and a comma: behind "a" it stands where
    /// one of the two is there, behind the first of them where both are).
    /// </summary>
    public static MReference Joined(MReference[] items, MText? separator)
    {
        var pieces = new List<MReference>();
        MReference follows = MLogical.Of(false);
        for (var i = items.Length - 1; i >= 0; i--)
        {
            var isThere = items[i] is MValue known ? MLogical.Of(!known.IsNull) : (MReference)Binary("NotEquals", items[i], MNull.Value);
            if (separator != null && Junction("And", isThere, follows, false) is var needed and not MLogical { IsTrue: false })
                pieces.Insert(0, Where(needed, separator));
            pieces.Insert(0, Where(isThere, items[i]));
            follows = Junction("Or", isThere, follows, true);
        }
        return pieces.Count == 0 ? MText.Of("") : Enumerable.Reverse(Merged(pieces, MOperators.Combine)).Aggregate((all, piece) => Binary("Concatenate", piece, all));

        static MReference Where(MReference condition, MReference piece) => condition is MLogical { IsTrue: var known } ? known ? piece : MText.Of("") : If(condition, piece, MText.Of(""));

        // What is known is not told of: it settles the matter or leaves it to the other.
        static MReference Junction(string op, MReference left, MReference right, bool settles) =>
            left is MLogical { IsTrue: var a } ? a == settles ? left : right : right is MLogical { IsTrue: var b } ? b == settles ? right : left : Binary(op, left, right);
    }

    /// <summary>Pieces in a row, with known neighbours put together where that is possible.</summary>
    static List<MReference> Merged(IEnumerable<MReference> pieces, Func<MValue, MValue, MValue> operation)
    {
        var merged = new List<MReference>();
        foreach (var piece in pieces)
        {
            if (piece is MValue next && merged is [.., MValue last] && Worked(() => operation(last, next)) is { } both)
                merged[^1] = both;
            else
                merged.Add(piece);
        }
        return merged;
    }

    public static Tree Invocation(MReference function, MReference[] arguments) =>
        new(new MRecord(Invocations, MText.Of("Invocation"), Of(function), MList.Of([.. arguments.Select(Of)])));
}
