namespace FreeSlate.Mashup;

/// <summary>The order lists and tables are sorted in: over all kinds, null first.</summary>
static class Order
{
    /// <summary>Less than, equal to or greater than zero as a stands before b, beside it or behind it.</summary>
    public static int Compare(MValue a, MValue b)
    {
        if (a.Kind != b.Kind)
            return Rank(a.Kind).CompareTo(Rank(b.Kind));
        return a.IsNull ? 0 : MOperators.IsOrdered(a.Kind) ? MOperators.CompareLike(a, b) : throw MException.Operator("<", a, b);
    }

    static int Rank(MKind kind) => (int)kind;
}
