namespace FreeSlate.Mashup;

/// <summary>
/// The order lists and tables are sorted in. It goes over all kinds that have an order (measured): null, times, dates,
/// moments, moments with a zone, durations, numbers, logical values, texts, bytes.
/// </summary>
static class Order
{
    /// <summary>Less than, equal to or greater than zero as a stands before b, beside it or behind it.</summary>
    public static int Compare(MValue a, MValue b)
    {
        // Only the first is looked at: a number comes before a list, and a list has no place before a number (measured).
        if (!a.IsNull && !MOperators.IsOrdered(a.Kind) || a.Kind == b.Kind && !a.IsNull && !MOperators.IsOrdered(b.Kind))
            throw MException.Operator("<", a, b);
        if (a.Kind != b.Kind)
            return Rank(a.Kind).CompareTo(Rank(b.Kind));
        return a.IsNull ? 0 : MOperators.CompareLike(a, b);
    }

    static int Rank(MKind kind) => kind switch
    {
        MKind.Number => (int)MKind.Duration * 2 + 1,
        MKind.Logical => (int)MKind.Duration * 2 + 2,
        _ => (int)kind * 2 + (kind > MKind.Duration ? 1 : 0),
    };
}
