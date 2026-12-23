using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>Values as keys: equal as the operator = has it, with hash codes that go with that.</summary>
sealed class ValueEquality : IEqualityComparer<MValue>
{
    public static ValueEquality Default { get; } = new();

    public bool Equals(MValue? a, MValue? b) => MOperators.Equal(a!, b!);

    public int GetHashCode(MValue value) => Hash(value, 0);

    static int Hash(MValue value, int depth)
    {
        switch (value)
        {
            case MNumber number:
                // One number for 0 and -0.
                return number.Double == 0 ? 0 : number.Double.GetHashCode();
            case MText text:
                return string.GetHashCode(text.Text, StringComparison.Ordinal);
            case MNull:
                return 1;
            case MLogical logical:
                return logical.IsTrue ? 2 : 3;
            case MDate date:
                return date.Date.GetHashCode();
            case MTime time:
                return time.SinceMidnight.GetHashCode();
            case MDateTime moment:
                return moment.Moment.GetHashCode();
            case MDateTimeZone moment:
                return moment.Moment.GetHashCode();
            case MDuration duration:
                return duration.Length.GetHashCode();
            case MRecord record when depth < 4:
            {
                // The order of the fields says nothing.
                var sum = record.Count;
                for (var i = 0; i < record.Count; i++)
                    sum += HashCode.Combine(string.GetHashCode(record.Names[i], StringComparison.Ordinal), Hash(record[i].Value, depth + 1));
                return sum;
            }
            case MList list when depth < 4:
            {
                var hash = new HashCode();
                foreach (var item in list.Items.Take(16))
                    hash.Add(Hash(item.Value, depth + 1));
                return hash.ToHashCode();
            }
            default:
                // Equal values of the other kinds have the same number too, only a poor one.
                return (int)value.Kind + 16;
        }
    }
}

/// <summary>Values as keys: equal where a comparer of the library or one of a formula says so.</summary>
sealed class ComparerEquality(MFunction comparer) : IEqualityComparer<MValue>
{
    public bool Equals(MValue? a, MValue? b) => comparer.Invoke(a!, b!) switch
    {
        MNumber order => order.Double == 0,
        MLogical same => same.IsTrue,
        var other => throw MException.NotOfType(other, MType.Number),
    };

    // Of a comparer nothing tells which values it takes for equal before it is asked, but for those of the library.
    public int GetHashCode(MValue value) => value is not MText text ? comparer is LibraryFunction or CultureComparer ? ValueEquality.Default.GetHashCode(value) : 0 : comparer switch
    {
        LibraryFunction { Name: "Comparer.Ordinal" } => string.GetHashCode(text.Text, StringComparison.Ordinal),
        LibraryFunction { Name: "Comparer.OrdinalIgnoreCase" } => string.GetHashCode(text.Text, StringComparison.OrdinalIgnoreCase),
        CultureComparer words => words.Words.GetHashCode(text.Text, words.Options),
        _ => 0,
    };
}

/// <summary>
/// How values are told apart: what an <c>equationCriteria</c> says. It is a function of one parameter, which gives a key
/// for each value, a comparer, which has two, or a list of both.
/// </summary>
sealed class Equation
{
    Equation(MFunction? key, IEqualityComparer<MValue> equality) => (this.key, Equality) = (key, equality);

    readonly MFunction? key;

    /// <summary>What says whether two keys are the same.</summary>
    public IEqualityComparer<MValue> Equality { get; }

    /// <summary>What is compared of a value.</summary>
    public MValue Key(MValue value) => key == null ? value : key.Invoke(value);

    public bool Same(MValue a, MValue b) => Equality.Equals(Key(a), Key(b));

    static readonly Equation Plain = new(null, ValueEquality.Default);

    public static Equation Of(MValue criteria)
    {
        switch (criteria)
        {
            case MNull:
                return Plain;
            case MFunction function:
                return IsComparer(function) ? new Equation(null, new ComparerEquality(function)) : new Equation(function, ValueEquality.Default);
            case MList list:
            {
                var parts = list.ToArray();
                if (parts.Length != 2)
                    throw MException.Expression("A list that says how values are told apart holds a function that gives a key and a comparer.", list);
                return new Equation(Function(parts[0].Value), new ComparerEquality(Function(parts[1].Value)));
            }
            default:
                throw MException.NotOfType(criteria, MType.Function);
        }
    }

    static MFunction Function(MValue value) => value as MFunction ?? throw MException.NotOfType(value, MType.Function);

    /// <summary>A function that takes two values compares them; one that takes one makes a key of it.</summary>
    internal static bool IsComparer(MFunction function) => function.Signature is { Required: 2 } || function.Signature is { Required: < 2, Names.Count: > 1 } && function.Signature.Required == 0;
}

/// <summary>
/// The order of values: what a <c>comparisonCriteria</c> says. It is a direction (<c>Order.Descending</c>), a function of
/// one parameter, which gives a key, one of two, which compares, a list of a key and a direction, or a list of such.
/// </summary>
static class Ordering
{
    public static Comparison<MValue> Of(MValue criteria)
    {
        switch (criteria)
        {
            case MNull:
                return Order.Compare;
            case MNumber:
                return Direction(criteria) ? (a, b) => Order.Compare(b, a) : Order.Compare;
            case MFunction function when Equation.IsComparer(function):
                return (a, b) => Said(function.Invoke(a, b));
            case MFunction key:
                return (a, b) => Order.Compare(key.Invoke(a), key.Invoke(b));
            case MList list:
            {
                var parts = list.Values.ToArray();
                if (parts.Length == 0)
                    throw MException.Expression("The list says nothing about an order.", list);
                if (parts.Any(p => p is MList))
                {
                    var all = parts.Select(Of).ToArray();
                    return (a, b) =>
                    {
                        foreach (var one in all)
                        {
                            if (one(a, b) is var order && order != 0)
                                return order;
                        }
                        return 0;
                    };
                }
                if (parts.Length > 2)
                    throw MException.Expression("An order is a function that gives a key and a direction.", list);
                var first = Of(parts[0]);
                return parts.Length > 1 && Direction(parts[1]) ? (a, b) => first(b, a) : first;
            }
            default:
                throw MException.NotOfType(criteria, MType.Function);
        }
    }

    static bool Direction(MValue value) => Call.Whole(value) switch
    {
        0 => false,
        1 => true,
        _ => throw MException.Expression("The number stands for no order: Order.Ascending and Order.Descending do.", value),
    };

    /// <summary>What a comparer said: a number below, equal to or above zero.</summary>
    static int Said(MValue order) => order is MNumber number ? Math.Sign(number.Double) : throw MException.NotOfType(order, MType.Number);

    /// <summary>
    /// Sorts: what is equal keeps its order. Keys of a function are worked out once for each value where that is all the
    /// criteria need.
    /// </summary>
    public static MReference[] Sorted(MReference[] items, MValue criteria, CancellationToken cancel)
    {
        if (criteria is MFunction key && !Equation.IsComparer(key))
        {
            var keyed = Array.ConvertAll(items, i => (Key: key.Invoke(i.Value), Item: i));
            Merge(keyed, (a, b) => Order.Compare(a.Key, b.Key), cancel);
            return Array.ConvertAll(keyed, k => k.Item);
        }
        var comparison = Of(criteria);
        var sorted = (MReference[])items.Clone();
        Merge(sorted, (a, b) => comparison(a.Value, b.Value), cancel);
        return sorted;
    }

    /// <summary>
    /// Sorts an array by merging runs, each twice as long as those before. A comparison may be any function a formula
    /// gives: errors it raises pass through, and one that contradicts itself ends all the same.
    /// </summary>
    public static void Merge<T>(T[] items, Comparison<T> compare, CancellationToken cancel)
    {
        var (from, to) = (items, new T[items.Length]);
        for (long run = 1; run < items.Length; run *= 2)
        {
            cancel.ThrowIfCancellationRequested();
            for (long start = 0; start < items.Length; start += 2 * run)
            {
                var (left, right) = ((int)start, (int)Math.Min(start + run, items.Length));
                var (middle, end) = (right, (int)Math.Min(start + 2 * run, items.Length));
                // Two runs that are in order already are taken as they are.
                if (right < end && compare(from[middle - 1], from[right]) <= 0)
                {
                    Array.Copy(from, left, to, left, end - left);
                    continue;
                }
                for (var i = left; i < end; i++)
                    to[i] = right >= end || left < middle && compare(from[left], from[right]) <= 0 ? from[left++] : from[right++];
            }
            (from, to) = (to, from);
        }
        if (!ReferenceEquals(from, items))
            Array.Copy(from, items, items.Length);
    }
}
