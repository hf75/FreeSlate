using System.Globalization;
using System.Runtime.ExceptionServices;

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
    /// <summary>The comparers of the library compare texts; of other values they know which are the same.</summary>
    readonly bool isOwn = IsOfLibrary(comparer);

    internal static bool IsOfLibrary(MFunction comparer) => comparer is CultureComparer or LibraryFunction { Name: "Comparer.Ordinal" or "Comparer.OrdinalIgnoreCase" };

    public bool IsOwn => isOwn;

    public MFunction Comparer => comparer;

    public bool Equals(MValue? a, MValue? b) => isOwn && !(a is MText && b is MText) ? MOperators.Equal(a!, b!) : comparer.Invoke(a!, b!) switch
    {
        MNumber order when isOwn => order.Double == 0,
        MLogical same => same.IsTrue,
        // One of a formula says yes or no, where those of the library tell an order (measured: Value.Compare is refused).
        var other => throw MException.NotOfType(other, MType.Logical),
    };

    /// <summary>What <c>Comparer.Equals</c> says: only 0 is yes, and no answer is an error (measured with true, null and a text).</summary>
    public bool Same(MValue a, MValue b) => isOwn ? Equals(a, b) : comparer.Invoke(a, b) is MNumber { Double: 0 };

    // Of a comparer nothing tells which values it takes for equal before it is asked, but for those of the library.
    public int GetHashCode(MValue value) => !isOwn ? 0 : value is not MText text ? ValueEquality.Default.GetHashCode(value) : comparer switch
    {
        LibraryFunction { Name: "Comparer.Ordinal" } => string.GetHashCode(text.Text, StringComparison.Ordinal),
        LibraryFunction => string.GetHashCode(text.Text, StringComparison.OrdinalIgnoreCase),
        _ => string.GetHashCode(Xlsx.Culture.Key(text.Text), StringComparison.Ordinal),
    };
}

/// <summary>
/// How values are told apart: what an <c>equationCriteria</c> says. It is a function of one parameter, which gives a key
/// for each value, a comparer, which every other function is taken for (Text.Lower, whose second parameter may be left
/// out, too), or a list of both.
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

    /// <summary>
    /// The same for functions that look at each value once and find those like it: they take no comparers but the
    /// library's (measured: List.Distinct with one of a formula is an error that names it, List.Contains takes it).
    /// </summary>
    public static Equation OfSets(MValue criteria) =>
        Of(criteria) is var equation && equation.Equality is ComparerEquality { IsOwn: false } other ? throw MException.Expression("Only comparers of the library say which of many values are the same.", other.Comparer) : equation;

    /// <summary>
    /// Whether a key is among those of a list. A comparer of a formula is given the key first, then those of the list one
    /// after the other; else they are found by what stands for them.
    /// </summary>
    public Func<MValue, bool> Among(MList list)
    {
        if (Equality is ComparerEquality { IsOwn: false })
        {
            MValue[] keys = [.. list.Values.Select(Key)];
            return sought => Array.Exists(keys, key => Equality.Equals(sought, key));
        }
        var known = new HashSet<MValue>(list.Values.Select(Key), Equality);
        return known.Contains;
    }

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

    /// <summary>A function that takes one value and nothing else makes a key of it; all others are asked to compare.</summary>
    internal static bool IsComparer(MFunction function) => function.Signature.Names.Count != 1;
}

/// <summary>
/// The order of values: what a <c>comparisonCriteria</c> says. It is a direction (<c>Order.Descending</c>), a function
/// of one parameter, which gives a key, one of two, which compares, or a list: of a function that gives a key, a direction
/// and a function that compares keys, where one of the last two may be missing; or of such functions and lists, of which
/// the first counts most.
/// </summary>
/// <remarks>
/// All measured: 0 and null are ascending, any other number descending, and alone every other value is so too (true, "a",
/// in an inner list even another list: {{{1}}}); to an empty list all values are the same; an inner list with one part
/// says what that part says alone ({{1}}, {{(x, y) => …}}), in one with more the first gives the key; a direction in the
/// outer list is an error; two functions of one parameter are two keys in the outer list, in an inner one the second compares.
/// </remarks>
sealed class Ordering
{
    /// <summary>One thing the order goes by: the values themselves or their keys, compared as lists are sorted or as a function has it.</summary>
    readonly record struct Rule(MFunction? Key, MFunction? Comparer, bool Descends)
    {
        public MValue Of(MValue value) => Key == null ? value : Key.Invoke(value);

        public int Compare(MValue a, MValue b)
        {
            var order = Comparer == null ? Order.Compare(a, b) : Said(Comparer.Invoke(a, b));
            return Descends ? -order : order;
        }
    }

    Ordering(Rule[] rules) => this.rules = rules;

    readonly Rule[] rules;

    public static Ordering Of(MValue criteria) => new(criteria switch
    {
        MList list => Read(list),
        _ => [Alone(criteria)],
    });

    /// <summary>What says the order alone: a function of exactly one parameter gives a key, any other compares, all else is a direction.</summary>
    static Rule Alone(MValue criterion) => criterion switch
    {
        MFunction { Signature.Names.Count: 1 } key => new Rule(key, null, false),
        MFunction comparer => new Rule(null, comparer, false),
        _ => new Rule(null, null, criterion is not (MNull or MNumber { Double: 0 })),
    };

    static Rule[] Read(MList list)
    {
        MValue[] parts = [.. list.Values];
        if (parts is [MFunction, MNumber or MFunction { Signature.Names.Count: not 1 }, ..])
            return [One(parts, list)];
        return Array.ConvertAll(parts, part => part switch
        {
            MFunction key => new Rule(key, null, false),
            MList inner => One([.. inner.Values], inner),
            _ => throw MException.NotOfType(part, MType.Function),
        });
    }

    /// <summary>One thing the order goes by: a function that gives the key, a direction and a comparer of keys. What stands behind these is passed over (measured).</summary>
    static Rule One(MValue[] parts, MList list)
    {
        if (parts.Length < 2)
            return parts.Length == 1 ? Alone(parts[0]) : throw MException.Expression("A list that says how values are ordered holds a function or a direction.", list);
        var key = Function(parts[0]);
        var direction = parts[1] as MNumber;
        var at = direction == null ? 1 : 2;
        return new Rule(key, at == parts.Length ? null : Function(parts[at]), direction is { Double: not 0 });

        static MFunction Function(MValue part) => part as MFunction ?? throw MException.NotOfType(part, MType.Function);
    }

    /// <summary>What a comparer said: a whole number below, equal to or above zero.</summary>
    static int Said(MValue order) => order is MNumber ? Math.Sign(Call.Whole(order)) : throw MException.NotOfType(order, MType.Number);

    /// <summary>Less than, equal to or greater than zero as a comes before b, beside it or behind it.</summary>
    public int Compare(MValue a, MValue b)
    {
        foreach (var rule in rules)
        {
            if (rule.Compare(rule.Of(a), rule.Of(b)) is var order && order != 0)
                return order;
        }
        return 0;
    }

    /// <summary>Sorts items by their values.</summary>
    public MReference[] Sorted(MReference[] items, CancellationToken cancel) => Sorted(items, i => i.Value, cancel);

    /// <summary>What is sorted with its keys. Each is worked out when it is first compared, and once: a single item has none (measured by which error comes first).</summary>
    sealed class Keyed<T>(T item, MValue value, int count)
    {
        readonly MValue?[] keys = new MValue?[count];

        public T Item => item;

        public MValue Key(Rule[] rules, int i) => keys[i] ??= rules[i].Of(value);
    }

    /// <summary>Sorts what has values.</summary>
    public T[] Sorted<T>(T[] items, Func<T, MValue> value, CancellationToken cancel)
    {
        if (rules is [{ Key: null } only])
        {
            var plain = Array.ConvertAll(items, i => (Value: value(i), Item: i));
            Sort(plain, (a, b) => only.Compare(a.Value, b.Value), cancel);
            return Array.ConvertAll(plain, p => p.Item);
        }
        var ordered = Array.ConvertAll(items, i => new Keyed<T>(i, value(i), rules.Length));
        Sort(ordered, (a, b) =>
        {
            for (var i = 0; i < rules.Length; i++)
            {
                if (rules[i].Compare(a.Key(rules, i), b.Key(rules, i)) is var order && order != 0)
                    return order;
            }
            return 0;
        }, cancel);
        return Array.ConvertAll(ordered, k => k.Item);
    }

    /// <summary>
    /// Sorts an array as Excel does, whose lists and tables go through the sort of .NET's arrays: what is equal does not
    /// keep its order, and which order it takes can be seen (measured with lists of up to 100 items and few keys: twenty
    /// equal ones come out as 0, 17, 16, … 1, 18, 19). Errors a comparison raises pass through as they are.
    /// </summary>
    public static void Sort<T>(T[] items, Comparison<T> compare, CancellationToken cancel)
    {
        var asked = 0;
        try
        {
            Array.Sort(items, (a, b) =>
            {
                if ((++asked & 0xFFF) == 0)
                    cancel.ThrowIfCancellationRequested();
                return compare(a, b);
            });
        }
        catch (InvalidOperationException wrapped) when (wrapped.InnerException is { } error)
        {
            ExceptionDispatchInfo.Throw(error);
        }
        catch (ArgumentException)
        {
            throw MException.Expression("The function that compares contradicts itself.");
        }
    }

    /// <summary>
    /// The first so many in an order, as Excel finds them: in a heap whose top is the last of those kept. What is equal
    /// comes out of it in an order that can be seen (measured: of ten items with the keys 0 to 2 in turn the six greatest
    /// are 8, 5, 2, 1, 7, 4).
    /// </summary>
    public static T[] First<T>(IEnumerable<T> items, int count, Comparison<T> compare, CancellationToken cancel)
    {
        var heap = new List<T>();
        var seen = 0;
        foreach (var item in items)
        {
            if ((++seen & 0xFFF) == 0)
                cancel.ThrowIfCancellationRequested();
            var at = heap.Count;
            heap.Add(item);
            while (at > 0 && compare(item, heap[(at - 1) / 2]) > 0)
            {
                heap[at] = heap[(at - 1) / 2];
                at = (at - 1) / 2;
            }
            heap[at] = item;
            if (heap.Count > count)
                TakeTop();
        }
        var first = new T[heap.Count];
        for (var i = first.Length - 1; i >= 0; i--)
            first[i] = TakeTop();
        return first;

        T TakeTop()
        {
            var (top, last) = (heap[0], heap[^1]);
            heap.RemoveAt(heap.Count - 1);
            if (heap.Count == 0)
                return top;
            var at = 0;
            while (at * 2 + 1 is var next && next < heap.Count)
            {
                if (next + 1 < heap.Count && compare(heap[next + 1], heap[next]) > 0)
                    next++;
                // It sinks below its equals too.
                if (compare(heap[next], last) < 0)
                    break;
                heap[at] = heap[next];
                at = next;
            }
            heap[at] = last;
            return top;
        }
    }
}
