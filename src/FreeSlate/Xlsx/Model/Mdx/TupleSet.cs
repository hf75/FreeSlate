using System.Runtime.CompilerServices;

namespace FreeSlate.Xlsx.Model.Mdx;

/// <summary>A set: tuples of members, all of the same hierarchies in the same order. A set of members has tuples of one member.</summary>
sealed class TupleSet
{
    public static readonly TupleSet Empty = new([], [], 0);

    /// <summary>The hierarchies its tuples have members of; none for a set nothing is known about, {}.</summary>
    public readonly Hierarchy[] Hierarchies;

    /// <summary>The members, one tuple behind the other.</summary>
    readonly Member[] members;

    public readonly int Count;

    /// <summary>By whom it was looked through for tuples that are not there: they are gone.</summary>
    public Existence? SeenBy { get; private set; }

    /// <summary>The same set, with the mark that nothing is in it that is not there.</summary>
    public TupleSet Seen(Existence by)
    {
        if (ReferenceEquals(SeenBy, by))
            return this;
        // Sets are shared: the mark goes to one of its own.
        return new TupleSet(Hierarchies, members, Count) { SeenBy = by };
    }

    TupleSet(Hierarchy[] hierarchies, Member[] members, int count) => (Hierarchies, this.members, Count) = (hierarchies, members, count);

    public int Width => Hierarchies.Length;

    public ReadOnlySpan<Member> this[int index] => members.AsSpan(index * Width, Width);

    /// <summary>The members of a set of one hierarchy.</summary>
    public ReadOnlySpan<Member> Members => Width <= 1 ? members.AsSpan(0, Count) : throw new MdxException("A set of members was expected, and this one has tuples of several hierarchies.");

    public static TupleSet Of(Hierarchy hierarchy, Member[] members) => new([hierarchy], members, members.Length);

    public static TupleSet Of(Hierarchy hierarchy, ReadOnlySpan<Member> members) => new([hierarchy], members.ToArray(), members.Length);

    public static TupleSet Of(params ReadOnlySpan<Member> tuple)
    {
        var hierarchies = new Hierarchy[tuple.Length];
        for (var i = 0; i < tuple.Length; i++)
            hierarchies[i] = tuple[i].Hierarchy;
        return new(hierarchies, tuple.ToArray(), 1);
    }

    /// <summary>Collects tuples of the same hierarchies.</summary>
    public sealed class Builder(int limit)
    {
        Hierarchy[]? hierarchies;
        Member[] members = [];
        int used;

        public int Count { get; private set; }

        public void Add(ReadOnlySpan<Member> tuple)
        {
            if (hierarchies == null)
            {
                hierarchies = new Hierarchy[tuple.Length];
                for (var i = 0; i < tuple.Length; i++)
                    hierarchies[i] = tuple[i].Hierarchy;
            }
            else
            {
                var same = hierarchies.Length == tuple.Length;
                for (var i = 0; same && i < tuple.Length; i++)
                    same = hierarchies[i] == tuple[i].Hierarchy;
                if (!same)
                    throw new MdxException("The members and tuples of a set have to be of the same hierarchies, in the same order.");
            }
            if (++Count > limit)
                throw new MdxException($"The set has more than {limit} members.");
            if (used + tuple.Length > members.Length)
                Array.Resize(ref members, Math.Max(16, Math.Max(used + tuple.Length, members.Length * 2)));
            tuple.CopyTo(members.AsSpan(used));
            used += tuple.Length;
        }

        public void Add(Member member) => Add(new ReadOnlySpan<Member>(in member));

        public void AddRange(TupleSet set)
        {
            for (var i = 0; i < set.Count; i++)
                Add(set[i]);
        }

        public void AddRange(ReadOnlySpan<Member> list)
        {
            foreach (var member in list)
                Add(member);
        }

        /// <param name="of">What an empty set was meant to have members of.</param>
        public TupleSet Finish(Hierarchy[]? of = null) => new(hierarchies ?? of ?? [], members.AsSpan(0, used).ToArray(), Count);
    }

    /// <summary>The set with some of its tuples, by their places.</summary>
    public TupleSet Pick(ReadOnlySpan<int> places)
    {
        var width = Width;
        var picked = new Member[places.Length * width];
        for (var i = 0; i < places.Length; i++)
            this[places[i]].CopyTo(picked.AsSpan(i * width));
        return new(Hierarchies, picked, places.Length) { SeenBy = SeenBy };
    }

    /// <summary>Consecutive tuples.</summary>
    public TupleSet Slice(int from, int count)
    {
        from = Math.Clamp(from, 0, Count);
        count = Math.Clamp(count, 0, Count - from);
        return count == Count ? this : new(Hierarchies, members.AsSpan(from * Width, count * Width).ToArray(), count) { SeenBy = SeenBy };
    }

    public static bool Same(ReadOnlySpan<Member> a, ReadOnlySpan<Member> b)
    {
        if (a.Length != b.Length)
            return false;
        for (var i = 0; i < a.Length; i++)
        {
            if (!ReferenceEquals(a[i], b[i]))
                return false;
        }
        return true;
    }
}

/// <summary>Finds tuples in a set: members are the same object wherever they come from.</summary>
sealed class TupleLookup
{
    readonly TupleSet set;
    readonly int[] first, next;

    public TupleLookup(TupleSet set)
    {
        this.set = set;
        var size = 16;
        while (size < set.Count * 2)
            size *= 2;
        (first, next) = (new int[size], new int[set.Count]);
        // From the last to the first, so that the first of equal ones is found first.
        for (var i = set.Count - 1; i >= 0; i--)
        {
            ref var head = ref first[Hash(set[i]) & (size - 1)];
            next[i] = head;
            head = i + 1;
        }
    }

    static int Hash(ReadOnlySpan<Member> tuple)
    {
        var hash = 17;
        foreach (var member in tuple)
            hash = unchecked(hash * 31 + RuntimeHelpers.GetHashCode(member));
        return hash ^ hash >>> 15;
    }

    /// <summary>The place of a tuple; -1 where the set does not have it.</summary>
    public int Find(ReadOnlySpan<Member> tuple)
    {
        for (var i = first[Hash(tuple) & (first.Length - 1)]; i > 0; i = next[i - 1])
        {
            if (TupleSet.Same(set[i - 1], tuple))
                return i - 1;
        }
        return -1;
    }
}
