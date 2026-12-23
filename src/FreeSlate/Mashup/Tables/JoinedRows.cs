namespace FreeSlate.Mashup;

/// <summary>Which rows a join gives, with the numbers of <c>JoinKind.Type</c>.</summary>
enum JoinKind
{
    Inner,
    LeftOuter,
    RightOuter,
    FullOuter,
    LeftAnti,
    RightAnti,
    LeftSemi,
    RightSemi,
}

/// <summary>How a join finds the rows that belong together, with the numbers of <c>JoinAlgorithm.Type</c>.</summary>
enum JoinAlgorithm
{
    Dynamic,
    PairwiseHash,
    SortMerge,
    LeftHash,
    RightHash,
    LeftIndex,
    RightIndex,
}

/// <summary>One of the two tables of a join and the columns that are compared.</summary>
readonly record struct JoinSide(MTable Table, int[] Keys);

/// <summary>
/// The rows of two tables that belong together, in the order Excel gives them. It follows from how they are found, so this
/// is done as Excel does it (measured: questions/m/tables-together.txt, tables-steps.txt).
/// </summary>
static class JoinedRows
{
    /// <summary>The pairs of rows; null for the side that has none.</summary>
    /// <param name="left">The one table.</param>
    /// <param name="right">The other.</param>
    /// <param name="kind">Which rows are wanted.</param>
    /// <param name="algorithm">How they are found.</param>
    /// <param name="cancel">Ends the work.</param>
    /// <param name="most">How many are asked for: no more is read than it takes, and that shows in which they are.</param>
    public static IEnumerable<(MRecord? Left, MRecord? Right)> Of(JoinSide left, JoinSide right, JoinKind kind, JoinAlgorithm algorithm, CancellationToken cancel, long most = long.MaxValue)
    {
        switch (kind)
        {
            case JoinKind.LeftAnti or JoinKind.LeftSemi:
                return Alone(left, right, kind == JoinKind.LeftSemi, cancel).Select(row => ((MRecord?)row, (MRecord?)null));
            case JoinKind.RightAnti or JoinKind.RightSemi:
                return Alone(right, left, kind == JoinKind.RightSemi, cancel).Select(row => ((MRecord?)null, (MRecord?)row));
        }
        var (lefts, rights) = (kind is JoinKind.LeftOuter or JoinKind.FullOuter, kind is JoinKind.RightOuter or JoinKind.FullOuter);
        return algorithm switch
        {
            JoinAlgorithm.SortMerge => Merged(left, right, lefts, rights),
            JoinAlgorithm.LeftHash => Whole(left, right, lefts, rights, cancel),
            JoinAlgorithm.RightHash => Whole(right, left, rights, lefts, cancel).Select(pair => (pair.Item2, pair.Item1)),
            _ => InTurns(left, right, lefts, rights, most, cancel),
        };
    }

    /// <summary>The rows of one side that have a partner on the other, or those that have none, in their order.</summary>
    static IEnumerable<MRecord> Alone(JoinSide side, JoinSide other, bool withPartner, CancellationToken cancel)
    {
        var (key, otherKey) = (new RowKey.Maker(side.Keys), new RowKey.Maker(other.Keys));
        var there = new HashSet<RowKey>(otherKey);
        foreach (var row in other.Table.Rows)
        {
            cancel.ThrowIfCancellationRequested();
            there.Add(otherKey.Of(row));
        }
        foreach (var row in side.Table.Rows)
        {
            cancel.ThrowIfCancellationRequested();
            if (there.Contains(key.Of(row)) == withPartner)
                yield return row;
        }
    }

    /// <summary>The rows of one key. Most keys have one, so a list is made only for more.</summary>
    struct Few
    {
        MRecord? first;
        List<MRecord>? more;

        public readonly int Count => first == null ? 0 : 1 + (more?.Count ?? 0);

        public readonly MRecord this[int index] => index == 0 ? first! : more![index - 1];

        public void Add(MRecord row)
        {
            if (first == null)
                first = row;
            else
                (more ??= []).Add(row);
        }
    }

    sealed class Group
    {
        public Few Left, Right;

        /// <summary>Whether a row of the one side met one of the other.</summary>
        public bool IsMet;
    }

    /// <summary>The rows of both sides by their keys, in the order these came up.</summary>
    sealed class Groups(RowKey.Maker maker)
    {
        readonly Dictionary<RowKey, Group> found = new(maker);
        readonly List<Group> order = [];

        public List<Group> InOrder => order;

        public Group Of(RowKey key)
        {
            if (!found.TryGetValue(key, out var group))
            {
                found.Add(key, group = new Group());
                order.Add(group);
            }
            return group;
        }

        public Group? Find(RowKey key) => found.GetValueOrDefault(key);
    }

    /// <summary>
    /// The usual way. The rows of both sides are read in turns, one of the left, one of the right, until one side has ended;
    /// then come the keys seen so far in the order they came up, each with all its rows. The side that ended is there as a
    /// whole: its rows without a partner are held back, those the other side has alone come in their key's place. Then come
    /// the other side's rows still to be read, one by one, each with its partners, and at the end those held back that
    /// found none, key by key. So only as many rows of either side are kept as the shorter one has. Where only the first few
    /// are asked for, reading ends with the turn that makes them enough (measured with Table.FirstN: the first three rows
    /// are others than those of all).
    /// </summary>
    static IEnumerable<(MRecord? Left, MRecord? Right)> InTurns(JoinSide left, JoinSide right, bool lefts, bool rights, long most, CancellationToken cancel)
    {
        var (leftKey, rightKey) = (new RowKey.Maker(left.Keys), new RowKey.Maker(right.Keys));
        var groups = new Groups(leftKey);
        using var fromLeft = left.Table.Rows.GetEnumerator();
        using var fromRight = right.Table.Rows.GetEnumerator();
        bool moreLeft, moreRight;
        long pairs = 0;
        do
        {
            cancel.ThrowIfCancellationRequested();
            // In a turn in which one side ends the other's row still counts.
            if (moreLeft = fromLeft.MoveNext())
            {
                var group = groups.Of(leftKey.Of(fromLeft.Current));
                group.Left.Add(fromLeft.Current);
                pairs += group.Right.Count;
            }
            if (moreRight = fromRight.MoveNext())
            {
                var group = groups.Of(rightKey.Of(fromRight.Current));
                group.Right.Add(fromRight.Current);
                pairs += group.Left.Count;
            }
        }
        while (moreLeft && moreRight && pairs < most);

        if (moreLeft && moreRight)
        {
            foreach (var group in groups.InOrder)
            {
                for (var i = 0; i < group.Left.Count; i++)
                {
                    for (var j = 0; j < group.Right.Count; j++)
                        yield return (group.Left[i], group.Right[j]);
                }
            }
            yield break;
        }
        var leftIsWhole = !moreLeft;
        foreach (var group in groups.InOrder)
        {
            if (group.Left.Count > 0 && group.Right.Count > 0)
            {
                group.IsMet = true;
                for (var i = 0; i < group.Left.Count; i++)
                {
                    for (var j = 0; j < group.Right.Count; j++)
                        yield return (group.Left[i], group.Right[j]);
                }
            }
            else if (leftIsWhole && rights)
            {
                for (var j = 0; j < group.Right.Count; j++)
                    yield return (null, group.Right[j]);
            }
            else if (!leftIsWhole && lefts)
            {
                for (var i = 0; i < group.Left.Count; i++)
                    yield return (group.Left[i], null);
            }
        }
        var (rest, restKey) = leftIsWhole ? (fromRight, rightKey) : (fromLeft, leftKey);
        if (moreLeft || moreRight)
        {
            while (rest.MoveNext())
            {
                cancel.ThrowIfCancellationRequested();
                var row = rest.Current;
                var group = groups.Find(restKey.Of(row));
                var count = group == null ? 0 : leftIsWhole ? group.Left.Count : group.Right.Count;
                if (count == 0 && (leftIsWhole ? rights : lefts))
                    yield return leftIsWhole ? (null, row) : (row, null);
                for (var i = 0; i < count; i++)
                    yield return leftIsWhole ? (group!.Left[i], row) : (row, group!.Right[i]);
                if (count > 0)
                    group!.IsMet = true;
            }
        }
        if (leftIsWhole ? !lefts : !rights)
            yield break;
        foreach (var group in groups.InOrder)
        {
            for (var i = 0; !group.IsMet && i < (leftIsWhole ? group.Left : group.Right).Count; i++)
                yield return leftIsWhole ? (group.Left[i], null) : (null, group.Right[i]);
        }
    }

    /// <summary>One side is read as a whole, then the other goes by row for row (<c>JoinAlgorithm.LeftHash</c>). Rows of the first without a partner come at the end, key by key.</summary>
    static IEnumerable<(MRecord?, MRecord?)> Whole(JoinSide whole, JoinSide other, bool wholes, bool others, CancellationToken cancel)
    {
        var (wholeKey, otherKey) = (new RowKey.Maker(whole.Keys), new RowKey.Maker(other.Keys));
        var groups = new Groups(wholeKey);
        foreach (var row in whole.Table.Rows)
        {
            cancel.ThrowIfCancellationRequested();
            groups.Of(wholeKey.Of(row)).Left.Add(row);
        }
        foreach (var row in other.Table.Rows)
        {
            cancel.ThrowIfCancellationRequested();
            if (groups.Find(otherKey.Of(row)) is { } group)
            {
                group.IsMet = true;
                for (var i = 0; i < group.Left.Count; i++)
                    yield return (group.Left[i], row);
            }
            else if (others)
            {
                yield return (null, row);
            }
        }
        foreach (var group in groups.InOrder)
        {
            for (var i = 0; wholes && !group.IsMet && i < group.Left.Count; i++)
                yield return (group.Left[i], null);
        }
    }

    /// <summary>Both sides are gone through side by side as if they were sorted (<c>JoinAlgorithm.SortMerge</c>); nobody looks whether they are, and rows are missing where they are not (measured).</summary>
    static IEnumerable<(MRecord? Left, MRecord? Right)> Merged(JoinSide left, JoinSide right, bool lefts, bool rights)
    {
        var (leftKey, rightKey) = (new RowKey.Maker(left.Keys), new RowKey.Maker(right.Keys));
        using var fromLeft = left.Table.Rows.GetEnumerator();
        using var fromRight = right.Table.Rows.GetEnumerator();
        var (one, other) = (Next(fromLeft, leftKey), Next(fromRight, rightKey));
        while (one.Row != null || other.Row != null)
        {
            var order = one.Row == null ? 1 : other.Row == null ? -1 : Compare(one.Key, other.Key);
            if (order < 0)
            {
                if (lefts)
                    yield return (one.Row, null);
                one = Next(fromLeft, leftKey);
            }
            else if (order > 0)
            {
                if (rights)
                    yield return (null, other.Row);
                other = Next(fromRight, rightKey);
            }
            else
            {
                var (key, ones, others) = (one.Key, new List<MRecord>(), new List<MRecord>());
                while (one.Row != null && Compare(one.Key, key) == 0)
                {
                    ones.Add(one.Row);
                    one = Next(fromLeft, leftKey);
                }
                while (other.Row != null && Compare(other.Key, key) == 0)
                {
                    others.Add(other.Row);
                    other = Next(fromRight, rightKey);
                }
                foreach (var a in ones)
                {
                    foreach (var b in others)
                        yield return (a, b);
                }
            }
        }

        static (MRecord? Row, RowKey Key) Next(IEnumerator<MRecord> rows, RowKey.Maker maker) => rows.MoveNext() ? (rows.Current, maker.Of(rows.Current)) : default;

        static int Compare(RowKey a, RowKey b)
        {
            if (a.Several == null)
                return Order.Compare(a.Only!, b.Only!);
            for (var i = 0; i < a.Several.Length; i++)
            {
                if (Order.Compare(a.Several[i], b.Several![i]) is var order && order != 0)
                    return order;
            }
            return 0;
        }
    }
}
