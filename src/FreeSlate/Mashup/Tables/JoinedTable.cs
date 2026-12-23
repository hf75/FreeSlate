namespace FreeSlate.Mashup;

/// <summary>Two tables joined (<c>Table.Join</c>), or one with the tables a nested join put into it opened out.</summary>
sealed class JoinedTable : MadeTable
{
    /// <summary>A column that is there on neither side: nulls.</summary>
    const int Nowhere = int.MinValue;

    readonly JoinSide left, right;
    readonly JoinKind kind;
    readonly JoinAlgorithm algorithm;
    readonly int[] cells;
    readonly long most;
    readonly CancellationToken cancel;

    JoinedTable(MTableType layout, JoinSide left, JoinSide right, JoinKind kind, JoinAlgorithm algorithm, int[] cells, CancellationToken cancel, long most = long.MaxValue)
        : base(layout) => (this.left, this.right, this.kind, this.algorithm, this.cells, this.cancel, this.most) = (left, right, kind, algorithm, cells, cancel, most);

    /// <param name="layout">The columns.</param>
    /// <param name="left">The table on the left.</param>
    /// <param name="right">The one on the right.</param>
    /// <param name="kind">Which rows are wanted.</param>
    /// <param name="algorithm">How they are found.</param>
    /// <param name="cells">For each column its place on the left; for one of the right side the complement of its place there, or of -1 where that has none of the name.</param>
    /// <param name="cancel">Ends the work.</param>
    public static JoinedTable Of(MTableType layout, JoinSide left, JoinSide right, JoinKind kind, JoinAlgorithm algorithm, IEnumerable<(bool IsLeft, int Place)> cells, CancellationToken cancel) =>
        new(layout, left, right, kind, algorithm, [.. cells.Select(c => c.IsLeft ? c.Place : c.Place < 0 ? Nowhere : ~c.Place)], cancel);

    protected override IEnumerable<MRecord> Read()
    {
        long given = 0;
        foreach (var (one, other) in JoinedRows.Of(left, right, kind, algorithm, cancel, most))
        {
            if (given++ == most)
                yield break;
            var made = new MReference[cells.Length];
            for (var i = 0; i < made.Length; i++)
            {
                var place = cells[i];
                made[i] = place >= 0 ? one?[place] ?? MNull.Value : place == Nowhere ? MNull.Value : other?[~place] ?? MNull.Value;
            }
            yield return new MRecord(Columns, made);
        }
    }

    /// <summary>The first rows, for which no more is read than it takes. That is done only for the join as it is, not for some of its columns (measured).</summary>
    public override MTable? First(long count) => kind <= JoinKind.FullOuter && algorithm <= JoinAlgorithm.PairwiseHash && count > 0 && cells.Length == left.Table.Columns.Count + right.Table.Columns.Count
        ? new JoinedTable(Layout, left, right, kind, algorithm, cells, cancel, Math.Min(most, count)) : null;

    JoinedTable With(MTable left, MTable right) => new(Layout, this.left with { Table = left }, this.right with { Table = right }, kind, algorithm, cells, cancel);

    /// <summary>
    /// A condition on one side is one on its table where nothing of the other side depends on it: on the left one's columns
    /// for an inner and a left outer join, on the right one's for an inner and a right outer one (measured).
    /// </summary>
    public override MTable? Choose(RowCondition condition)
    {
        if (condition.Places is not { Length: > 0 } places || most < long.MaxValue)
            return null;
        if (kind is JoinKind.Inner or JoinKind.LeftOuter or JoinKind.LeftAnti or JoinKind.LeftSemi && Array.TrueForAll(places, p => cells[p] >= 0))
            return With(Chosen(left.Table, condition.Below(Columns, left.Table.Columns, cells)!), right.Table);
        if (kind is JoinKind.Inner or JoinKind.RightOuter or JoinKind.RightAnti or JoinKind.RightSemi && Array.TrueForAll(places, p => cells[p] is < 0 and not Nowhere))
            return With(left.Table, Chosen(right.Table, condition.Below(Columns, right.Table.Columns, Array.ConvertAll(cells, c => c is < 0 and not Nowhere ? ~c : -1))!));
        return null;
    }

    /// <summary>
    /// Tables a nested join put into the table on one side are joined to the whole: that nested join could as well have come
    /// after this one (measured: opened after a second merge the rows come as if the second had been the first).
    /// </summary>
    public override MTable? Open(int column, Opening opening)
    {
        var place = cells[column];
        if (most < long.MaxValue)
            return null;
        if (place >= 0 && kind is JoinKind.Inner or JoinKind.LeftOuter && left.Table is NestedTable one && one.Place == place)
            return Reversed(one, column, opening, new JoinedTable(Without(column), left with { Table = one.Left }, right, kind, algorithm, Others(column), cancel), key => key);
        if (place is < 0 and not Nowhere && kind == JoinKind.Inner && right.Table is NestedTable other && other.Place == ~place)
            return Reversed(other, column, opening, new JoinedTable(Without(column), left, right with { Table = other.Left }, kind, algorithm, Others(column), cancel), key => ~key);
        return null;
    }

    int[] Others(int column) => [.. cells[..column], .. cells[(column + 1)..]];

    MTableType Without(int column) => new Opening([], [], []).Layout(Layout, column);

    /// <param name="nested">The nested join.</param>
    /// <param name="column">The column its tables are in.</param>
    /// <param name="opening">What is wanted of them.</param>
    /// <param name="joined">This join without that column.</param>
    /// <param name="cell">Where a column of the table on the left of the nested join comes from.</param>
    JoinedTable? Reversed(NestedTable nested, int column, Opening opening, JoinedTable joined, Func<int, int> cell)
    {
        var keys = Array.ConvertAll(nested.LeftKeys, key => Array.IndexOf(joined.cells, cell(key)));
        return keys.Contains(-1) ? null : nested.Opened(opening.Layout(Layout, column), new JoinSide(joined, keys), column, opening);
    }
}

/// <summary>A table with a column of tables: for each row the rows of another table that belong to it (<c>Table.NestedJoin</c>).</summary>
sealed class NestedTable : MadeTable
{
    readonly JoinSide left, right;
    readonly JoinKind kind;
    readonly CancellationToken cancel;
    readonly Partners partners;

    /// <param name="layout">The columns of the table on the left and one more.</param>
    /// <param name="left">The table on the left.</param>
    /// <param name="right">The one whose rows are looked for.</param>
    /// <param name="kind">Which rows are wanted.</param>
    /// <param name="cancel">Ends the work.</param>
    public NestedTable(MTableType layout, JoinSide left, JoinSide right, JoinKind kind, CancellationToken cancel)
        : base(layout) => (this.left, this.right, this.kind, this.cancel, partners) = (left, right, kind, cancel, new Partners(right, cancel));

    /// <summary>The place of the column of tables: the last.</summary>
    public int Place => Columns.Count - 1;

    public MTable Left => left.Table;

    public int[] LeftKeys => left.Keys;

    protected override IEnumerable<MRecord> Read() => kind == JoinKind.LeftOuter ? Row() : Gathered();

    public override bool TryCount(out long count)
    {
        count = 0;
        return kind == JoinKind.LeftOuter ? left.Table.TryCount(out count) : base.TryCount(out count);
    }

    /// <summary>Each row of the left table once, in its order. The other table is read when a cell is first asked for; an error in its keys is one in the cells only, an error in the key of a row is the row (measured).</summary>
    IEnumerable<MRecord> Row()
    {
        var maker = new RowKey.Maker(left.Keys);
        foreach (var row in left.Table.Rows)
        {
            MRecord made;
            try
            {
                var key = maker.Of(row);
                made = new MRecord(Columns, [.. row.TakenOut.Fields, MDelayed.Of(() => MTable.Of(right.Table.Layout, partners.Of(key)))]);
            }
            catch (MException error) when (!error.EndsRun)
            {
                made = MRecord.Failed(Columns, error);
            }
            yield return made;
        }
    }

    /// <summary>
    /// The other kinds: the pairs a join gives, those of one row of the left table put together where the first of them came;
    /// so are all rows of the other table that have no partner. A row of the left one without a partner has a table with one
    /// row of nulls (measured).
    /// </summary>
    IEnumerable<MRecord> Gathered()
    {
        var order = new List<(MRecord? Left, List<MRecord> Rights)>();
        var places = new Dictionary<MRecord, int>(ReferenceEqualityComparer.Instance);
        var alone = -1;
        var layout = kind is JoinKind.FullOuter or JoinKind.LeftAnti or JoinKind.LeftSemi ? Nullable(right.Table.Layout) : right.Table.Layout;
        MRecord? nothing = null;
        foreach (var (one, other) in JoinedRows.Of(left, right, kind, JoinAlgorithm.Dynamic, cancel))
        {
            int place;
            if (one == null)
                place = alone = alone < 0 ? order.Count : alone;
            else if (!places.TryGetValue(one, out place))
                places.Add(one, place = order.Count);
            if (place == order.Count)
                order.Add((one, []));
            order[place].Rights.Add(other?.Under(layout.Columns) ?? (nothing ??= new MRecord(layout.Columns, Nulls(layout.Columns.Count))));
        }
        foreach (var (one, rights) in order)
            yield return new MRecord(Columns, [.. one == null ? Nulls(Place) : one.TakenOut.Fields.ToArray(), MTable.Of(layout, rights)]);

        static MReference[] Nulls(int count)
        {
            var cells = new MReference[count];
            Array.Fill(cells, MNull.Value);
            return cells;
        }
    }

    /// <summary>The columns of a table as the outer side of a join has them.</summary>
    internal static MTableType Nullable(MTableType layout) => MTableType.Of(MRecordType.Exactly(layout.Columns, [.. layout.Row.Fields.Select(f => f with { Type = f.Type.Nullable })], false), layout.Keys);

    NestedTable With(MTable table) => new(Layout, left with { Table = table }, right, kind, cancel);

    public override MTable Unsorted => left.Table is MadeTable made && made.Unsorted is var table && table != made ? With(table) : this;

    bool KeepsLeft => kind == JoinKind.LeftOuter;

    // The first rows of a left table that is still to be sorted are those of the sorted one (measured with a function that says the order).
    public override MTable? First(long count) => KeepsLeft && left.Table is not SortedTable ? With(TableRows.Head(left.Table, count)) : null;

    public override MTable? Skip(long count) => KeepsLeft ? With(TableRows.Skipped(left.Table, count)) : null;

    public override MTable? Choose(RowCondition condition) =>
        condition.Places is { } places && !places.Contains(Place) && kind is JoinKind.LeftOuter or JoinKind.Inner ? With(Chosen(left.Table, condition.Below(Columns, left.Table.Columns, [.. Enumerable.Range(0, Place), -1])!)) : null;

    // The tables follow from the row, so they tell no rows apart that the others do not.
    public override MTable? Distinguish(DistinctRows alike)
    {
        if (kind is not (JoinKind.LeftOuter or JoinKind.Inner) || alike.Names is not { } names)
            return null;
        string[] others = [.. names.Where(n => n != Columns[Place])];
        if (others.Length == 0 || others.Length < names.Count && others.Length < Place)
            return null;
        var below = alike.With(others).Of(left.Table);
        return new NestedTable(alike.Layout(Layout), left with { Table = below }, right, kind, cancel);
    }

    public override MTable? Open(int column, Opening opening)
    {
        if (column == Place)
        {
            // An order of the table on the left is one of the join (measured for all kinds).
            return SortedTable.Behind(left.Table, unsorted => With(unsorted).Open(column, opening)) ?? Opened(opening.Layout(Layout, column), left, column, opening);
        }
        // A column of the table on the left: opened there, with the join behind it.
        if (!KeepsLeft || left.Keys.Contains(column) || (left.Table as MadeTable)?.Open(column, opening.Within(left.Table.Columns)) is not { } opened)
            return null;
        return new NestedTable(opening.Layout(Layout, column), new JoinSide(opened, Array.ConvertAll(left.Keys, k => opening.Moved(k, column))), right, kind, cancel);
    }

    /// <summary>The same with the column of tables still there and what is opened behind all others: for a copy of that column (measured with Table.DuplicateColumn).</summary>
    public MTable? OpenBeside(int column, Opening opening) => column == Place ? Opened(opening.Behind(Layout), left with { Table = this }, Columns.Count, opening) : null;

    /// <summary>The join itself in place of the nested one. The order of the other table is forgotten if it was only sorted (measured).</summary>
    /// <param name="layout">The columns of the result.</param>
    /// <param name="side">What stands on the left: all columns of the result but those opened.</param>
    /// <param name="column">Where these stand.</param>
    /// <param name="opening">Which they are.</param>
    public JoinedTable Opened(MTableType layout, JoinSide side, int column, Opening opening)
    {
        var other = right.Table is MadeTable made ? made.Unsorted : right.Table;
        var cells = new List<(bool, int)>();
        // The nested column itself may still stand on the left, behind all others.
        var count = layout.Columns.Count - opening.Names.Length;
        for (var i = 0; i < count; i++)
            cells.Add((true, i));
        cells.InsertRange(column, opening.Fields.Select(f => (false, right.Table.Columns.IndexOf(f))));
        return JoinedTable.Of(layout, side, right with { Table = other }, kind, JoinAlgorithm.Dynamic, cells, cancel);
    }

    /// <summary>The rows of a table by their keys, read when they are first needed.</summary>
    sealed class Partners(JoinSide side, CancellationToken cancel)
    {
        Dictionary<RowKey, List<MRecord>>? found;
        MException? failed;

        public List<MRecord> Of(RowKey key)
        {
            if (failed != null)
                throw failed;
            try
            {
                found ??= Read();
            }
            catch (MException error) when (!error.EndsRun)
            {
                failed = error;
                throw;
            }
            return found.GetValueOrDefault(key) ?? [];
        }

        Dictionary<RowKey, List<MRecord>> Read()
        {
            var maker = new RowKey.Maker(side.Keys);
            var rows = new Dictionary<RowKey, List<MRecord>>(maker);
            foreach (var row in side.Table.Rows)
            {
                cancel.ThrowIfCancellationRequested();
                var key = maker.Of(row);
                if (!rows.TryGetValue(key, out var some))
                    rows.Add(key, some = []);
                some.Add(row);
            }
            return rows;
        }
    }
}
