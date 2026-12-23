namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// Groups of the rows of a table, as SUMMARIZE makes them, and SUMMARIZECOLUMNS of the tables among its filters: what is calculated for a group sees
/// the rows that are in it.
/// </summary>
abstract class GroupSet
{
    /// <summary>What the groups are made by: the code of each row, and the column of the model where the values come from one.</summary>
    readonly (ColumnStore? Source, int[] Codes)[] by;

    readonly int[] groupOf;

    /// <summary>How many groups there are.</summary>
    public readonly int Count;

    readonly Dictionary<ulong, (GroupSet Set, int[] Of)> wider = [];
    readonly Dictionary<Expansion, int[]?> owners = [];
    (int[] Starts, int[] Rows)? sorted;

    protected GroupSet((ColumnStore? Source, int[] Codes)[] by, int[] groupOf, int count) => (this.by, this.groupOf, Count) = (by, groupOf, count);

    /// <summary>The columns of the model by which the groups are made.</summary>
    public IEnumerable<ColumnStore> By => by.Select(b => b.Source).OfType<ColumnStore>();

    /// <summary>For each row of the table its group.</summary>
    protected int[] GroupOf => groupOf;

    /// <summary>The rows of a group, in their order.</summary>
    protected ReadOnlySpan<int> RowsIn(int group)
    {
        var (starts, rows) = sorted ??= Tuples.Sorted(groupOf, Count);
        return rows.AsSpan(starts[group]..starts[group + 1]);
    }

    /// <summary>For each group the code it has in one of the columns it is made by.</summary>
    public int[] Codes(ColumnStore column)
    {
        var codes = Array.Find(by, b => ReferenceEquals(b.Source, column)).Codes;
        var own = new int[Count];
        for (var row = 0; row < groupOf.Length; row++)
            own[groupOf[row]] = codes[row];
        return own;
    }

    /// <summary>The columns a group says something of.</summary>
    public abstract IEnumerable<ColumnStore> Columns { get; }

    /// <summary>Whether the rows of a table that are left to see depend on the group.</summary>
    public abstract bool Touches(Expansion table);

    /// <summary>For each row of a table the one group whose filter lets it through, or as many as there are groups; null where it can be several.</summary>
    public int[]? Owners(Expansion table)
    {
        if (!owners.TryGetValue(table, out var known))
            owners[table] = known = OwnersOf(table);
        return known;
    }

    protected abstract int[]? OwnersOf(Expansion table);

    /// <summary>What a group filters; null where nothing is left of it.</summary>
    /// <param name="removed">Columns whose filters were taken away since the groups were made.</param>
    public ContextFilter? FilterOf(int group, ColumnSet? removed = null)
    {
        var filter = Made(group).Of(new GroupShadow(this, group, removed));
        return removed == null ? filter : filter.Without(removed);
    }

    protected abstract ContextFilter Made(int group);

    /// <summary>The same rows in groups made by fewer columns, and for each group here the one it is in then: what ALLSELECTED goes back to.</summary>
    public (GroupSet Set, int[]? Of) Back(ColumnSet columns)
    {
        var kept = 0UL;
        for (var i = 0; i < by.Length; i++)
        {
            if (by[i].Source is not { } source || !columns.Contains(source))
                kept |= 1UL << Math.Min(i, 63);
        }
        if (by.Length > 63 || kept == (by.Length == 0 ? 0 : ~0UL >> (64 - by.Length)))
            return (this, null);
        if (!wider.TryGetValue(kept, out var known))
        {
            (ColumnStore?, int[] Codes)[] left = [.. by.Where((_, i) => (kept >> i & 1) != 0)];
            var count = Tuples.Groups([.. left.Select(l => Array.TrueForAll(l.Codes, c => c >= 0) ? l.Codes : Array.ConvertAll(l.Codes, c => c + 1))], groupOf.Length, out var groups);
            var of = new int[Count];
            for (var row = 0; row < groups.Length; row++)
                of[groupOf[row]] = groups[row];
            wider[kept] = known = (With(left, groups, count), of);
        }
        return known;
    }

    protected abstract GroupSet With((ColumnStore?, int[])[] by, int[] groupOf, int count);

    /// <summary>The groups of a table by those of some columns of the model that it says something of.</summary>
    /// <param name="chosen">What the table says of the columns its rows were chosen by (<see cref="TableNode.Chosen"/>).</param>
    /// <param name="others">Filters that stand beside the table.</param>
    public static List<GroupSet> Of(Schema schema, TableValue rows, IEnumerable<ColumnStore> columns, FilterContext filters, ColumnSet? chosen, ContextFilter[] others)
    {
        var by = new List<(ColumnStore? Source, int[] Codes)>();
        foreach (var column in columns)
        {
            var (at, part) = Find(schema, column, filters);
            if (at >= 0 || part >= 0)
                by.Add((column, CodesOf(Summary.Vector(rows, at, column, part, filters), column, rows.Count)));
        }
        var count = Tuples.Groups([.. by.Select(b => Array.TrueForAll(b.Codes, c => c >= 0) ? b.Codes : Array.ConvertAll(b.Codes, c => c + 1))], rows.Count, out var groupOf);
        return Of(schema, rows, [.. by], groupOf, count, filters, chosen, others);
    }

    /// <summary>The same, where the groups are made already.</summary>
    public static List<GroupSet> Of(Schema schema, TableValue rows, (ColumnStore? Source, int[] Codes)[] by, int[] groupOf, int count, FilterContext filters, ColumnSet? chosen, ContextFilter[] others)
    {
        var sets = new List<GroupSet>();
        foreach (var part in rows.Parts)
            sets.Add(new RowGroups(part, filters.Expand(part.Table), by, groupOf, count, chosen, others));
        var loose = new List<(ColumnStore Column, int[] Codes)>();
        for (var i = 0; i < schema.Columns.Length; i++)
        {
            if (schema.Columns[i] is { Part: < 0, Source: { } source } && !loose.Exists(l => ReferenceEquals(l.Column, source)))
                loose.Add((source, CodesOf(rows.Columns[i], source, rows.Count)));
        }
        if (loose.Count > 0)
            sets.Add(new ValueGroups([.. loose.Select(l => l.Column)], [.. loose.Select(l => l.Codes)], by, groupOf, count));
        return sets;
    }

    /// <summary>Whether a table says something of a column.</summary>
    public static bool Names(Schema schema, ColumnStore column, FilterContext filters) => Find(schema, column, filters) is not (< 0, < 0);

    static (int Column, int Part) Find(Schema schema, ColumnStore column, FilterContext filters) =>
        schema.Find(column) is >= 0 and var at ? (at, -1) : (-1, Array.FindIndex(schema.Parts, p => filters.Expand(p).Reaches(column.Table)));

    /// <summary>For each row the code in a column of the model; below zero for a value the column does not have.</summary>
    public static int[] CodesOf(Vector vector, ColumnStore source, int count)
    {
        var codes = new int[count];
        var same = ReferenceEquals(vector.Source, source);
        for (var row = 0; row < count; row++)
            codes[row] = same ? vector.Code(row) : source.Find(vector[row]);
        return codes;
    }
}

/// <summary>Groups of a table that has columns of the model by themselves: a group filters by the rows of values in it.</summary>
sealed class ValueGroups(ColumnStore[] columns, int[][] codes, (ColumnStore? Source, int[] Codes)[] by, int[] groupOf, int count) : GroupSet(by, groupOf, count)
{
    public override IEnumerable<ColumnStore> Columns => columns;

    public override bool Touches(Expansion table) => Array.Exists(columns, c => table.Reaches(c.Table));

    protected override ContextFilter Made(int group)
    {
        var rows = RowsIn(group).ToArray();
        return TuplesFilter.Of(columns, Array.ConvertAll(codes, own => Array.ConvertAll(rows, row => own[row])), rows.Length);
    }

    protected override GroupSet With((ColumnStore?, int[])[] by, int[] groupOf, int count) => new ValueGroups(columns, codes, by, groupOf, count);

    protected override int[]? OwnersOf(Expansion table)
    {
        if (!Array.TrueForAll(columns, c => table.Reaches(c.Table)))
            return null;
        var index = new TupleIndex(codes, Array.ConvertAll(columns, c => c.Values.Length), GroupOf.Length);
        var groupOfId = new int[index.Count];
        Array.Fill(groupOfId, -1);
        for (var row = 0; row < GroupOf.Length; row++)
        {
            if (index.Ids[row] < 0)
                continue;
            ref var of = ref groupOfId[index.Ids[row]];
            // Where other columns make the groups, the same values can be in several.
            if (of >= 0 && of != GroupOf[row])
                return null;
            of = GroupOf[row];
        }
        var (own, all) = (new int[table.Table.Rows], RowSet.Everything(table.Table));
        for (var i = 0; i < columns.Length; i++)
            new CodeReader(table, columns[i]).Next(index, i, all, own);
        for (var row = 0; row < own.Length; row++)
            own[row] = own[row] < 0 || index.Count == 0 ? Count : groupOfId[own[row]];
        return own;
    }
}

/// <summary>Groups of rows of a table of the model.</summary>
sealed class RowGroups : GroupSet
{
    readonly BaseRows rows;
    readonly Expansion expansion;

    /// <summary>The columns by which the rows were chosen; null for the rows themselves.</summary>
    readonly ColumnSet? chosen;

    /// <summary>Filters that stand beside the table in a SUMMARIZECOLUMNS and say something of its rows too.</summary>
    readonly ContextFilter[] others;

    readonly RowSet?[] sets;

    public RowGroups(BaseRows rows, Expansion expansion, (ColumnStore? Source, int[] Codes)[] by, int[] groupOf, int count, ColumnSet? chosen, ContextFilter[] others) : base(by, groupOf, count)
    {
        (this.rows, this.expansion, this.chosen, sets) = (rows, expansion, chosen, new RowSet?[count]);
        this.others = Array.FindAll(others, o => o.Columns.Any(c => expansion.Reaches(c.Table)));
    }

    public TableStore Table => expansion.Table;

    public override IEnumerable<ColumnStore> Columns => expansion.Tables.SelectMany(t => t.Columns);

    public override bool Touches(Expansion table) => Array.Exists(expansion.Tables, table.Reaches);

    /// <summary>The rows of the table that are in a group.</summary>
    public RowSet RowsOf(int group) => sets[group] ??= RowSet.Of(Table, Array.ConvertAll(RowsIn(group).ToArray(), row => rows[row]));

    protected override ContextFilter Made(int group)
    {
        var own = new RowsFilter(RowsOf(group), expansion);
        return By.Any(c => expansion.Reaches(c.Table)) ? new GroupFilter(this, group, own) : own;
    }

    protected override GroupSet With((ColumnStore?, int[])[] by, int[] groupOf, int count) => new RowGroups(rows, expansion, by, groupOf, count, chosen, others);

    protected override int[]? OwnersOf(Expansion table)
    {
        if (!table.Reaches(Table))
            return null;
        // For each row of the table itself, and the one for keys without partner.
        var own = new int[Table.Rows + 1];
        Array.Fill(own, Count);
        for (var i = 0; i < GroupOf.Length; i++)
        {
            ref var of = ref own[rows[i]];
            if (of != Count && of != GroupOf[i])
                return null;
            of = GroupOf[i];
        }
        if (Table.Twins is { } twins)
        {
            // Rows that are the same in every column are one for a filter.
            for (var row = 0; row < twins.Length; row++)
            {
                ref var first = ref own[twins[row]];
                if (own[row] == Count || own[row] == first)
                    continue;
                if (first != Count)
                    return null;
                first = own[row];
            }
            for (var row = 0; row < twins.Length; row++)
                own[row] = own[twins[row]];
        }
        if (ReferenceEquals(table.Table, Table))
            return own[..^1];
        return Array.ConvertAll(table.RowsIn(Table), row => own[row]);
    }

    /// <summary>
    /// What the filter of a group lets through of the table itself once some columns are freed. Excel does not keep the rows then but what it needs of
    /// them (measured, tests/corpus/xlsx/questions/dax/32, 35 and 37):
    /// - The rows of other tables the groups are made by, sales by the color of their product: the products of the group, until every column of
    ///   Products that makes the groups is freed. The table's own columns go one by one, unless relationships lead to it: then it is like the others.
    /// - What the rows were chosen by, FILTER(Sales, Sales[Qty] > 3): the quantities there are in the group, days for a condition on the year. Only what
    ///   frees the whole table frees these. A table that relationships lead to keeps its rows themselves then.
    /// - All this goes together: a product and a quantity count where a sale of the group has both. Rows of another table are told apart by the keys
    ///   that lead there: sales without a customer are others than those of one nobody knows.
    /// - Where nothing would be left one column stays: of the last table the rows belong to, that has one that is not freed, the first that is no key.
    ///   So the share of a color in SUMMARIZE(Sales, Products[Color], …) by ALL(Products) is one of the sales in the countries the color was sold to.
    /// </summary>
    public void Left(int group, ColumnSet removed, FilterContext context, List<Condition> conditions)
    {
        var (rows, by) = (RowsOf(group), chosen);
        if (by != null)
        {
            // Another filter of the same call counts as a condition as long as it is there.
            foreach (var other in others)
            {
                if (Array.Exists(context.Filters, f => ReferenceEquals(f, other)))
                    by = by.And(new ColumnSet().AddAll(other.Columns));
            }
        }
        ColumnStore[] made = [.. By.Where(c => !removed.Contains(c))];
        if (by == null || Table.Downs.Count > 0 && (Array.Exists(made, c => ReferenceEquals(c.Table, Table)) || Columns.Any(by.Contains)))
        {
            conditions.Add(new RowsCondition(new RowsFilter(rows, expansion).Seen));
            return;
        }
        var together = Table.Columns.Where(c => by.Contains(c) || Array.IndexOf(made, c) >= 0).ToList();
        foreach (var table in expansion.Tables.AsSpan(1))
        {
            if (Array.Exists(table.Columns, by.Contains) || Array.Exists(made, c => ReferenceEquals(c.Table, table)))
                together.Add(expansion.Over(table).From);
        }
        for (var i = expansion.Tables.Length - 1; i >= 0 && together.Count == 0; i--)
        {
            var table = expansion.Tables[i];
            var left = Array.FindAll(table.Columns, c => !removed.Contains(c));
            if (left.Length > 0)
                together.Add(Array.Find(left, c => !table.Downs.Exists(r => ReferenceEquals(r.To, c))) ?? left[0]);
        }
        conditions.Add(As(rows, [.. together]));
    }

    /// <summary>The rows that have in some columns, their own or those of tables they belong to, together what one of some rows has.</summary>
    Condition As(RowSet some, ColumnStore[] columns)
    {
        var readers = Array.ConvertAll(columns, c => new CodeReader(expansion, c));
        var codes = Array.ConvertAll(readers, reader =>
        {
            var own = new int[some.Total];
            for (var i = 0; i < own.Length; i++)
                own[i] = reader[some[i]];
            return own;
        });
        if (columns.Length == 1 && ReferenceEquals(columns[0].Table, Table))
        {
            var set = CodeSet.Of(columns[0], codes[0]);
            return new CodeCondition(set, set.Contains(0));
        }
        return new TupleCondition(new TupleIndex(codes, Array.ConvertAll(columns, c => c.Values.Length), some.Total), readers, Table);
    }

    /// <summary>For a table whose rows belong to some of this: those of them that belong to one of some rows.</summary>
    public Condition Above(Expansion table, RowSet some) =>
        new TupleCondition(new TupleIndex([some.ToArray(true)], [Table.Rows + 1], some.Total), [new CodeReader(table, Table)], table.Table);
}

/// <summary>
/// What a group of rows filters: every other table by the rows, whatever is freed of them, as a table among the filters of a CALCULATE does; the table
/// itself by what <see cref="RowGroups.Left"/> says.
/// </summary>
sealed class GroupFilter(RowGroups groups, int group, RowsFilter rows, ColumnSet? removed = null) : ContextFilter
{
    public override IEnumerable<ColumnStore> Columns => rows.Columns;
    public override bool IsEmpty => rows.IsEmpty;

    protected override ContextFilter? Left(ColumnSet columns)
    {
        var left = rows.Without(columns);
        return left == null ? null : ReferenceEquals(left, rows) ? this : new GroupFilter(groups, group, (RowsFilter)left, removed == null ? columns : removed.And(columns));
    }

    public override void Restrict(Expansion table, FilterContext context, List<Condition> conditions)
    {
        if (removed == null || !table.Reaches(groups.Table))
            rows.Restrict(table, context, conditions);
        else if (Rules(table, context))
        {
            if (ReferenceEquals(table.Table, groups.Table))
                groups.Left(group, removed, context, conditions);
            else
                conditions.Add(groups.Above(table, rows.Seen));
        }
    }

    /// <summary>
    /// Whether it says of the rows of a table itself which are left: then what it leaves of the tables these belong to does not count for them. It does
    /// where columns were freed, for its own table and for those whose rows belong to that one.
    /// </summary>
    public bool Rules(Expansion table, FilterContext context) => removed != null && table.Reaches(groups.Table)
        && !Array.Exists(table.Tables, t => !ReferenceEquals(t, table.Table) && !ReferenceEquals(t, groups.Table) && context.Expand(t).Reaches(groups.Table));
}

/// <summary>Leads from the filter of a group back to the rows the groups were made of.</summary>
sealed class GroupShadow(GroupSet groups, int group, ColumnSet? removed) : Shadow(() => [], removed)
{
    /// <summary>The filter without the difference that some columns make.</summary>
    public ContextFilter? Back(ContextFilter filter, ColumnSet columns)
    {
        var (set, of) = groups.Back(columns);
        return of == null ? filter : set.FilterOf(of[group], Removed);
    }
}
