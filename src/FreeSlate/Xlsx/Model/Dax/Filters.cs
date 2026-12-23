namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>Some columns of the model: those a filter is taken from.</summary>
sealed class ColumnSet
{
    readonly HashSet<ColumnStore> columns = [];

    public bool Everything { get; private init; }

    public static readonly ColumnSet All = new() { Everything = true };

    /// <summary>No column at all; nothing is ever added to it.</summary>
    public static readonly ColumnSet None = new();

    public ColumnSet Add(ColumnStore column)
    {
        columns.Add(column);
        return this;
    }

    public ColumnSet AddAll(IEnumerable<ColumnStore> more)
    {
        columns.UnionWith(more);
        return this;
    }

    public ColumnSet Add(TableStore table)
    {
        columns.UnionWith(table.Columns);
        return this;
    }

    /// <summary>A table with all its rows belong to.</summary>
    public ColumnSet Add(Expansion expansion)
    {
        foreach (var table in expansion.Tables)
            columns.UnionWith(table.Columns);
        return this;
    }

    public void Remove(ColumnStore column) => columns.Remove(column);

    public bool Contains(ColumnStore column) => Everything || columns.Contains(column);

    public bool IsEmpty => !Everything && columns.Count == 0;

    public ColumnSet And(ColumnSet other)
    {
        if (Everything || other.Everything)
            return All;
        var both = new ColumnSet();
        both.columns.UnionWith(columns);
        both.columns.UnionWith(other.columns);
        return both;
    }

    /// <summary>Whether both have the same columns.</summary>
    public bool Same(ColumnSet other) => ReferenceEquals(this, other) || Everything == other.Everything && columns.SetEquals(other.columns);

    /// <summary>Whether some column is in both.</summary>
    public bool Overlaps(ColumnSet other) => Everything ? !other.IsEmpty : other.Everything ? !IsEmpty : columns.Overlaps(other.columns);

    /// <summary>The columns that are in both.</summary>
    public ColumnSet Common(ColumnSet other)
    {
        if (Everything)
            return other;
        if (other.Everything || ReferenceEquals(this, other))
            return this;
        var common = new ColumnSet();
        common.columns.UnionWith(columns);
        common.columns.IntersectWith(other.columns);
        return common.IsEmpty ? None : common;
    }
}

/// <summary>
/// All the rows gone over, of which one has become a filter. ALLSELECTED goes back to them: in the place of what stands for the row at hand comes what
/// stands for every row (measured: ADDCOLUMNS(FILTER(VALUES(Products[Color]), Products[Color]<>"Red"), "a", CALCULATE([Total],
/// ALLSELECTED(Products[Color]))) gives the total of all but the red ones).
/// </summary>
class Shadow(Func<IReadOnlyList<ContextFilter>> make, ColumnSet? removed = null)
{
    /// <summary>That of rows ALLSELECTED knows nothing of (<see cref="RowScope.Forgotten"/>): nothing comes in their place.</summary>
    public static readonly Shadow Nothing = new(() => []);

    readonly Lazy<IReadOnlyList<ContextFilter>> made = new(make, false);

    /// <summary>The columns whose filters were taken away or replaced since.</summary>
    protected ColumnSet? Removed { get; private set; } = removed;

    /// <summary>What all rows together filter.</summary>
    public IReadOnlyList<ContextFilter> Filters => Removed == null ? made.Value : [.. made.Value.Select(f => f.Without(Removed)).OfType<ContextFilter>()];

    /// <summary>
    /// The same once a formula has set other filters of some columns: those stay when ALLSELECTED goes back (measured: over the pairs red of 2022 and
    /// blue of 2023 CALCULATE(CALCULATE([Total], ALLSELECTED(Products[Color])), Dates[Year] = 2023) is the total of red and blue in 2023 for both).
    /// </summary>
    Shadow Without(ColumnSet columns)
    {
        var copy = (Shadow)MemberwiseClone();
        copy.Removed = Removed == null ? columns : Removed.And(columns);
        return copy;
    }

    /// <summary>What becomes of the shadows of some filters when columns are taken away from all of them: of one that several share one again.</summary>
    public sealed class Changes(ColumnSet columns)
    {
        readonly List<(Shadow Before, Shadow After)> known = [];

        public Shadow Of(Shadow shadow)
        {
            var at = known.FindIndex(k => ReferenceEquals(k.Before, shadow));
            if (at < 0)
            {
                known.Add((shadow, shadow.Without(columns)));
                at = known.Count - 1;
            }
            return known[at].After;
        }
    }

    /// <summary>
    /// The filters without what rows at hand say of some columns, and with what all rows gone over filter instead, as a whole: also of other columns
    /// (measured: over the pairs red of 2022 and blue of 2023 ALLSELECTED(Products[Color]) is, for the red of 2022, the red of 2022 alone). What a
    /// formula has set stays.
    /// </summary>
    /// <param name="keys">For a block what each element filters of its own.</param>
    public static (FilterContext Filters, Key[] Keys) Back(FilterContext filters, Key[] keys, ColumnSet columns)
    {
        var (left, keysLeft, shadows) = (new List<ContextFilter>(), new List<Key>(), new List<Shadow>());
        var grouped = false;
        foreach (var filter in filters.Filters)
        {
            if (filter.Shadow is GroupShadow group)
            {
                var back = group.Back(filter, columns);
                if (back != null)
                    left.Add(back);
                grouped |= !ReferenceEquals(back, filter);
                continue;
            }
            var rest = filter.Shadow == null ? filter : filter.Without(columns);
            if (rest != null)
                left.Add(rest);
            if (!ReferenceEquals(rest, filter) && !shadows.Contains(filter.Shadow!))
                shadows.Add(filter.Shadow!);
        }
        foreach (var key in keys)
        {
            if (key.Groups != null)
            {
                keysLeft.Add(key.Back(columns));
                grouped |= !ReferenceEquals(keysLeft[^1], key);
                continue;
            }
            var rest = key.Shadow == null ? key : key.Without(columns);
            if (rest != null)
                keysLeft.Add(rest);
            if (!ReferenceEquals(rest, key) && !shadows.Contains(key.Shadow!))
                shadows.Add(key.Shadow!);
        }
        if (shadows.Count == 0 && !grouped)
            return (filters, keys);
        foreach (var shadow in shadows)
            left.AddRange(shadow.Filters);
        return (new FilterContext(filters.Store, [.. left], filters.Switches), [.. keysLeft]);
    }
}

/// <summary>A filter of the model: which values, which rows of values or which rows of a table are left to see.</summary>
abstract class ContextFilter
{
    /// <summary>For a filter that a row has become all the rows gone over; null for one that a formula has set.</summary>
    public Shadow? Shadow { get; private set; }

    /// <summary>The filter as one of the rows of a shadow.</summary>
    public ContextFilter Of(Shadow? shadow)
    {
        Shadow = shadow;
        return this;
    }

    /// <summary>The same filter, seen as one of the rows of another shadow.</summary>
    public ContextFilter Under(Shadow shadow) => ((ContextFilter)MemberwiseClone()).Of(shadow);

    /// <summary>The columns it says something of.</summary>
    public abstract IEnumerable<ColumnStore> Columns { get; }

    /// <summary>The columns by which it chooses: for rows of a table those the condition asked for that chose them, as far as that is known.</summary>
    public virtual IEnumerable<ColumnStore> Reasons => Columns;

    /// <summary>What is left of it without some columns; null where nothing is.</summary>
    public ContextFilter? Without(ColumnSet columns)
    {
        var left = Left(columns);
        return left == null || ReferenceEquals(left, this) ? left : left.Of(Shadow);
    }

    protected abstract ContextFilter? Left(ColumnSet columns);

    /// <summary>What it says of some columns; null where nothing.</summary>
    public ContextFilter? Only(ColumnSet columns)
    {
        if (columns.Everything)
            return this;
        var others = new ColumnSet();
        foreach (var column in Columns)
        {
            if (!columns.Contains(column))
                others.Add(column);
        }
        return others.IsEmpty ? this : Without(others);
    }

    /// <summary>What it means for the rows of a table.</summary>
    public abstract void Restrict(Expansion table, FilterContext context, List<Condition> conditions);

    /// <summary>Whether it lets nothing through.</summary>
    public abstract bool IsEmpty { get; }
}

/// <summary>A filter on one column.</summary>
sealed class CodesFilter(CodeSet codes) : ContextFilter
{
    public readonly CodeSet Codes = codes;

    public ColumnStore Column => Codes.Column;

    public override IEnumerable<ColumnStore> Columns => [Codes.Column];
    protected override ContextFilter? Left(ColumnSet columns) => columns.Contains(Codes.Column) ? null : this;
    public override bool IsEmpty => Codes.Codes.Length == 0;

    public override void Restrict(Expansion table, FilterContext context, List<Condition> conditions)
    {
        if (ReferenceEquals(Codes.Column.Table, table.Table))
            conditions.Add(new CodeCondition(Codes, Codes.Contains(0)));
    }
}

/// <summary>A filter on several columns at once: rows of values that go together, as "red of 2023 or blue of 2024".</summary>
sealed class TuplesFilter : ContextFilter
{
    readonly ColumnStore[] columns;
    readonly int[][] codes;
    readonly int count;
    readonly Dictionary<ulong, (int[] Places, TupleIndex Index)> parts = [];

    /// <param name="codes">For each column the code of each row; below zero for a value the column does not have.</param>
    public TuplesFilter(ColumnStore[] columns, int[][] codes, int count) => (this.columns, this.codes, this.count) = (columns, codes, count);

    public override IEnumerable<ColumnStore> Columns => columns;
    public override bool IsEmpty => count == 0;

    /// <summary>The filter for rows of codes of some columns: on one column the simpler one.</summary>
    public static ContextFilter Of(ColumnStore[] columns, int[][] codes, int count) =>
        columns.Length == 1 ? new CodesFilter(CodeSet.Of(columns[0], codes[0].AsSpan(0, count))) : new TuplesFilter(columns, codes, count);

    protected override ContextFilter? Left(ColumnSet without)
    {
        var left = Enumerable.Range(0, columns.Length).Where(i => !without.Contains(columns[i])).ToArray();
        return left.Length == 0 ? null : left.Length == columns.Length ? this : Of([.. left.Select(i => columns[i])], [.. left.Select(i => codes[i])], count);
    }

    public override void Restrict(Expansion table, FilterContext context, List<Condition> conditions)
    {
        var places = Enumerable.Range(0, columns.Length).Where(i => table.Reaches(columns[i].Table)).ToArray();
        // What only concerns tables that another one between here and there reaches comes with the rows seen in that.
        if (places.Length == 0 || table.IsAbove(context, [.. places.Select(i => columns[i].Table)]))
            return;
        var mask = 0UL;
        foreach (var place in places)
            mask |= 1UL << Math.Min(place, 63);
        (int[] Places, TupleIndex Index) part;
        lock (parts)
        {
            if (columns.Length > 63 || !parts.TryGetValue(mask, out part))
            {
                parts[mask] = part = (places, new TupleIndex([.. places.Select(i => codes[i])], [.. places.Select(i => columns[i].Values.Length)], count));
            }
        }
        conditions.Add(new TupleCondition(part.Index, [.. part.Places.Select(i => new CodeReader(table, columns[i]))], table.Table));
    }
}

/// <summary>
/// A filter by rows of a table, as a formula that names the whole table makes it: it says something of every table these rows belong to, by the
/// relationships there were when they were read. Where a formula sees the table by others later, only rows are left that belong to the same rows by
/// both (measured: CALCULATE([Total], FILTER(Sales, Sales[Qty] &gt; 5), USERELATIONSHIP(Sales[ShipDate], Dates[Date])) is the total of the sales that were
/// shipped on the day of the order; with ALL(Dates) of all).
/// </summary>
sealed class RowsFilter : ContextFilter
{
    public readonly RowSet Rows;
    readonly Expansion expansion;
    readonly ColumnSet? removed;
    RowSet? seen;

    public RowsFilter(RowSet rows, Expansion expansion, ColumnSet? removed = null) => (Rows, this.expansion, this.removed) = (rows, expansion, removed);

    public override IEnumerable<ColumnStore> Columns => expansion.Tables.SelectMany(t => t.Columns).Where(c => removed == null || !removed.Contains(c));
    public override bool IsEmpty => Rows.Total == 0;

    /// <summary>The columns by which the rows were chosen; null where nothing is known of it, or it is the rows themselves.</summary>
    public ColumnSet? Chosen { get; init; }

    public override IEnumerable<ColumnStore> Reasons => Chosen == null ? Columns : Columns.Where(Chosen.Contains);

    protected override ContextFilter? Left(ColumnSet columns)
    {
        var (touched, left) = (false, false);
        foreach (var column in Columns)
        {
            if (columns.Contains(column))
                touched = true;
            else
                left = true;
            if (touched && left)
                break;
        }
        return !touched ? this : !left ? null : new RowsFilter(Rows, expansion, removed == null ? columns : removed.And(columns)) { Chosen = Chosen };
    }

    /// <summary>
    /// The rows of the table the filter lets through: those it was made of and all that are the same in the columns it still speaks of. The one for
    /// keys without partner is among these where it is, blanks in all of them (measured: the products of no color with ALLEXCEPT(Products,
    /// Products[Color]) have the sales of unknown products as well).
    /// </summary>
    public RowSet Seen
    {
        get
        {
            if (seen != null)
                return seen;
            var table = expansion.Table;
            if (removed == null ? table.Twins == null : Array.Exists(table.Columns, c => !removed.Contains(c) && c.IsKey))
                return seen = Rows;
            int[] groups;
            var blank = Rows.Blank;
            if (removed == null)
                groups = table.Twins!;
            else
            {
                var codes = new List<int[]>();
                foreach (var other in expansion.Tables)
                {
                    foreach (var column in other.Columns)
                    {
                        if (!removed.Contains(column))
                            codes.Add(new CodeReader(expansion, column).ToArray());
                    }
                }
                Tuples.Groups(System.Runtime.InteropServices.CollectionsMarshal.AsSpan(codes), table.Rows, out groups);
                for (var i = 0; i < Rows.Count && !blank; i++)
                    blank = codes.TrueForAll(c => c[Rows[i]] == 0);
            }
            var there = new bool[table.Rows];
            for (var i = 0; i < Rows.Count; i++)
                there[groups[Rows[i]]] = true;
            var (list, count) = (new int[table.Rows], 0);
            for (var row = 0; row < table.Rows; row++)
            {
                if (there[groups[row]])
                    list[count++] = row;
            }
            return seen = new RowSet(table, list, count, blank);
        }
    }

    public override void Restrict(Expansion table, FilterContext context, List<Condition> conditions)
    {
        var own = expansion.Table;
        if (ReferenceEquals(own, table.Table))
        {
            if (Array.Exists(table.Apart(expansion), t => removed == null || Array.Exists(t.Columns, c => !removed.Contains(c))))
                conditions.Add(Together(table, Array.FindAll(expansion.Tables, table.Reaches)));
            else if (!Seen.IsEverything)
                conditions.Add(new RowsCondition(Seen));
            return;
        }
        // A table further up has its rows restricted itself.
        if (table.Reaches(own))
            return;
        var common = Array.FindAll(expansion.Tables, t => table.Reaches(t) && (removed == null || Array.Exists(t.Columns, c => !removed.Contains(c))));
        if (common.Length == 0)
            return;
        // Of tables that belong to one another the nearest says all.
        var near = Array.FindAll(common, t => !Array.Exists(common, o => o != t && context.Expand(o).Reaches(t)));
        if (!table.IsAbove(context, near))
            conditions.Add(Together(table, near));
    }

    /// <summary>What rows of a table have in some others, or in itself, goes together as in one of the filter's.</summary>
    TupleCondition Together(Expansion table, TableStore[] tables)
    {
        var readers = new List<(int[] Codes, int Width, CodeReader Reader)>();
        foreach (var other in tables)
        {
            if (removed == null ? other.Twins == null : Array.Exists(other.Columns, c => !removed.Contains(c) && c.IsKey))
            {
                var rows = ReferenceEquals(other, expansion.Table) ? null : expansion.RowsIn(other);
                readers.Add((Taken(rows, other.Rows), other.Rows + 1, new CodeReader(table, other)));
                continue;
            }
            foreach (var column in other.Columns)
            {
                if (removed == null || !removed.Contains(column))
                    readers.Add((Taken(new CodeReader(expansion, column).ToArray(), 0), column.Values.Length, new CodeReader(table, column)));
            }
        }
        var index = new TupleIndex([.. readers.Select(r => r.Codes)], [.. readers.Select(r => r.Width)], Rows.Total);
        return new TupleCondition(index, [.. readers.Select(r => r.Reader)], table.Table);
    }

    /// <summary>What an array says of the rows of the filter; without one the rows themselves.</summary>
    int[] Taken(int[]? all, int blank)
    {
        var taken = new int[Rows.Total];
        for (var i = 0; i < taken.Length; i++)
            taken[i] = all == null ? Rows[i] : Rows[i] < all.Length ? all[Rows[i]] : blank;
        return taken;
    }
}

/// <summary>
/// Reads for the rows of one table the codes of a column of this table or of one its rows belong to, or the row there.
/// </summary>
sealed class CodeReader
{
    readonly TableStore table;
    readonly int[]? codes;

    /// <summary>What each code of the table's own column stands for; null where it is what is read.</summary>
    readonly int[]? map;
    readonly int blank;

    /// <summary>How many codes the table's own column has, where it is what is read.</summary>
    readonly int width;

    public CodeReader(Expansion from, ColumnStore column)
    {
        table = from.Table;
        if (ReferenceEquals(column.Table, table))
        {
            (codes, width) = (column.Codes, column.Values.Length);
            return;
        }
        var (near, rows) = Near(from, column.Table);
        codes = near.From.Codes;
        map = new int[rows.Length];
        for (var i = 0; i < map.Length; i++)
            map[i] = column.Code(rows[i]);
    }

    /// <summary>Reads what stands in an array for each row.</summary>
    /// <param name="width">How many different numbers there can be.</param>
    public CodeReader(TableStore table, int[] codes, int width) => (this.table, this.codes, this.width) = (table, codes, width);

    public CodeReader(Expansion from, TableStore other)
    {
        table = from.Table;
        blank = other.Rows;
        if (ReferenceEquals(other, table))
            return;
        var (near, rows) = Near(from, other);
        (codes, map) = (near.From.Codes, rows);
    }

    /// <summary>The first relationship on the way to a table, and for each code of its column the row there.</summary>
    static (Relation Near, int[] Rows) Near(Expansion from, TableStore other)
    {
        var way = new Stack<Relation>();
        for (var at = other; !ReferenceEquals(at, from.Table); at = way.Peek().From.Table)
            way.Push(from.Over(at));
        var near = way.Pop();
        var rows = near.Partners;
        if (way.Count > 0)
        {
            rows = [.. rows];
            while (way.TryPop(out var next))
            {
                var partners = next.Partners;
                for (var i = 0; i < rows.Length; i++)
                    rows[i] = partners[next.From.Code(rows[i])];
            }
        }
        return (near, rows);
    }

    /// <summary>For the row behind the last what stands for a key without partner.</summary>
    public int this[int row] => row >= table.Rows ? blank : codes == null ? row : map == null ? codes[row] : map[codes[row]];

    /// <summary>Leads some rows one column on in an index: from what the columns before gave to what this one adds.</summary>
    public void Next(TupleIndex index, int column, RowSet rows, int[] ids)
    {
        // What a code leads to is looked up once for each code of the table's own column, where nothing came before.
        var list = rows.List;
        if (column == 0 && codes != null)
        {
            var next = new int[map?.Length ?? width];
            for (var code = 0; code < next.Length; code++)
                next[code] = index.Next(0, 0, map == null ? code : map[code]);
            if (list == null)
            {
                for (var i = 0; i < ids.Length; i++)
                    ids[i] = next[codes[i]];
            }
            else
            {
                for (var i = 0; i < ids.Length; i++)
                    ids[i] = next[codes[list[i]]];
            }
            return;
        }
        for (var i = 0; i < ids.Length; i++)
        {
            var row = list == null ? i : list[i];
            var code = codes == null ? row : map == null ? codes[row] : map[codes[row]];
            ids[i] = index.Next(column, ids[i], code);
        }
    }

    public int[] ToArray()
    {
        if (codes == null)
            return [.. Enumerable.Range(0, table.Rows)];
        if (map == null)
            return codes;
        var all = new int[codes.Length];
        for (var row = 0; row < all.Length; row++)
            all[row] = map[codes[row]];
        return all;
    }
}
