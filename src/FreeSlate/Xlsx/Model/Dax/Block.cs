namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// Many rows or cells a formula is calculated for at once. What differs from one to the next is the row of one or more tables the formula goes
/// over, or the filters: then for each of them a value, or a row, of some columns that is filtered (<see cref="Key"/>). All else is common to all:
/// what turns out to be the same for every element is made so at once, the filters as filters of all, the rows in the frame.
/// </summary>
sealed class Block
{
    public readonly Frame Frame;

    /// <summary>The filters common to all.</summary>
    public readonly FilterContext Filters;

    public readonly int Count;

    /// <summary>What each element filters of its own.</summary>
    public readonly Key[] Keys;

    /// <summary>The tables the elements are rows of: the place in the frame, and for each element the row; null for as many rows in their order.</summary>
    readonly (int Place, int[]? Rows)[] rows;

    /// <summary>Variables with a value for each element.</summary>
    readonly List<(int Place, BlockVariable Variable)> variables;

    readonly ulong rowMask;
    ulong variableMask;

    /// <summary>For a part of another block the elements there; for one with the same elements none.</summary>
    readonly Block? outer;
    readonly int[]? places;

    /// <summary>What was found out of the tables of the model for the filters and keys: blocks with the same share it.</summary>
    readonly Dictionary<TableStore, Grouping?> groupings;

    Block(Frame frame, FilterContext filters, int count, Key[] keys, (int Place, int[]? Rows)[] rows, List<(int Place, BlockVariable Variable)> variables, Block? outer, int[]? places,
        Dictionary<TableStore, Grouping?>? groupings = null)
    {
        (Frame, Count, this.variables, this.outer, this.places, this.groupings) = (frame, count, variables, outer, places, groupings ?? []);
        if (count > 0 && Array.Exists(keys, k => k.IsCommon))
        {
            filters = filters.With([], null, [.. keys.Where(k => k.IsCommon).Select(k => k.FilterAt(0))]);
            keys = Array.FindAll(keys, k => !k.IsCommon);
        }
        if (count > 0 && Array.Exists(rows, IsCommon))
        {
            foreach (var row in rows)
            {
                if (IsCommon(row))
                    frame.Rows[row.Place] = row.Rows == null ? 0 : row.Rows[0];
            }
            rows = Array.FindAll(rows, r => !IsCommon(r));
        }
        (Filters, Keys, this.rows) = (filters, keys, rows);
        foreach (var (place, _) in rows)
            rowMask |= Node.Bit(place);
        foreach (var (place, _) in variables)
            variableMask |= Node.Bit(place);

        bool IsCommon((int Place, int[]? Rows) row) => row.Rows == null ? count == 1 : IsSame(row.Rows);
    }

    /// <summary>Whether all numbers are the same.</summary>
    public static bool IsSame(int[] numbers) => numbers.Length > 0 && !numbers.AsSpan().ContainsAnyExcept(numbers[0]);

    /// <summary>The rows of a table, all under the same filters. The table stands at its place in the frame.</summary>
    public static Block Of(Frame frame, FilterContext filters, int place, int count) => new(frame, filters, count, [], [(place, null)], [], null, null);

    /// <summary>Cells that differ by what they filter.</summary>
    public static Block Of(Frame frame, FilterContext filters, Key[] keys, int count) => new(frame, filters, count, keys, [], [], null, null);

    /// <summary>The rows of a table that differ by what they filter too.</summary>
    public static Block Of(Frame frame, FilterContext filters, Key[] keys, int place, int count) => new(frame, filters, count, keys, [(place, null)], [], null, null);

    ulong? affected;

    /// <summary>The tables whose rows left to see the keys make others for each element.</summary>
    ulong Affected
    {
        get
        {
            if (affected != null)
                return affected.Value;
            var tables = 0UL;
            foreach (var key in Keys)
                tables |= key.Affects(Filters);
            affected = tables;
            return tables;
        }
    }

    /// <summary>Whether a part of the formula can have another value for each element.</summary>
    public bool Varies(Node node) => VariesByRow(node) || node.Reads != 0 && Keys.Length > 0 && (node.Reads & Affected) != 0;

    /// <summary>Whether it can for another reason than the filters.</summary>
    public bool VariesByRow(Node node) => Count != 1 && node.Changes || (node.Rows & rowMask) != 0 || (node.Variables & variableMask) != 0;

    /// <summary>Whether the elements are rows of the table at a place of the frame.</summary>
    public bool Has(int place) => Array.Exists(rows, r => r.Place == place);

    /// <summary>For each element the row of the table at a place; null for as many rows in their order.</summary>
    public int[]? RowsOf(int place) => Array.Find(rows, r => r.Place == place).Rows;

    /// <summary>Puts the frame at an element.</summary>
    public void MoveTo(int element)
    {
        foreach (var (place, rows) in rows)
            Frame.Rows[place] = rows == null ? element : rows[element];
        foreach (var (place, variable) in variables)
            Frame.Variables[place] = new Variable(variable, ElementIn(variable.Block, element));
    }

    /// <summary>Does something that moves the frame from element to element, and puts it back where it was.</summary>
    public void Aside(Action work)
    {
        var (rowsBefore, variablesBefore) = (Array.ConvertAll(rows, r => Frame.Rows[r.Place]), variables.ConvertAll(v => Frame.Variables[v.Place]));
        try
        {
            work();
        }
        finally
        {
            for (var i = 0; i < rowsBefore.Length; i++)
                Frame.Rows[rows[i].Place] = rowsBefore[i];
            for (var i = 0; i < variablesBefore.Count; i++)
                Frame.Variables[variables[i].Place] = variablesBefore[i];
        }
    }

    /// <summary>The filters an element is calculated under.</summary>
    public FilterContext FiltersAt(int element)
    {
        if (Keys.Length == 0)
            return Filters;
        var own = new ContextFilter[Keys.Length];
        for (var i = 0; i < own.Length; i++)
            own[i] = Keys[i].FilterAt(element);
        return Filters.With([], null, own);
    }

    /// <summary>Some of the elements, one of them as often as it is named.</summary>
    public Block Take(int[] elements) => new(Frame, Filters, elements.Length, Array.ConvertAll(Keys, k => k.Take(elements)), Taken(elements), [.. variables], this, elements);

    (int Place, int[]? Rows)[] Taken(int[] elements) => Array.ConvertAll(rows, r => (r.Place, (int[]?)(r.Rows == null ? elements : Array.ConvertAll(elements, e => r.Rows[e]))));

    /// <summary>The rows a table has for the elements: for each of them one of the table at a place, together with the element it is calculated for.</summary>
    public Block Over(int place, TableValue table, int[] elements, int[] tableRows)
    {
        Frame.Tables[place] = table;
        return new(Frame, Filters, elements.Length, Array.ConvertAll(Keys, k => k.Take(elements)), [.. Taken(elements), (place, tableRows)], [.. variables], this, elements);
    }

    /// <summary>The same elements in another frame or under other filters, without rows.</summary>
    public Block With(Frame frame, FilterContext filters, Key[] keys, bool keepRows) =>
        new(frame, filters, Count, keys, keepRows ? rows : [], keepRows ? [.. variables] : [], keepRows ? this : null, null,
            ReferenceEquals(filters, Filters) && ReferenceEquals(keys, Keys) ? groupings : null);

    public void Add(int place, BlockVariable variable)
    {
        variables.Add((place, variable));
        variableMask |= Node.Bit(place);
    }

    /// <summary>Makes a variable common to all, whose value is the same for every element.</summary>
    void Settle(int place, ModelValue value)
    {
        variables.RemoveAll(v => v.Place == place);
        variableMask = 0;
        foreach (var (other, _) in variables)
            variableMask |= Node.Bit(other);
        Frame.Variables[place] = new Variable(value);
    }

    public BlockVariable? Variable(int place)
    {
        for (var i = variables.Count - 1; i >= 0; i--)
        {
            if (variables[i].Place == place)
                return variables[i].Variable;
        }
        return null;
    }

    /// <summary>The element of an outer block that one of this is.</summary>
    public int ElementIn(Block block, int element)
    {
        for (var at = this; !ReferenceEquals(at, block); at = at.outer!)
        {
            if (at.places != null)
                element = at.places[element];
        }
        return element;
    }

    /// <summary>
    /// Goes over the elements in groups for which a part of the formula is the same: cells of one year, say, for what only looks at the dates. For
    /// each group its elements make a block, in which the part does not vary any more.
    /// </summary>
    /// <returns>Whether that is possible; false where each element is another.</returns>
    public bool Each(Node node, Action<Block, int[]> calculate)
    {
        if (node.Changes || Count < 2)
            return false;
        var codes = new List<int[]>();
        foreach (var key in Keys)
        {
            // Below zero stands a value the column does not have: a code like any other here.
            if ((node.Reads & key.Affects(Filters)) != 0)
                codes.Add(Tuples.Risen(key.Codes));
        }
        foreach (var (place, list) in rows)
        {
            if ((node.Rows & Node.Bit(place)) == 0)
                continue;
            if (list == null)
                return false;
            codes.Add(list);
        }
        var known = new List<(int Place, ModelValue[] Values)>();
        foreach (var place in variables.Select(v => v.Place).Distinct())
        {
            if ((node.Variables & Node.Bit(place)) == 0)
                continue;
            var values = new ModelValue[Count];
            Variable(place)!.CopyTo(this, values);
            known.Add((place, values));
            var (numbers, own) = (new Dictionary<ModelValue, int>(), new int[Count]);
            for (var i = 0; i < own.Length; i++)
            {
                if (!numbers.TryGetValue(values[i], out own[i]))
                    numbers[values[i]] = own[i] = numbers.Count;
            }
            codes.Add(own);
        }
        var count = Tuples.Groups(System.Runtime.InteropServices.CollectionsMarshal.AsSpan(codes), Count, out var groupOf);
        if (count == Count)
            return false;
        var (starts, elements) = Tuples.Sorted(groupOf, count);
        for (var group = 0; group < count; group++)
        {
            Frame.Run.Step();
            var own = elements[starts[group]..starts[group + 1]];
            var part = Take(own);
            foreach (var (place, values) in known)
                part.Settle(place, values[own[0]]);
            calculate(part, own);
        }
        return true;
    }

    /// <summary>Which element each row of a table counts for, where one pass over the rows can tell; null where it cannot.</summary>
    public Grouping? GroupingOf(TableStore table)
    {
        if (!groupings.TryGetValue(table, out var grouping))
            groupings[table] = grouping = Grouping.Of(this, table);
        return grouping;
    }
}

/// <summary>A variable with a value for each element of a block, calculated for all of them when the first is read.</summary>
sealed class BlockVariable(Block block, ScalarNode node)
{
    ModelValue[]? values;
    DaxException? error;

    /// <summary>The block it was written in.</summary>
    public Block Block => block;

    /// <summary>The values for all elements of the block it was written in.</summary>
    ModelValue[] Values
    {
        get
        {
            if (error != null)
                throw error;
            if (values != null)
                return values;
            var all = new ModelValue[block.Count];
            try
            {
                // It is read in the middle of something else, which goes on where it was.
                block.Aside(() => node.Fill(block, all));
            }
            catch (DaxException e) when (e.IsOfOne)
            {
                error = e;
                throw;
            }
            return values = all;
        }
    }

    /// <summary>The values for the elements of the block or of a part of it.</summary>
    public void CopyTo(Block part, ModelValue[] into)
    {
        var all = Values;
        for (var i = 0; i < part.Count; i++)
            into[i] = all[part.ElementIn(block, i)];
    }

    /// <summary>The value for the element the frame is at.</summary>
    public ModelValue At(int element, Frame frame)
    {
        if (values == null && error == null)
        {
            // An error in one of them is none for the others: then each is calculated when it is read.
            try
            {
                _ = Values;
            }
            catch (DaxException e) when (e.IsOfOne)
            {
            }
        }
        return values != null ? values[element] : node.Evaluate(frame, block.FiltersAt(element));
    }
}

/// <summary>The tables a part of a formula gives for the elements of a block, all at once.</summary>
/// <param name="table">The rows of all of them, one table's after the other's; of elements that have the same table, once.</param>
/// <param name="starts">Where the rows of each start, and at last where they end.</param>
/// <param name="of">For each element which of them is its own.</param>
sealed class BlockTable(TableValue table, int[] starts, int[] of)
{
    public readonly TableValue Table = table;

    /// <summary>For each element which table is its own.</summary>
    public readonly int[] Of = of;

    /// <summary>How many different tables there are.</summary>
    public int Count => starts.Length - 1;

    /// <summary>How many rows a table has.</summary>
    public int RowsOf(int table) => starts[table + 1] - starts[table];

    /// <summary>Where they start.</summary>
    public int StartOf(int table) => starts[table];

    /// <summary>For each row the table it belongs to.</summary>
    public int[] Owners()
    {
        var owners = new int[Table.Count];
        for (var table = 0; table < Count; table++)
            owners.AsSpan(starts[table], RowsOf(table)).Fill(table);
        return owners;
    }

    /// <summary>How many rows are looked at in one go at most, if one element does not have more.</summary>
    const int Most = 1 << 20;

    /// <summary>The rows of all elements, some elements after the others: for each row the element, and which row of <see cref="Table"/> it is.</summary>
    public IEnumerable<(int From, int To, int[] Elements, int[] Rows)> Pieces()
    {
        for (var from = 0; from < Of.Length;)
        {
            var (to, count) = (from, 0L);
            for (; to < Of.Length && (to == from || count + RowsOf(Of[to]) <= Most); to++)
                count += RowsOf(Of[to]);
            var (elements, rows) = (new int[count], new int[count]);
            var at = 0;
            for (var element = from; element < to; element++)
            {
                var (start, end) = (starts[Of[element]], starts[Of[element] + 1]);
                for (var row = start; row < end; row++, at++)
                    (elements[at], rows[at]) = (element, row);
            }
            yield return (from, to, elements, rows);
            from = to;
        }
    }

    /// <summary>What a formula gives for each row of each element, with the element.</summary>
    /// <param name="place">The place of the rows in the frame.</param>
    public IEnumerable<(int From, int To, int[] Elements, int[] Rows, ModelValue[] Values)> Values(Block block, int place, ScalarNode value)
    {
        foreach (var (from, to, elements, rows) in Pieces())
        {
            block.Frame.Run.Step();
            yield return (from, to, elements, rows, value.Values(block.Over(place, Table, elements, rows)));
        }
    }

    /// <summary>What a formula gives for each row, where it is the same for all elements that have the row.</summary>
    public ModelValue[] Common(Block block, int place, ScalarNode value) => value.Values(RowBlock.Over(block.Frame, block.Filters, place, Table));

    /// <summary>The tables with some of their rows.</summary>
    /// <param name="kept">Where these stand, in their order.</param>
    public BlockTable Take(int[] kept)
    {
        if (kept.Length == Table.Count)
            return this;
        var left = new int[starts.Length];
        for (int table = 0, at = 0; table < Count; table++)
        {
            while (at < kept.Length && kept[at] < starts[table + 1])
                at++;
            left[table + 1] = at;
        }
        return new BlockTable(Table.Take(kept), left, Of);
    }
}

/// <summary>What the elements of a block filter of one column, of a table or by groups of rows: each one value, one row or one group.</summary>
sealed class Key
{
    public readonly ColumnStore? Column;

    /// <summary>For each element the code of its value, its row of the table or the number of its group.</summary>
    public readonly int[] Codes;

    /// <summary>The table with all its rows belong to, whose rows the codes are; null for a column or groups.</summary>
    public readonly Expansion? Table;

    /// <summary>The groups the codes are the numbers of; null for a column or a table.</summary>
    public readonly GroupSet? Groups;

    /// <summary>Columns that are not filtered any more; for groups all whose filters were taken away since.</summary>
    readonly ColumnSet? removed;

    /// <summary>What ALLSELECTED puts in its place; groups know it themselves.</summary>
    public Shadow? Shadow { get; init; }

    bool? common;

    /// <summary>Whether it is the same for every element.</summary>
    public bool IsCommon => common ??= Block.IsSame(Codes);

    /// <summary>The tables whose rows left to see depend on it, as the bits of <see cref="Node.Reads"/>.</summary>
    public ulong Affects(FilterContext filters)
    {
        if (filters.Switches?.Both.Any() ?? false)
            return Node.Everything;
        var tables = 0UL;
        foreach (var table in filters.Store.Tables)
        {
            var expansion = filters.Expand(table);
            if (Column != null ? expansion.Reaches(Column.Table) : Groups?.Touches(expansion) ?? Array.Exists(Table!.Tables, expansion.Reaches))
                tables |= Node.Bit(table.Index);
        }
        return tables;
    }

    public Key(ColumnStore column, int[] codes) => (Column, Codes) = (column, codes);

    public Key(Expansion table, int[] rows, ColumnSet? removed = null) => (Table, Codes, this.removed) = (table, rows, removed);

    public Key(GroupSet groups, int[] numbers, ColumnSet? removed = null) => (Groups, Codes, this.removed) = (groups, numbers, removed);

    /// <summary>Whether it still filters all it did at first.</summary>
    public bool IsWhole => removed == null || Groups != null && !Groups.Columns.Any(removed.Contains);

    public IEnumerable<ColumnStore> Columns => Column != null ? [Column]
        : Groups == null ? new RowsFilter(RowSet.Everything(Table!.Table), Table, removed).Columns
        : removed == null ? Groups.Columns : Groups.Columns.Where(c => !removed.Contains(c));

    public Key Take(int[] elements) => With(Array.ConvertAll(elements, e => Codes[e]), Shadow);

    /// <summary>The same as one of the rows of another shadow.</summary>
    public Key Under(Shadow shadow) => With(Codes, shadow);

    Key With(int[] codes, Shadow? shadow) => Column != null ? new Key(Column, codes) { Shadow = shadow }
        : Groups != null ? new Key(Groups, codes, removed) : new Key(Table!, codes, removed) { Shadow = shadow };

    /// <summary>Groups without the difference that some columns make: what ALLSELECTED goes back to.</summary>
    public Key Back(ColumnSet columns)
    {
        var (set, of) = Groups!.Back(columns);
        return of == null ? this : new Key(set, Array.ConvertAll(Codes, code => of[code]), removed);
    }

    public ContextFilter FilterAt(int element)
    {
        var code = Codes[element];
        if (Column != null)
            return new CodesFilter(new CodeSet(Column, code < 0 ? [] : [code])).Of(Shadow);
        if (Groups != null)
            return Groups.FilterOf(code, removed)!;
        var table = Table!.Table;
        return new RowsFilter(code >= table.Rows ? new RowSet(table, [], 0, true) : new RowSet(table, [code], 1, false), Table, removed).Of(Shadow);
    }

    /// <summary>What is left of it without some columns; null where nothing is.</summary>
    public Key? Without(ColumnSet columns)
    {
        if (Column != null)
            return columns.Contains(Column) ? null : this;
        if (Groups != null)
        {
            var all = removed == null ? columns : removed.And(columns);
            return Groups.Columns.All(all.Contains) ? null : new Key(Groups, Codes, all);
        }
        var filter = new RowsFilter(RowSet.Everything(Table!.Table), Table, removed);
        var left = filter.Without(columns);
        return left == null ? null : ReferenceEquals(left, filter) ? this : new Key(Table, Codes, removed == null ? columns : removed.And(columns)) { Shadow = Shadow };
    }
}

/// <summary>
/// Which elements of a block the rows of a table count for: one pass over the rows then gives a sum, a count or an extreme for each of them, however
/// many there are.
/// </summary>
sealed class Grouping
{
    /// <summary>The rows that count for any element.</summary>
    public readonly RowSet Rows;

    /// <summary>For each of them the number of its group; -1 for none.</summary>
    public readonly int[] GroupOf;

    /// <summary>For each element the group whose rows are its own; -1 where no row is.</summary>
    public readonly int[] Groups;

    /// <summary>How many groups there are; one at least, where no element has any row too.</summary>
    public readonly int Count;

    Grouping(RowSet rows, int[] groupOf, int[] groups, int count) => (Rows, GroupOf, Groups, Count) = (rows, groupOf, groups, count);

    /// <summary>Gives every element what its group has; one without rows has a blank.</summary>
    public void Spread(ModelValue[] results, ModelValue[] values)
    {
        for (var i = 0; i < Groups.Length; i++)
            values[i] = Groups[i] < 0 ? default : results[Groups[i]];
    }

    /// <summary>Some of the rows.</summary>
    /// <param name="places">Where they stand among them, in their order.</param>
    public Grouping Take(int[] places)
    {
        if (places.Length == Rows.Count)
            return this;
        return new Grouping(new RowSet(Rows.Table, Array.ConvertAll(places, p => Rows[p]), places.Length, false), Array.ConvertAll(places, p => GroupOf[p]), Groups, Count);
    }

    public static Grouping? Of(Block block, TableStore table)
    {
        if (block.Filters.Switches?.Both.Any() ?? false)
            return null;
        var expansion = block.Filters.Expand(table);
        var readers = new List<CodeReader>();
        var codes = new List<int[]>();
        var widths = new List<int>();
        foreach (var key in block.Keys)
        {
            if (key.Column != null)
            {
                if (!expansion.Reaches(key.Column.Table))
                    continue;
                readers.Add(new CodeReader(expansion, key.Column));
                widths.Add(key.Column.Values.Length);
                codes.Add(key.Codes);
                continue;
            }
            if (key.Groups != null)
            {
                if (!key.Groups.Touches(expansion))
                    continue;
                if (!key.IsWhole || key.Groups.Owners(expansion, block.Filters) is not { } owners)
                    return null;
                readers.Add(new CodeReader(table, owners, key.Groups.Count + 1));
                widths.Add(key.Groups.Count + 1);
                codes.Add(key.Codes);
                continue;
            }
            var other = key.Table!.Table;
            if (expansion.Reaches(other) && key.IsWhole && other.Twins == null)
            {
                // Rows that belong to others by the relationships there are now than when they were read count for none.
                readers.Add(block.Filters.Expand(other).Agreeing(key.Table) is { } agree ? Agreed(expansion, other, agree) : new CodeReader(expansion, other));
                widths.Add(other.Rows + 2);
                codes.Add(key.Codes);
                continue;
            }
            // Rows of a table that only shares tables with this one, or that are not one of their kind, are looked at one by one.
            if (Array.Exists(key.Table.Tables, expansion.Reaches))
                return null;
        }
        var index = new TupleIndex([.. codes], [.. widths], block.Count);
        var rows = block.Filters.Visible(table);
        var groupOf = new int[rows.Count];
        if (readers.Count == 0)
            return new Grouping(rows, groupOf, index.Ids, Math.Max(index.Count, 1));
        for (var i = 0; i < readers.Count; i++)
            readers[i].Next(index, i, rows, groupOf);
        return new Grouping(rows, groupOf, index.Ids, Math.Max(index.Count, 1));
    }

    /// <summary>For each row of a table the row of another it belongs to, where that is one of some.</summary>
    static CodeReader Agreed(Expansion from, TableStore other, bool[] some)
    {
        var rows = ReferenceEquals(from.Table, other) ? [.. Enumerable.Range(0, other.Rows)] : from.RowsIn(other);
        return new CodeReader(from.Table, Array.ConvertAll(rows, row => row < some.Length && !some[row] ? other.Rows + 1 : row), other.Rows + 2);
    }
}
