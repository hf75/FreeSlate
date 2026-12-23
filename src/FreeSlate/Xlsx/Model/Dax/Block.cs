namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// Many rows or cells a formula is calculated for at once. What differs from one to the next is the row of one or more tables the formula goes
/// over, or the filters: then for each of them a value, or a row, of some columns that is filtered (<see cref="Key"/>). All else is common to all.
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

    /// <summary>For a part of another block the elements there.</summary>
    readonly Block? whole;
    readonly int[]? places;

    Block(Frame frame, FilterContext filters, int count, Key[] keys, (int, int[]?)[] rows, List<(int, BlockVariable)> variables, Block? whole, int[]? places)
    {
        (Frame, Filters, Count, Keys, this.rows, this.variables, this.whole, this.places) = (frame, filters, count, keys, rows, variables, whole, places);
        foreach (var (place, _) in rows)
            rowMask |= Node.Bit(place);
        foreach (var (place, _) in variables)
            variableMask |= Node.Bit(place);
    }

    /// <summary>The rows of a table, all under the same filters. The table stands at its place in the frame.</summary>
    public static Block Of(Frame frame, FilterContext filters, int place, int count) => new(frame, filters, count, [], [(place, null)], [], null, null);

    /// <summary>Cells that differ by what they filter.</summary>
    public static Block Of(Frame frame, FilterContext filters, Key[] keys, int count) => new(frame, filters, count, keys, [], [], null, null);

    /// <summary>Whether a part of the formula can have another value for each element.</summary>
    public bool Varies(Node node) =>
        node.Changes || node.UsesFilters && Keys.Length > 0 || (node.Rows & rowMask) != 0 || (node.Variables & variableMask) != 0;

    /// <summary>Whether it can for another reason than the filters.</summary>
    public bool VariesByRow(Node node) => node.Changes || (node.Rows & rowMask) != 0 || (node.Variables & variableMask) != 0;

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
            Frame.Variables[place] = variable.At(this, element);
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

    /// <summary>Some of the elements.</summary>
    public Block Take(int[] elements) => new(Frame, Filters, elements.Length, Array.ConvertAll(Keys, k => k.Take(elements)),
        Array.ConvertAll(rows, r => (r.Place, (int[]?)(r.Rows == null ? elements : Array.ConvertAll(elements, e => r.Rows[e])))), [.. variables], this, elements);

    /// <summary>The same elements in another frame or under other filters, without rows.</summary>
    public Block With(Frame frame, FilterContext filters, Key[] keys, bool keepRows) =>
        new(frame, filters, Count, keys, keepRows ? rows : [], keepRows ? [.. variables] : [], null, null) { origin = keepRows ? this : null };

    /// <summary>The block whose variables this one has, where it is not itself a part.</summary>
    Block? origin;

    public void Add(int place, BlockVariable variable)
    {
        variables.Add((place, variable));
        variableMask |= Node.Bit(place);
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

    /// <summary>The element of an outer block that one of this is; -1 where this is no part of it.</summary>
    public int ElementIn(Block outer, int element)
    {
        for (var at = this; at != null; at = at.whole ?? at.origin)
        {
            if (ReferenceEquals(at, outer))
                return element;
            if (at.whole != null)
                element = at.places![element];
        }
        return -1;
    }

    Dictionary<TableStore, Grouping?>? groupings;

    /// <summary>Which element each row of a table counts for, where one pass over the rows can tell; null where it cannot.</summary>
    public Grouping? GroupingOf(TableStore table)
    {
        groupings ??= [];
        if (!groupings.TryGetValue(table, out var grouping))
            groupings[table] = grouping = Grouping.Of(this, table);
        return grouping;
    }
}

/// <summary>A variable with a value for each element of a block, calculated for all of them when the first is read.</summary>
sealed class BlockVariable(Block block, ScalarNode node, FilterContext filters)
{
    ModelValue[]? values;
    bool fails;

    /// <summary>The values for all elements of the block it was written in.</summary>
    public ModelValue[] Values
    {
        get
        {
            if (values != null)
                return values;
            var all = new ModelValue[block.Count];
            node.Fill(block, all);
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

    /// <summary>The variable as it is for one element of the block or of a part of it.</summary>
    public Variable At(Block part, int element)
    {
        var own = part.ElementIn(block, element);
        if (values == null && !fails)
        {
            // An error in one of them is none for the others: then each is calculated when it is read.
            try
            {
                _ = Values;
            }
            catch (DaxException e) when (e.Error == DaxError.Value)
            {
                fails = true;
            }
        }
        return values != null ? new Variable(values[own]) : new Variable(node, block.Keys.Length == 0 ? filters : block.FiltersAt(own));
    }
}

/// <summary>What the elements of a block filter of one column, or of a table: each one value or one row.</summary>
sealed class Key
{
    public readonly ColumnStore? Column;

    /// <summary>For each element the code of its value, or its row of the table.</summary>
    public readonly int[] Codes;

    /// <summary>The table with all its rows belong to, whose rows the codes are; null for a column.</summary>
    public readonly Expansion? Table;

    /// <summary>Columns of the table that are not filtered any more.</summary>
    readonly ColumnSet? removed;

    /// <summary>What ALLSELECTED puts in its place.</summary>
    public Shadow? Shadow { get; init; }

    public Key(ColumnStore column, int[] codes) => (Column, Codes) = (column, codes);

    public Key(Expansion table, int[] rows, ColumnSet? removed = null) => (Table, Codes, this.removed) = (table, rows, removed);

    /// <summary>Whether it says no more of its table than which row it is.</summary>
    public bool IsWhole => removed == null;

    public IEnumerable<ColumnStore> Columns => Column != null ? [Column] : new RowsFilter(RowSet.Everything(Table!.Table), Table, removed).Columns;

    public Key Take(int[] elements) => Column != null ? new Key(Column, Array.ConvertAll(elements, e => Codes[e])) { Shadow = Shadow }
        : new Key(Table!, Array.ConvertAll(elements, e => Codes[e]), removed) { Shadow = Shadow };

    public ContextFilter FilterAt(int element)
    {
        var code = Codes[element];
        if (Column != null)
            return new CodesFilter(new CodeSet(Column, code < 0 ? [] : [code])).Of(Shadow);
        var table = Table!.Table;
        return new RowsFilter(code >= table.Rows ? new RowSet(table, [], 0, true) : new RowSet(table, [code], 1, false), Table, removed).Of(Shadow);
    }

    /// <summary>What is left of it without some columns; null where nothing is.</summary>
    public Key? Without(ColumnSet columns)
    {
        if (Column != null)
            return columns.Contains(Column) ? null : this;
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
            var other = key.Table!.Table;
            if (expansion.Reaches(other) && key.IsWhole && other.Twins == null)
            {
                readers.Add(new CodeReader(expansion, other));
                widths.Add(other.Rows + 1);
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
}
