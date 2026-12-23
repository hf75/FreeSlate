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

    /// <summary>What was found out of the tables of the model for the filters and keys, with sets and without: blocks with the same share it.</summary>
    readonly Dictionary<(TableStore Table, bool Sets), Grouping?> groupings;

    Block(Frame frame, FilterContext filters, int count, Key[] keys, (int Place, int[]? Rows)[] rows, List<(int Place, BlockVariable Variable)> variables, Block? outer, int[]? places,
        Dictionary<(TableStore, bool), Grouping?>? groupings = null)
    {
        (Frame, Count, this.variables, this.outer, this.places, this.groupings) = (frame, count, variables, outer, places, groupings ?? []);
        if (count > 0 && Array.Exists(keys, k => k.IsCommon))
        {
            filters = filters.With([], null, [.. keys.Where(k => k.IsCommon).Select(k => k.FilterAt(0))]);
            keys = Array.FindAll(keys, k => !k.IsCommon);
        }
        if (count > 0 && rows.Length > 0)
        {
            // What does not depend on a row is calculated at any: the first one.
            foreach (var row in rows)
                frame.Rows[row.Place] = row.Rows == null ? 0 : row.Rows[0];
            if (Array.Exists(rows, IsCommon))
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

    /// <summary>For each key the tables whose rows left to see it makes others.</summary>
    ulong[]? affected;

    /// <summary>Whether what a key filters makes a difference to a part of the formula.</summary>
    /// <param name="alone">Whether the part is calculated for single elements (<see cref="Sight.Sees"/>), and not under what several have in common.</param>
    bool Sees(Node node, int key, bool alone = false)
    {
        affected ??= Array.ConvertAll(Keys, k => k.Affects(Filters));
        foreach (var sight in node.Sights)
        {
            if (sight.Sees(Keys[key], affected[key], alone))
                return true;
        }
        return false;
    }

    /// <summary>How many rows the tables of all elements have at most that are made at once.</summary>
    const int Most = 1 << 22;

    /// <summary>Refuses more rows for all elements together than are held at once: then it is tried with fewer of them (<see cref="DaxException.IsOfMany"/>).</summary>
    public int Fits(long rows) =>
        Count == 1 || rows <= Most ? Frame.Run.Fits(rows) : throw new DaxException(DaxError.Limit, "The formula needs too many rows for all cells at once.");

    /// <summary>Whether a part of the formula can have another value for each element.</summary>
    public bool Varies(Node node)
    {
        if (VariesByRow(node))
            return true;
        for (var key = 0; key < Keys.Length && node.UsesFilters; key++)
        {
            if (Sees(node, key))
                return true;
        }
        return false;
    }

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

    /// <summary>Makes a variable common to all that is the same for every element.</summary>
    void Settle(int place)
    {
        var variable = Variable(place)!;
        variables.RemoveAll(v => v.Place == place);
        variableMask = 0;
        foreach (var (other, _) in variables)
            variableMask |= Node.Bit(other);
        Frame.Variables[place] = new Variable(variable, ElementIn(variable.Block, 0));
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

    /// <summary>What tells the elements apart for a part of the formula: for each reason a number of each element; null where every one is another.</summary>
    /// <param name="known">Takes the places of the variables among the reasons.</param>
    /// <param name="alone">Whether the part is calculated for single elements, and not under what they have in common.</param>
    List<int[]>? Apart(Node node, List<int>? known, bool alone)
    {
        if (node.Changes || Count < 2)
            return null;
        var codes = new List<int[]>();
        for (var key = 0; key < Keys.Length; key++)
        {
            // Below zero stands a value the column does not have: a code like any other here.
            if (Sees(node, key, alone))
                codes.Add(Tuples.Risen(Keys[key].Codes));
        }
        foreach (var (place, list) in rows)
        {
            if ((node.Rows & Node.Bit(place)) == 0)
                continue;
            if (list == null)
                return null;
            codes.Add(list);
        }
        foreach (var place in variables.Select(v => v.Place).Distinct())
        {
            if ((node.Variables & Node.Bit(place)) == 0)
                continue;
            codes.Add(Variable(place)!.Numbers(this));
            known?.Add(place);
        }
        return codes;
    }

    /// <summary>
    /// Goes over the elements in groups for which a part of the formula is the same: cells of one year, say, for what only looks at the dates. For
    /// each group its elements make a block, in which the part does not vary any more.
    /// </summary>
    /// <returns>Whether that is possible; false where each element is another.</returns>
    public bool Each(Node node, Action<Block, int[]> calculate)
    {
        var known = new List<int>();
        if (Apart(node, known, false) is not { } codes)
            return false;
        var count = Tuples.Groups(System.Runtime.InteropServices.CollectionsMarshal.AsSpan(codes), Count, out var groupOf);
        if (count == Count)
            return false;
        var (starts, elements) = Tuples.Sorted(groupOf, count);
        for (var group = 0; group < count; group++)
        {
            Frame.Run.Step();
            var own = elements[starts[group]..starts[group + 1]];
            var part = Take(own);
            foreach (var place in known)
                part.Settle(place);
            calculate(part, own);
        }
        return true;
    }

    /// <summary>One of all elements that are the same to a part of the formula: what is worked out for these holds for all.</summary>
    /// <param name="more">What tells the elements apart besides: for each a number.</param>
    /// <param name="firsts">Which elements they are.</param>
    /// <param name="of">For each element which of them it is like.</param>
    /// <returns>Null where all are different.</returns>
    public Block? Fewer(Node node, int[]? more, out int[] firsts, out int[] of)
    {
        (firsts, of) = ([], []);
        if (Apart(node, null, true) is not { } codes)
            return null;
        if (more != null)
            codes.Add(more);
        var count = Tuples.Groups(System.Runtime.InteropServices.CollectionsMarshal.AsSpan(codes), Count, out of);
        if (count == Count)
            return null;
        firsts = new int[count];
        for (int element = 0, next = 0; next < count; element++)
        {
            if (of[element] == next)
                firsts[next++] = element;
        }
        return Take(firsts);
    }

    /// <summary>
    /// Goes over the elements in groups with the same set, where a formula has made a set of values a filter for each, or with the same table in a
    /// variable: of several such reasons that with the fewest different ones.
    /// </summary>
    /// <returns>False where there is no such thing that the part of the formula sees, or each element has another.</returns>
    public bool Split(Node node, Action<Block, int[]> calculate)
    {
        var (codes, least, variable) = (Array.Empty<int>(), Count, -1);
        for (var key = 0; key < Keys.Length; key++)
        {
            if (Keys[key].Sets is { } sets && sets.Count < least && Sees(node, key))
                (codes, least) = (Keys[key].Codes, sets.Count);
        }
        foreach (var place in variables.Select(v => v.Place).Distinct())
        {
            if ((node.Variables & Node.Bit(place)) != 0 && Variable(place) is { IsTable: true } own && own.Numbers(this) is var numbers && own.Count < least)
                (codes, least, variable) = (numbers, own.Count, place);
        }
        if (codes.Length == 0)
            return false;
        var count = Tuples.Groups([codes], Count, out var groupOf);
        var (starts, elements) = Tuples.Sorted(groupOf, count);
        for (var group = 0; group < count; group++)
        {
            Frame.Run.Step();
            var own = elements[starts[group]..starts[group + 1]];
            var part = Take(own);
            if (variable >= 0)
                part.Settle(variable);
            calculate(part, own);
        }
        return true;
    }

    /// <summary>Which element each row of a table counts for, where one pass over the rows can tell; null where it cannot.</summary>
    /// <param name="sets">Whether several groups may make up what counts for an element (<see cref="Grouping.Unions"/>).</param>
    public Grouping? GroupingOf(TableStore table, bool sets = false)
    {
        sets &= Array.Exists(Keys, k => k.Sets != null);
        if (!groupings.TryGetValue((table, sets), out var grouping))
            groupings[(table, sets)] = grouping = Grouping.Of(this, table, sets);
        return grouping;
    }
}

/// <summary>A variable with a value or a table for each element of a block, calculated for all of them when the first is read.</summary>
sealed class BlockVariable(Block block, Node node)
{
    ModelValue[]? values;
    BlockTable? tables;
    TableValue?[] taken = [];
    DaxException? error;

    /// <summary>The block it was written in.</summary>
    public Block Block => block;

    public bool IsTable => node is TableNode;

    /// <summary>How many different tables there are, once somebody has asked for them.</summary>
    public int Count => Tables.Count;

    /// <summary>The values for all elements of the block it was written in.</summary>
    ModelValue[] Values => values ??= Made(() =>
    {
        var all = new ModelValue[block.Count];
        ((ScalarNode)node).Fill(block, all);
        return all;
    });

    /// <summary>The tables for all elements of the block it was written in.</summary>
    BlockTable Tables => tables ??= Made(() => ((TableNode)node).All(block));

    T Made<T>(Func<T> make) where T : class
    {
        if (error != null)
            throw error;
        T? made = null;
        try
        {
            // It is read in the middle of something else, which goes on where it was.
            block.Aside(() => made = make());
        }
        catch (DaxException e) when (e.IsOfOne)
        {
            error = e;
            throw;
        }
        return made!;
    }

    /// <summary>The values for the elements of the block or of a part of it.</summary>
    public void CopyTo(Block part, ModelValue[] into)
    {
        var all = Values;
        for (var i = 0; i < part.Count; i++)
            into[i] = all[part.ElementIn(block, i)];
    }

    /// <summary>The tables for the elements of the block or of a part of it.</summary>
    public BlockTable For(Block part) => new(Tables.Table, Tables.Starts, Numbers(part));

    /// <summary>For the elements of the block or of a part of it numbers that are the same where the variable is.</summary>
    public int[] Numbers(Block part)
    {
        var own = new int[part.Count];
        if (IsTable)
        {
            for (var i = 0; i < own.Length; i++)
                own[i] = Tables.Of[part.ElementIn(block, i)];
            return own;
        }
        var numbers = new Dictionary<ModelValue, int>();
        for (var i = 0; i < own.Length; i++)
        {
            var value = Values[part.ElementIn(block, i)];
            if (!numbers.TryGetValue(value, out own[i]))
                numbers[value] = own[i] = numbers.Count;
        }
        return own;
    }

    /// <summary>The value for the element the frame is at.</summary>
    public ModelValue At(int element, Frame frame) => Knows(() => Values) ? values![element] : ((ScalarNode)node).Evaluate(frame, block.FiltersAt(element));

    /// <summary>The table for the element the frame is at.</summary>
    public TableValue TableAt(int element, Frame frame)
    {
        if (!Knows(() => Tables))
            return ((TableNode)node).Evaluate(frame, block.FiltersAt(element));
        var number = tables!.Of[element];
        if (taken.Length == 0)
            taken = new TableValue?[tables.Count];
        return taken[number] ??= tables.Count == 1 ? tables.Table : tables.Table.Take([.. Enumerable.Range(tables.StartOf(number), tables.RowsOf(number))]);
    }

    /// <summary>By what the rows of a table were chosen.</summary>
    public ColumnSet? ChosenAt(int element, Frame frame) => ((TableNode)node).Chosen(frame, block.FiltersAt(element));

    /// <summary>Whether all could be calculated. An error in one of them is none for the others: then each is calculated when it is read.</summary>
    bool Knows(Func<object> all)
    {
        try
        {
            if (error == null)
                _ = all();
        }
        catch (DaxException e) when (e.IsOfOne)
        {
        }
        return error == null;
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

    /// <summary>Where the rows of each start, and at last where they end.</summary>
    public int[] Starts => starts;

    /// <summary>The tables of all elements of a block from those of its parts.</summary>
    /// <param name="parts">Each with the elements it is for.</param>
    public static BlockTable Joined(Schema schema, List<(BlockTable Tables, int[] Elements)> parts, Block block)
    {
        var (all, of) = (new List<int> { 0 }, new int[block.Count]);
        foreach (var (tables, elements) in parts)
        {
            var (first, rows) = (all.Count - 1, all[^1]);
            for (var table = 0; table < tables.Count; table++)
                all.Add(block.Fits((long)rows + tables.Starts[table + 1]));
            for (var i = 0; i < elements.Length; i++)
                of[elements[i]] = first + tables.Of[i];
        }
        return new BlockTable(GenerateNode.Joined(schema, parts.ConvertAll(p => p.Tables.Table), block.Frame.Run.Collation, true), [.. all], of);
    }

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

    /// <summary>
    /// One of all elements that have the same table and for which a formula gives the same for its rows: the rank among all customers is looked for in
    /// one list for each year, however many customers there are.
    /// </summary>
    /// <param name="own">The tables of these.</param>
    /// <param name="of">For each element which of them it is like; null where all are different, and then the block is the one there was.</param>
    public Block Fewer(Block block, Node value, out BlockTable own, out int[]? of)
    {
        if (block.Fewer(value, Of, out var firsts, out var likes) is not { } fewer)
        {
            (own, of) = (this, null);
            return block;
        }
        (own, of) = (new BlockTable(Table, starts, Array.ConvertAll(firsts, e => Of[e])), likes);
        return fewer;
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

/// <summary>What the elements of a block filter of one column, of a table, by groups of rows or by sets: each one value, one row, one group or one set.</summary>
sealed class Key
{
    public readonly ColumnStore? Column;

    /// <summary>For each element the code of its value, its row of the table or the number of its group or set.</summary>
    public readonly int[] Codes;

    /// <summary>The table with all its rows belong to, whose rows the codes are; null for others.</summary>
    public readonly Expansion? Table;

    /// <summary>The groups the codes are the numbers of; null for others.</summary>
    public readonly GroupSet? Groups;

    /// <summary>The sets the codes are the numbers of, which a formula has made; null for others.</summary>
    public readonly FilterSets? Sets;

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
            if (Column != null ? expansion.Reaches(Column.Table) : Groups?.Touches(expansion) ?? Sets?.Touches(expansion) ?? Array.Exists(Table!.Tables, expansion.Reaches))
                tables |= Node.Bit(table.Index);
        }
        return tables;
    }

    public Key(ColumnStore column, int[] codes) => (Column, Codes) = (column, codes);

    public Key(Expansion table, int[] rows, ColumnSet? removed = null) => (Table, Codes, this.removed) = (table, rows, removed);

    public Key(GroupSet groups, int[] numbers, ColumnSet? removed = null) => (Groups, Codes, this.removed) = (groups, numbers, removed);

    public Key(FilterSets sets, int[] numbers) => (Sets, Codes) = (sets, numbers);

    /// <summary>Whether it still filters all it did at first.</summary>
    public bool IsWhole => removed == null || Groups != null && !Groups.Columns.Any(removed.Contains);

    public IEnumerable<ColumnStore> Columns => Column != null ? [Column]
        : Sets != null ? Sets.Columns
        : Groups == null ? new RowsFilter(RowSet.Everything(Table!.Table), Table, removed).Columns
        : removed == null ? Groups.Columns : Groups.Columns.Where(c => !removed.Contains(c));

    /// <summary>What it filters of some columns; null where nothing.</summary>
    public Key? Only(ColumnSet columns)
    {
        var others = new ColumnSet().AddAll(Columns.Where(c => !columns.Contains(c)));
        return others.IsEmpty ? this : Without(others);
    }

    /// <summary>Whether all it filters are some columns.</summary>
    public bool IsIn(ColumnSet columns) => columns.Everything || !columns.IsEmpty && (Column != null ? columns.Contains(Column) : Columns.All(columns.Contains));

    public Key Take(int[] elements) => With(Array.ConvertAll(elements, e => Codes[e]), Shadow);

    /// <summary>The same as one of the rows of another shadow.</summary>
    public Key Under(Shadow shadow) => With(Codes, shadow);

    Key With(int[] codes, Shadow? shadow) => Column != null ? new Key(Column, codes) { Shadow = shadow }
        : Sets != null ? new Key(Sets, codes)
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
        if (Sets != null)
            return Sets.FilterOf(code);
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
        if (Sets != null)
            return Sets.Without(columns) is not { } rest ? null : rest == Sets ? this : new Key(rest, Codes);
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

    /// <summary>For each element the group whose rows are its own, or which of the <see cref="Unions"/>; -1 where no row is.</summary>
    public readonly int[] Groups;

    /// <summary>How many groups there are; one at least, where no element has any row too.</summary>
    public readonly int Count;

    /// <summary>Where a set of values is filtered for each element the groups that make up what counts; null where one group does.</summary>
    public readonly Unions? Unions;

    Grouping(RowSet rows, int[] groupOf, int[] groups, int count, Unions? unions = null) => (Rows, GroupOf, Groups, Count, Unions) = (rows, groupOf, groups, count, unions);

    /// <summary>Gives every element what its group has, or its groups together; one without rows has a blank.</summary>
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
        return new Grouping(new RowSet(Rows.Table, Array.ConvertAll(places, p => Rows[p]), places.Length, false), Array.ConvertAll(places, p => GroupOf[p]), Groups, Count, Unions);
    }

    /// <param name="sets">Whether an element may have the rows of several groups.</param>
    public static Grouping? Of(Block block, TableStore table, bool sets)
    {
        if (block.Filters.Switches?.Both.Any() ?? false)
            return null;
        var expansion = block.Filters.Expand(table);
        var readers = new List<CodeReader>();
        var codes = new List<int[]>();
        var widths = new List<int>();
        Key? united = null;
        foreach (var key in block.Keys)
        {
            if (key.Sets != null)
            {
                if (!key.Sets.Touches(expansion))
                    continue;
                if (!sets || united != null)
                    return null;
                united = key;
                continue;
            }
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
            // What is left of a row without some of its columns is looked at one by one.
            if (!key.IsWhole && Array.Exists(key.Table!.Tables, expansion.Reaches))
                return null;
            foreach (var (own, width, reader) in Together(expansion, key.Table!, key.Codes, block.Filters))
            {
                readers.Add(reader);
                widths.Add(width);
                codes.Add(own);
            }
        }
        var index = new TupleIndex([.. codes], [.. widths], block.Count);
        var rows = block.Filters.Visible(table);
        var groupOf = new int[rows.Count];
        for (var i = 0; i < readers.Count; i++)
            readers[i].Next(index, i, rows, groupOf);
        var grouping = new Grouping(rows, groupOf, index.Ids, Math.Max(index.Count, 1));
        return united == null ? grouping : grouping.United(united, expansion, block);
    }

    /// <summary>The same with a group for each member of the sets that are filtered besides; null where that is no way, or a long one.</summary>
    Grouping? United(Key key, Expansion table, Block block)
    {
        if (key.Sets!.For(table, block.Filters) is not var (members, readers))
            return null;
        var pairCount = Tuples.Groups([key.Codes, Tuples.Risen(Groups)], block.Count, out var pairOf);
        var (pairs, starts, sum) = (new (int Set, int Other)[pairCount], key.Sets.Starts, 0L);
        for (int element = 0, next = 0; next < pairCount; element++)
        {
            if (pairOf[element] != next)
                continue;
            pairs[next++] = (key.Codes[element], Groups[element]);
            sum += starts[key.Codes[element] + 1] - starts[key.Codes[element]];
        }
        // Where the sets are large and few, their rows are looked at for each sooner than their members for each element.
        if (sum > Math.Max(1L << 22, 2L * key.Sets.Count * Rows.Count))
            return null;
        var memberOf = new int[Rows.Count];
        for (var i = 0; i < readers.Length; i++)
            readers[i].Next(members, i, Rows, memberOf);
        var (width, count) = (Math.Max(members.Count, 1), 0);
        var few = (long)width * Count <= Math.Max(1 << 20, 4L * Rows.Count) ? new int[width * Count] : null;
        var many = few == null ? new Dictionary<long, int>() : null;
        for (var i = 0; i < memberOf.Length; i++)
        {
            if (memberOf[i] < 0 || GroupOf[i] < 0)
            {
                memberOf[i] = -1;
                continue;
            }
            var at = (long)GroupOf[i] * width + memberOf[i];
            ref var group = ref few != null ? ref few[at] : ref System.Runtime.InteropServices.CollectionsMarshal.GetValueRefOrAddDefault(many!, at, out _);
            if (group == 0)
                group = ++count;
            memberOf[i] = group - 1;
        }
        return new Grouping(Rows, memberOf, pairOf, Math.Max(count, 1), new Unions(starts, members.Ids, width, pairs, few, many));
    }

    /// <summary>
    /// What tells which rows of a table go together with some of another: the row there they belong to, or where they belong to none those of the nearest
    /// tables that rows of both belong to (as in <see cref="RowsFilter"/>). For each of these tables a number for each of the other rows, how many
    /// numbers there are, and what reads them for the rows here.
    /// </summary>
    /// <param name="read">The other table as it was when its rows were read.</param>
    /// <param name="rows">The rows there.</param>
    public static IEnumerable<(int[] Codes, int Width, CodeReader Reader)> Together(Expansion from, Expansion read, int[] rows, FilterContext filters)
    {
        var other = read.Table;
        if (from.Reaches(other))
        {
            var (reader, twins) = (new CodeReader(from, other), other.Twins);
            // Rows that belong to others now than when they were read count for none.
            var some = filters.Expand(other).Agreeing(read);
            if (some != null || twins != null)
            {
                reader = new CodeReader(from.Table, Array.ConvertAll(reader.ToArray(), row => row >= other.Rows ? row : some != null && !some[row] ? other.Rows + 1 : twins == null ? row : twins[row]),
                    other.Rows + 2);
            }
            yield return (twins == null ? rows : Array.ConvertAll(rows, row => row >= other.Rows ? row : twins[row]), other.Rows + 2, reader);
            yield break;
        }
        var common = Array.FindAll(read.Tables, from.Reaches);
        foreach (var near in common)
        {
            // Of tables that belong to one another the nearest says all.
            if (Array.Exists(common, t => t != near && filters.Expand(t).Reaches(near)))
                continue;
            var (there, twins, reader) = (read.RowsIn(near), near.Twins, new CodeReader(from, near));
            if (twins != null)
                reader = new CodeReader(from.Table, Array.ConvertAll(reader.ToArray(), row => row >= near.Rows ? row : twins[row]), near.Rows + 1);
            yield return (Array.ConvertAll(rows, row => (row >= there.Length ? near.Rows : there[row]) is var one && twins != null && one < near.Rows ? twins[one] : one), near.Rows + 1, reader);
        }
    }
}
