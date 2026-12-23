namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// The rows a formula is at, made filters: what CALCULATE does with them, and every measure. A row of a table of the model filters by all its columns
/// and all the rows it belongs to; of other tables the columns count that come from the model. A day frees its table of dates as it does among the
/// filters of a CALCULATE (<see cref="ContextParts.FreeDates"/>), of what is filtered outside and of the rows further out (measured:
/// CALCULATE(COUNTX(ALL(Dates[Date]), [Orders]), Dates[MonthNo] = 12) counts the days with orders of all months). The rows of a table in KEEPFILTERS
/// join the filters outside and free nothing.
/// For the groups of a SUMMARIZE the rows further out come first, and the group takes the place of what they say of the columns it filters: all of the
/// table and those its rows belong to (measured: for each region SUMX(SUMMARIZE(Sales, Dates[Year], "c", [Pieces sold]), [c]) is the sum of all
/// regions, but SUMX(SUMMARIZE(Products, Products[Color], "c", [Pieces sold]), [c]) its own).
/// </summary>
sealed class Transition(Transition.Row[] scopes)
{
    /// <summary>A row at hand.</summary>
    /// <param name="Behind">The places of the groups of a SUMMARIZE that were made for it.</param>
    public readonly record struct Row(RowScope Scope, int[] Behind)
    {
        public int Place => Scope.Place;
        public Schema Schema => Scope.Schema;

        /// <summary>Whether what it filters joins the filters there are.</summary>
        public bool Keeps => Scope.Keeps;

        /// <summary>What ALLSELECTED puts in its place.</summary>
        public Shadow Shadow(TableValue table) => Scope.Forgotten ? Dax.Shadow.Nothing : table.Shadow(Schema);

        /// <summary>The columns those groups filter; null where there are none.</summary>
        public ColumnSet? Covered(Frame frame)
        {
            ColumnSet? covered = null;
            foreach (var place in Behind)
            {
                if (frame.Tables[place].Covered is { } columns)
                    covered = covered == null ? columns : covered.And(columns);
            }
            return covered;
        }
    }

    /// <summary>The columns whose filters outside go, whichever rows are at hand.</summary>
    public ColumnSet Replaced => replaced ??= scopes.Aggregate(new ColumnSet(), (all, scope) => all.And(ReplacedBy(scope)));

    ColumnSet? replaced;

    static ColumnSet ReplacedBy(Row scope)
    {
        var columns = new ColumnSet();
        // What the groups of a SUMMARIZE say stays, and nothing goes for a table in KEEPFILTERS.
        if (scope.Keeps || scope.Behind.Length > 0)
            return columns;
        foreach (var table in scope.Schema.Parts)
            columns.Add(table);
        columns.AddAll(scope.Schema.Columns.Where(c => c.Part < 0).Select(c => c.Source).OfType<ColumnStore>());
        return Freed(scope.Schema, null) is { } days ? columns.And(days) : columns;
    }

    /// <summary>
    /// The columns whose filters outside may go for the rows at hand. Rows that are none but those these filters leave to see take none away: what they
    /// say themselves is as much at least.
    /// </summary>
    public ColumnSet Frees(Origins all) => scopes.Where(s => !s.Keeps && !all.IsWithin(s.Place)).Aggregate(ColumnSet.None, (some, scope) => some.And(FilterArgument.Filtered(scope.Schema)));

    /// <summary>
    /// The places of the rows, as bits: of those that make a difference. One does not where rows further in filter all its columns anew (for every
    /// customer the rank among all customers), or where what is calculated does not see them.
    /// </summary>
    /// <param name="unseen">The columns whose filters that does not see.</param>
    public ulong Rows(ColumnSet unseen)
    {
        var bits = 0UL;
        for (var i = scopes.Length - 1; i >= 0; i--)
        {
            var scope = scopes[i];
            if (scope.Schema.Parts.Length > 0 && !unseen.Everything || scope.Behind.Length > 0 || scope.Schema.Columns.Any(c => c.Source is { } source && !unseen.Contains(source)))
            {
                bits |= Node.Bit(scope.Place);
                foreach (var place in scope.Behind)
                    bits |= Node.Bit(place);
            }
            unseen = unseen.And(ReplacedBy(scope));
        }
        return bits;
    }

    public FilterContext Apply(Frame frame, FilterContext filters)
    {
        // The outermost first: a row further in filters the same columns anew.
        foreach (var scope in scopes)
        {
            var covered = scope.Covered(frame);
            var made = Of(scope, frame.Tables[scope.Place], frame.Rows[scope.Place], covered);
            filters = scope.Keeps ? filters.With([], null, made) : filters.With(made, Freed(scope.Schema, covered));
        }
        return filters;
    }

    /// <summary>The columns of the tables of dates whose day a row has; null where there is none.</summary>
    static ColumnSet? Freed(Schema schema, ColumnSet? covered)
    {
        ColumnSet? freed = null;
        foreach (var column in schema.Columns)
        {
            if (column is { Part: < 0, Source: { IsDateKey: true } day } && !(covered?.Contains(day) ?? false))
                (freed ??= new ColumnSet()).Add(day.Table);
        }
        return freed;
    }

    static List<ContextFilter> Of(Row scope, TableValue table, int row, ColumnSet? covered)
    {
        var made = new List<ContextFilter>(1);
        var (schema, shadow) = (scope.Schema, scope.Shadow(table));
        foreach (var part in table.Parts)
        {
            var own = part[row];
            made.Add(new RowsFilter(own >= part.Table.Rows ? new RowSet(part.Table, [], 0, true) : new RowSet(part.Table, [own], 1, false), part.Expansion).Of(shadow));
        }
        for (var i = 0; i < schema.Columns.Length; i++)
        {
            if (schema.Columns[i] is { Source: { } source, Part: < 0 } && table.Columns[i] is not RolledVector)
            {
                var code = Code(table.Columns[i], source, row);
                made.Add(new CodesFilter(new CodeSet(source, code < 0 ? [] : [code])).Of(shadow));
            }
        }
        if (covered == null)
            return made;
        var left = new List<ContextFilter>(made.Count);
        var shadows = new Shadow.Changes(covered);
        foreach (var filter in made)
        {
            if (filter.Without(covered) is { } rest)
                left.Add(ReferenceEquals(rest, filter) ? rest : rest.Under(shadows.Of(shadow)));
        }
        return left;
    }

    /// <summary>The code of a value in a column of the model; below zero where the column does not have it.</summary>
    public static int Code(Vector vector, ColumnStore source, int row) => ReferenceEquals(vector.Source, source) ? vector.Code(row) : source.Find(vector[row]);

    /// <summary>The same for a block: filters common to all, and what each element filters of its own.</summary>
    public (FilterContext Filters, Key[] Keys) Apply(Block block)
    {
        var (filters, keys) = (block.Filters, block.Keys);
        foreach (var scope in scopes)
        {
            var (place, schema) = (scope.Place, scope.Schema);
            var (table, covered) = (block.Frame.Tables[place], scope.Covered(block.Frame));
            var columns = scope.Keeps ? null : Freed(schema, covered) ?? new ColumnSet();
            if (!block.Has(place))
            {
                var common = Of(scope, table, block.Frame.Rows[place], covered);
                if (columns == null)
                {
                    filters = filters.With([], null, common);
                    continue;
                }
                foreach (var filter in common)
                    columns.AddAll(filter.Columns);
                filters = filters.With(common, columns);
                keys = Without(keys, columns);
                continue;
            }
            var rows = block.RowsOf(place);
            var shadow = scope.Shadow(table);
            var own = new List<Key>();
            foreach (var part in table.Parts)
            {
                var codes = new int[block.Count];
                for (var i = 0; i < codes.Length; i++)
                    codes[i] = part[rows == null ? i : rows[i]];
                own.Add(new Key(part.Expansion, codes) { Shadow = shadow });
            }
            for (var c = 0; c < schema.Columns.Length; c++)
            {
                if (schema.Columns[c] is { Source: { } source, Part: < 0 } && table.Columns[c] is not RolledVector)
                {
                    var (vector, codes) = (table.Columns[c], new int[block.Count]);
                    for (var i = 0; i < codes.Length; i++)
                        codes[i] = Code(vector, source, rows == null ? i : rows[i]);
                    own.Add(new Key(source, codes) { Shadow = shadow });
                }
            }
            var left = covered == null ? [.. own] : Without([.. own], covered);
            if (columns == null)
            {
                keys = [.. keys, .. left];
                continue;
            }
            foreach (var key in left)
                columns.AddAll(key.Columns);
            filters = filters.With([], columns);
            keys = [.. Without(keys, columns), .. left];
        }
        return (filters, keys);
    }

    public static Key[] Without(Key[] keys, ColumnSet columns)
    {
        if (keys.Length == 0 || columns.IsEmpty)
            return keys;
        var left = new List<Key>(keys.Length);
        Shadow.Changes? shadows = null;
        foreach (var key in keys)
        {
            if (key.Without(columns) is { } rest)
                left.Add(rest.Shadow == null ? rest : rest.Under((shadows ??= new Shadow.Changes(columns)).Of(rest.Shadow)));
        }
        return [.. left];
    }
}

/// <summary>What the arguments of a CALCULATE come to, before it is put into the filters.</summary>
sealed class ContextParts
{
    /// <summary>Filters that take the place of those on the same columns.</summary>
    public readonly List<ContextFilter> Added = [];

    /// <summary>Filters that join those there are: KEEPFILTERS.</summary>
    public readonly List<ContextFilter> Kept = [];

    public ColumnSet? Removed;

    /// <summary>Filters that can only be made once the others are there, and whether they join those there are.</summary>
    public readonly List<Func<FilterContext, (IReadOnlyList<ContextFilter> Filters, bool Keeps)>> Later = [];

    /// <summary>Relationships that are used, or filter otherwise than they do by themselves.</summary>
    public readonly List<(Relation Relation, Direction? Direction)> Switches = [];

    public void Remove(ColumnSet columns) => Removed = Removed == null ? columns : Removed.And(columns);

    /// <summary>What other arguments came to as well.</summary>
    public void Add(ContextParts other)
    {
        Added.AddRange(other.Added);
        Kept.AddRange(other.Kept);
        Later.AddRange(other.Later);
        Switches.AddRange(other.Switches);
        if (other.Removed != null)
            Remove(other.Removed);
    }

    /// <summary>
    /// A filter on the days of a table of dates takes the place of every filter on that table: the first of May of a year means the same whatever
    /// month was chosen. Such a table is one that is marked, or whose days other tables point to (measured).
    /// </summary>
    public void FreeDates()
    {
        foreach (var filter in Added)
            Free(filter.Columns);
    }

    public void Free(IEnumerable<ColumnStore> filtered)
    {
        foreach (var column in filtered)
        {
            if (column.IsDateKey)
                Remove(new ColumnSet().Add(column.Table));
        }
    }

    public FilterContext Apply(FilterContext filters)
    {
        if (Switches.Count > 0)
            filters = filters.With(Switch(filters.Switches));
        foreach (var later in Later)
        {
            var (made, keeps) = later(filters.With(Added, Removed, Kept));
            (keeps ? Kept : Added).AddRange(made);
        }
        Later.Clear();
        return Added.Count == 0 && Kept.Count == 0 && Removed == null ? filters : filters.With(Added, Removed, Kept);
    }

    Switches? Switch(Switches? before)
    {
        foreach (var (relation, direction) in Switches)
            before = direction is { } way ? Dax.Switches.Cross(before, relation, way) : Dax.Switches.Use(before, relation);
        return before;
    }

    /// <summary>The columns whose filters go.</summary>
    public ColumnSet Overridden
    {
        get
        {
            var columns = Removed == null ? new ColumnSet() : new ColumnSet().And(Removed);
            foreach (var filter in Added)
                columns.AddAll(filter.Columns);
            return columns;
        }
    }
}

/// <summary>An argument of CALCULATE that sets, joins or removes filters.</summary>
abstract class FilterArgument : Node
{
    /// <summary>Whether it stands in KEEPFILTERS.</summary>
    public bool Keeps;

    public abstract void AddTo(ContextParts parts, Frame frame, FilterContext filters);

    /// <summary>Columns whose filters outside go, whatever the argument gives.</summary>
    public virtual ColumnSet Replaced => ColumnSet.None;

    /// <summary>How many rows or values one element can have at most, where what the argument filters is a set of these; zero where it is not.</summary>
    public virtual int Most => 0;

    /// <summary>All columns whose filters outside may go: more than <see cref="Replaced"/>, which has those that go for sure.</summary>
    public abstract ColumnSet Frees(Origins all);

    /// <summary>The columns of the model that the rows of a table filter, with all of a table of dates whose days are among them.</summary>
    public static ColumnSet Filtered(Schema schema) => schema.Parts.Aggregate(Days(schema.Columns.Where(c => c.Part < 0).Select(c => c.Source).OfType<ColumnStore>()), (some, table) => some.And(AllSelectedNode.Above(table)));

    protected static ColumnSet Days(IEnumerable<ColumnStore> columns)
    {
        var all = new ColumnSet();
        foreach (var column in columns)
        {
            all.Add(column);
            if (column.IsDateKey)
                all.Add(column.Table);
        }
        return all;
    }

    /// <summary>What it filters for each element of a block, as sets, and for each element the number of its own; null where each has to be asked for by itself.</summary>
    public virtual (FilterSets Sets, int[] Of)? Sets(Block block) => null;

    /// <summary>What the argument gives where it is the same for the whole run is worked out once.</summary>
    protected IReadOnlyList<ContextFilter> Known(Frame frame, FilterContext filters, Func<Frame, FilterContext, IReadOnlyList<ContextFilter>> make)
    {
        if (UsesFilters || Changes || Rows != 0 || Variables != 0 || Follows && filters.Switches != null)
            return make(frame, filters);
        if (!frame.Run.Constant.TryGetValue(this, out var known))
            frame.Run.Constant[this] = known = make(frame, filters);
        return known;
    }
}

/// <summary>A condition on columns, Products[Color] = "red": a filter of the values for which it holds.</summary>
sealed class ConditionArgument : FilterArgument
{
    readonly ColumnStore[] columns;
    readonly int place;
    readonly ScalarNode condition;

    public ConditionArgument(ColumnStore[] columns, int place, ScalarNode condition)
    {
        (this.columns, this.place, this.condition) = (columns, place, Uses(condition));
        // The row of the condition is its own.
        if (place < 63)
            Rows &= ~Bit(place);
    }

    public override ColumnSet Replaced => Keeps ? ColumnSet.None : new ColumnSet().AddAll(columns);

    public override int Most => columns.Length == 1 ? columns[0].Values.Length : columns[0].Table.Rows;

    public override ColumnSet Frees(Origins all) => Keeps ? ColumnSet.None : Days(columns);

    public override (FilterSets, int[])? Sets(Block block)
    {
        var values = AllNode.Of(columns, block.Frame.Run);
        try
        {
            var met = FilterNode.Meeting(condition, block, place, new BlockTable(values, [0, values.Count], new int[block.Count]), false);
            return (new FilterSets(columns, Array.ConvertAll(met.Table.Columns, c => c.Codes(met.Table.Count, block.Frame.Run.Collation)), met.Starts), met.Of);
        }
        catch (DaxException e) when (e.IsOfOne)
        {
            // Whether an error counts the other filters say.
            return null;
        }
    }

    public override void AddTo(ContextParts parts, Frame frame, FilterContext filters)
    {
        try
        {
            (Keeps ? parts.Kept : parts.Added).AddRange(Known(frame, filters, (f, c) => Of(f, c, AllNode.Of(columns, f.Run))));
        }
        catch (DaxException e) when (e.Error == DaxError.Value)
        {
            // An error counts only where the other filters leave a value it comes from (measured: CALCULATE(COUNTROWS(T), T[Id] = 7,
            // VALUE(T[Txt]) = 12) is 1 although other texts are no numbers).
            parts.Later.Add((context => (Of(frame, filters, AllNode.Distinct(columns, context.With([], new ColumnSet().AddAll(columns)).Visible(columns[0].Table), true)), Keeps)));
        }
    }

    IReadOnlyList<ContextFilter> Of(Frame frame, FilterContext filters, TableValue values)
    {
        var kept = RowBlock.Meeting(condition, frame, filters, place, values);
        return [TuplesFilter.Of(columns, Array.ConvertAll(values.Columns, c => Array.ConvertAll(kept, row => c.Code(row))), kept.Length)];
    }
}

/// <summary>A table: a filter of the rows it has.</summary>
sealed class TableArgument : FilterArgument
{
    public readonly TableNode Table;

    public TableArgument(TableNode table)
    {
        Table = Uses(table);
        // Rows of a table filter by all the rows they belong to.
        Follows |= table.Schema.Parts.Length > 0;
    }

    // A table that a formula says other relationships of may belong to others than now: only its own columns are sure.
    public override ColumnSet Replaced => Keeps ? ColumnSet.None : new ColumnSet().AddAll(Table.Schema.Columns.Select(c => c.Source).OfType<ColumnStore>());

    // Of rows that the filters outside leave to see each has what these ask for.
    public override ColumnSet Frees(Origins all) => Keeps || all.Of(Table) is { IsWithin: true } ? ColumnSet.None : Filtered(Table.Schema);

    public override void AddTo(ContextParts parts, Frame frame, FilterContext filters) => Add(parts, Known(frame, filters, (f, c) =>
    {
        var rows = Table.Evaluate(f, c);
        // By what rows were chosen is only asked where rows are put into groups.
        return Of(Table.Schema, rows, f.Run.Store.Groups && Table.Schema.Parts.Length == 1 ? Table.Chosen(f, c) : null);
    }));

    /// <summary>The columns of the model a table filters by themselves, and where they stand in it; rows of one table of the model speak for all of theirs.</summary>
    static (ColumnStore[] Columns, int[] Places) Loose(Schema schema)
    {
        var (columns, places) = (new List<ColumnStore>(), new List<int>());
        for (var i = 0; i < schema.Columns.Length; i++)
        {
            var info = schema.Columns[i];
            if (info.Source is not { } source || info.Part >= 0 && schema.Parts.Length == 1 || columns.Contains(source))
                continue;
            columns.Add(source);
            places.Add(i);
        }
        return ([.. columns], [.. places]);
    }

    static int[] CodesOf(Vector vector, ColumnStore source, int count)
    {
        var (codes, same) = (new int[count], ReferenceEquals(vector.Source, source));
        for (var row = 0; row < count; row++)
            codes[row] = same ? vector.Code(row) : source.Find(vector[row]);
        return codes;
    }

    public override int Most
    {
        get
        {
            var (columns, _) = Loose(Table.Schema);
            if (Table.Schema.Parts.Length == 1)
                return columns.Length > 0 ? 0 : Table.Schema.Parts[0].Rows + 1;
            return columns.Length == 0 ? 0 : columns.Length == 1 ? columns[0].Values.Length : columns.Max(c => c.Table.Rows) + 1;
        }
    }

    public override (FilterSets, int[])? Sets(Block block)
    {
        var all = Table.All(block);
        var (columns, places) = Loose(Table.Schema);
        if (columns.Length > 0)
            return (new FilterSets(columns, [.. columns.Select((c, i) => CodesOf(all.Table.Columns[places[i]], c, all.Table.Count))], all.Starts), all.Of);
        ColumnSet?[]? chosen = null;
        if (block.Frame.Run.Store.Groups)
        {
            chosen = new ColumnSet?[all.Count];
            block.Aside(() =>
            {
                var known = new bool[all.Count];
                for (var i = 0; i < block.Count; i++)
                {
                    if (known[all.Of[i]])
                        continue;
                    block.MoveTo(i);
                    (chosen[all.Of[i]], known[all.Of[i]]) = (Table.Chosen(block.Frame, block.FiltersAt(i)), true);
                }
            });
        }
        return (new FilterSets(all.Table.Parts[0], all.Starts, chosen), all.Of);
    }

    /// <summary>Puts what the table filters to the others.</summary>
    public void Add(ContextParts parts, IReadOnlyList<ContextFilter> made) => (Keeps ? parts.Kept : parts.Added).AddRange(made);

    /// <summary>What a table filters: all rows of the tables of the model it is made of, and the columns that come from the model.</summary>
    /// <param name="chosen">The columns by which the rows of the model were chosen, where it is known (<see cref="TableNode.Chosen"/>).</param>
    public static IReadOnlyList<ContextFilter> Of(Schema schema, TableValue table, ColumnSet? chosen = null)
    {
        var (columns, places) = Loose(schema);
        int[][] codes = [.. columns.Select((c, i) => CodesOf(table.Columns[places[i]], c, table.Count))];
        if (schema.Parts.Length == 1)
        {
            var rows = RowSet.Of(table.Parts[0]);
            var whole = new RowsFilter(rows, table.Parts[0].Expansion) { Chosen = chosen };
            return columns.Length == 0 ? [whole] : [whole, TuplesFilter.Of(columns, codes, table.Count)];
        }
        return columns.Length == 0 ? [] : [TuplesFilter.Of(columns, codes, table.Count)];
    }
}

/// <summary>ALL and REMOVEFILTERS among the arguments of CALCULATE: filters that go.</summary>
sealed class RemovingArgument : FilterArgument
{
    /// <summary>The table whose columns are freed, with all tables its rows belong to; null for single columns or everything.</summary>
    readonly TableStore? table;

    /// <summary>The columns freed, or with a table those that are not.</summary>
    readonly ColumnStore[] columns;

    public RemovingArgument(TableStore? table, ColumnStore[] columns) => (this.table, this.columns) = (table, columns);

    public override ColumnSet Replaced => table != null ? new ColumnSet().AddAll(table.Columns.Except(columns)) : columns.Length == 0 ? ColumnSet.All : new ColumnSet().AddAll(columns);

    public override ColumnSet Frees(Origins all) => Freed(all.Filters);

    ColumnSet Freed(FilterContext filters)
    {
        if (table == null)
            return Replaced;
        var freed = new ColumnSet().Add(filters.Expand(table));
        foreach (var column in columns)
            freed.Remove(column);
        return freed;
    }

    public override void AddTo(ContextParts parts, Frame frame, FilterContext filters) => parts.Remove(Freed(filters));
}

/// <summary>
/// ALL and its kin in KEEPFILTERS: what is filtered stays, and nothing is filtered (measured: with Products[Color] = "Red" outside,
/// CALCULATE(COUNTROWS(Products), KEEPFILTERS(ALL(Products))) counts the red ones, and without it ISFILTERED(Products[Color]) is FALSE there).
/// </summary>
sealed class NoArgument : FilterArgument
{
    public override ColumnSet Frees(Origins all) => ColumnSet.None;

    public override void AddTo(ContextParts parts, Frame frame, FilterContext filters)
    {
    }
}

/// <summary>USERELATIONSHIP and CROSSFILTER.</summary>
sealed class SwitchArgument(Relation relation, Direction? direction) : FilterArgument
{
    public override ColumnSet Frees(Origins all) => ColumnSet.None;

    public override void AddTo(ContextParts parts, Frame frame, FilterContext filters) => parts.Switches.Add((relation, direction));
}

/// <summary>What a CALCULATE changes of the filters: the rows at hand become filters, then its arguments set theirs.</summary>
sealed class ContextChange
{
    readonly Transition? transition;
    readonly FilterArgument[] arguments;

    /// <summary>What the arguments depend on that are worked out under the filters outside.</summary>
    readonly PartsNode given;

    public ContextChange(Transition? transition, FilterArgument[] arguments) =>
        (this.transition, this.arguments, given) = (transition, arguments, new PartsNode(arguments.Where(a => a is not SelectedArgument)));

    /// <summary>Says of a part of a formula what it depends on that calculates another under the changed filters.</summary>
    /// <param name="inside">The other part.</param>
    public void Depend(Node node, Node inside)
    {
        node.DependOn(given);
        var (selects, rows) = (Array.Exists(arguments, a => a is SelectedArgument), 0UL);
        node.Selects |= selects;
        node.Rows |= inside.Rows;
        node.Variables |= inside.Variables;
        node.DependOn(inside, sight =>
        {
            // What ALLSELECTED goes back to are the filters outside.
            var unseen = selects ? ColumnSet.None : arguments.Aggregate(sight.Unseen, (all, argument) => all.And(argument.Replaced));
            if (transition != null)
            {
                rows |= transition.Rows(unseen);
                unseen = unseen.And(transition.Replaced);
            }
            // Under other relationships the filters reach other tables.
            return sight with { Tables = IsSwitching ? Node.Everything : sight.Tables, Unseen = unseen };
        });
        node.Rows |= rows;
    }

    /// <summary>Whether it leaves the filters as they are.</summary>
    public bool IsNothing => transition == null && arguments.Length == 0;

    /// <summary>What a part of a formula rests on that calculates another under the changed filters.</summary>
    /// <param name="inside">The other part.</param>
    public Origin? From(Origins all, Node inside)
    {
        var (frees, parts) = (arguments.Aggregate(transition?.Frees(all) ?? ColumnSet.None, (some, argument) => some.And(argument.Frees(all))), new ContextParts());
        foreach (var argument in arguments)
        {
            if (argument is SwitchArgument)
                argument.AddTo(parts, null!, all.Filters);
        }
        // Rows of a table that were read by other relationships than the formula sees now say nothing sure of the tables these lead to.
        if (parts.Switches.Count > 0 && Array.Exists(arguments, a => a is TableArgument { Table.Schema.Parts.Length: > 0 }))
            frees = ColumnSet.All;
        return all.Under(parts.Apply(all.Filters), frees, inside);
    }

    /// <summary>Whether it says something of relationships.</summary>
    public bool IsSwitching => Array.Exists(arguments, a => a is SwitchArgument);

    /// <param name="without">Arguments that are looked at in another way.</param>
    ContextParts Parts(Frame frame, FilterContext filters, FilterArgument[]? without = null)
    {
        // The arguments are worked out under the filters outside, not under one another's.
        var parts = new ContextParts();
        foreach (var argument in arguments)
        {
            if (without == null || Array.IndexOf(without, argument) < 0)
                argument.AddTo(parts, frame, filters);
        }
        parts.FreeDates();
        return parts;
    }

    /// <summary>ALLSELECTED looks at what the rows at hand have become, before the other arguments set their filters.</summary>
    (FilterContext Filters, Key[] Keys) Selected(FilterContext filters, Key[] keys)
    {
        foreach (var argument in arguments)
        {
            if (argument is SelectedArgument selected)
                (filters, keys) = Shadow.Back(filters, keys, selected.Speaks(filters));
        }
        return (filters, keys);
    }

    public FilterContext Apply(Frame frame, FilterContext filters)
    {
        var (changed, _) = Selected(transition == null ? filters : transition.Apply(frame, filters), []);
        return Parts(frame, filters).Apply(changed);
    }

    /// <summary>
    /// Does something under the changed filters for the elements of a block: for all at once, or part by part. Where an argument filters a set of values or
    /// rows, which is another for some, the sets of many elements are made together and stand in the block as what these filter.
    /// </summary>
    /// <param name="work">Takes a block and the elements it is for; null for all.</param>
    /// <returns>False where the arguments are others for each element.</returns>
    public bool Apply(Block block, Action<Block, int[]?> work)
    {
        if (!block.Varies(given))
        {
            work(Changed(block, [], [])!, null);
            return true;
        }
        var varying = Array.FindAll(arguments, a => a is not SelectedArgument && block.Varies(a));
        return Array.TrueForAll(varying, a => a.Most > 0) && Together(block, varying, work) || block.Each(given, (part, elements) => work(Changed(part, [], [])!, elements));
    }

    /// <summary>How many members the sets that are made together have, more or less, where one alone does not have more.</summary>
    const int Most = 1 << 21;

    bool Together(Block block, FilterArgument[] varying, Action<Block, int[]?> work)
    {
        // One of all elements with the same arguments is enough.
        var some = block.Fewer(given, null, out _, out var of) ?? block;
        if (ReferenceEquals(some, block))
            of = [.. Enumerable.Range(0, block.Count)];
        // As many at once as surely fit; how many members they have says how many come next.
        var size = Math.Max(1L, Most / varying.Max(a => a.Most));
        int[] starts = [], places = [];
        for (int from = 0, to; from < some.Count; from = to)
        {
            to = some.Count - from <= size + size / 4 ? some.Count : from + (int)size;
            if (from == 0 && to == some.Count)
            {
                if (Keys(some, out _) is { } all && Changed(block, varying, Array.ConvertAll(all, k => new Key(k.Sets, Array.ConvertAll(of, e => k.Of[e])))) is { } changed)
                    work(changed, null);
                else
                    return false;
                return true;
            }
            if (from == 0)
                (starts, places) = Tuples.Sorted(of, some.Count);
            var few = some.Take([.. Enumerable.Range(from, to - from)]);
            (FilterSets Sets, int[] Of)[]? sets;
            long members;
            try
            {
                sets = Keys(few, out members);
            }
            catch (DaxException e) when (e.IsOfMany && few.Count > 1)
            {
                (to, size) = (from, Math.Max(1, few.Count / 8));
                continue;
            }
            var elements = places[starts[from]..starts[to]];
            var part = block.Take(elements);
            if (sets != null && Changed(part, varying, Array.ConvertAll(sets, k => new Key(k.Sets, Array.ConvertAll(elements, e => k.Of[of[e] - from])))) is { } own)
            {
                work(own, elements);
                size = Math.Clamp(Most * (long)few.Count / Math.Max(1, members), 1, 8 * size);
                continue;
            }
            // An argument that cannot be made so: the elements for which all are the same go on together.
            foreach (var element in Enumerable.Range(from, to - from))
            {
                var one = places[starts[element]..starts[element + 1]];
                work(Changed(One(block.Take(one)), [], [])!, one);
            }
        }
        return true;

        (FilterSets Sets, int[] Of)[]? Keys(Block few, out long members)
        {
            var sets = new (FilterSets Sets, int[] Of)[varying.Length];
            members = 0;
            for (var i = 0; i < sets.Length; i++)
            {
                if (varying[i].Sets(few) is not { } made)
                    return null;
                sets[i] = made;
                members = Math.Max(members, made.Sets.Starts[^1]);
            }
            return sets;
        }

        // The arguments are the same for all of its elements, whatever else is not.
        Block One(Block part)
        {
            Block? one = null;
            if (!part.Varies(given))
                return part;
            return part.Each(given, (all, _) => one = all) ? one! : part;
        }
    }

    /// <summary>The same elements under the changed filters.</summary>
    /// <param name="varying">Arguments that are others for some elements.</param>
    /// <param name="sets">What these filter.</param>
    /// <returns>Null where an argument needs the others to be there already.</returns>
    Block? Changed(Block block, FilterArgument[] varying, Key[] sets)
    {
        var (filters, keys) = transition == null ? (block.Filters, block.Keys) : transition.Apply(block);
        (filters, keys) = Selected(filters, keys);
        var parts = Parts(block.Frame, block.Filters, varying);
        if (sets.Length > 0 && parts.Later.Count > 0)
            return null;
        for (var i = 0; i < sets.Length; i++)
        {
            if (varying[i].Keeps)
                continue;
            var columns = new ColumnSet().AddAll(sets[i].Columns);
            parts.Remove(columns);
            parts.Free(sets[i].Columns);
        }
        keys = Transition.Without(keys, parts.Overridden);
        return block.With(block.Frame, parts.Apply(filters), sets.Length == 0 ? keys : [.. keys, .. sets], true);
    }
}

/// <summary>CALCULATE: a value under other filters.</summary>
sealed class CalculateNode : ScalarNode
{
    readonly ContextChange change;
    readonly ScalarNode body;

    public CalculateNode(ContextChange change, ScalarNode body) : base(body.Type)
    {
        (this.change, this.body, Format) = (change, body, body.Format);
        change.Depend(this, body);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters) => body.Evaluate(frame, change.Apply(frame, filters));

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || !change.Apply(block, (inner, elements) =>
        {
            if (elements == null)
            {
                body.Fill(inner, values);
                return;
            }
            var own = new ModelValue[elements.Length];
            body.Fill(inner, own);
            for (var i = 0; i < own.Length; i++)
                values[elements[i]] = own[i];
        }))
            base.Fill(block, values);
    }

    public override Origin? From(Origins all) => change.From(all, body);
}

/// <summary>CALCULATETABLE: a table under other filters.</summary>
sealed class CalculateTableNode : TableNode
{
    readonly ContextChange change;
    readonly TableNode body;

    // KEEPFILTERS further in lasts only where nothing is filtered anew (measured).
    public CalculateTableNode(ContextChange change, TableNode body) : base(body.Schema)
    {
        (this.change, this.body, Keeps) = (change, body, body.Keeps && change.IsNothing);
        change.Depend(this, body);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters) => body.Evaluate(frame, change.Apply(frame, filters));

    /// <summary>
    /// Rows read by other relationships count as they are (measured: for SUMMARIZE(CALCULATETABLE(Sales, USERELATIONSHIP(Sales[ShipDate], Dates[Date])),
    /// Dates[Year], …) ALL(Dates) leaves each year the sales shipped in it).
    /// </summary>
    public override ColumnSet? Chosen(Frame frame, FilterContext filters) => change.IsSwitching ? null : body.Chosen(frame, change.Apply(frame, filters));

    public override Origin? From(Origins all) => change.From(all, body);

    public override BlockTable All(Block block)
    {
        if (!block.Varies(this))
            return base.All(block);
        BlockTable? all = null;
        var parts = new List<(BlockTable, int[])>();
        if (!change.Apply(block, (inner, elements) =>
        {
            if (elements == null)
                all = body.All(inner);
            else
                parts.Add((body.All(inner), elements));
        }))
            return base.All(block);
        return all ?? BlockTable.Joined(Schema, parts, block);
    }
}

/// <summary>A measure: its formula under the filters there are and those the rows at hand become.</summary>
sealed class MeasureNode : ScalarNode
{
    readonly Body body;
    readonly Transition? transition;

    public readonly Program.Measure Measure;

    public MeasureNode(Program.Measure measure, Body body, Transition? transition) : base(body.Scalar.Type)
    {
        (Measure, this.body, this.transition) = (measure, body, transition);
        Format = measure.Format.Length > 0 ? measure.Format : body.Scalar.Format;
        DependOn(body.Root, sight =>
        {
            if (transition == null)
                return sight;
            Rows |= transition.Rows(sight.Unseen);
            return sight with { Unseen = sight.Unseen.And(transition.Replaced) };
        });
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters) => Value(frame.Run, body, transition == null ? filters : transition.Apply(frame, filters));

    /// <summary>The value of a measure under filters; asked again under the same, it is known.</summary>
    public static ModelValue Value(Run run, Body body, FilterContext filters)
    {
        Run.EnoughStack();
        if (filters.Known(body, out var value))
            return value;
        try
        {
            value = body.Scalar.Evaluate(new Frame(run, body.Rows, body.Variables), filters);
        }
        catch (DaxException e)
        {
            throw e.In(body.Name);
        }
        if (!body.Root.Changes)
            filters.Keep(body, value);
        return value;
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this))
        {
            base.Fill(block, values);
            return;
        }
        Run.EnoughStack();
        var (filters, keys) = transition == null ? (block.Filters, block.Keys) : transition.Apply(block);
        try
        {
            body.Scalar.Fill(block.With(new Frame(block.Frame.Run, body.Rows, body.Variables), filters, keys, false), values);
        }
        catch (DaxException e)
        {
            throw e.In(body.Name);
        }
    }

    public override Origin? From(Origins all) => all.Under(body, transition?.Frees(all) ?? ColumnSet.None);
}

/// <summary>The rows of a table a formula goes over.</summary>
static class RowBlock
{
    /// <summary>The rows for which a condition holds.</summary>
    public static int[] Meeting(ScalarNode condition, Frame frame, FilterContext filters, int place, TableValue table) =>
        Meeting(condition, Over(frame, filters, place, table), table.Parts.Length > 0, kept => Over(frame, filters, place, table.Take(kept)));

    /// <summary>The same for the rows of several elements at once.</summary>
    /// <param name="ofModel">Whether the rows are those of a table of the model.</param>
    /// <param name="take">Gives some of the rows as a block, where another way is wanted than taking them out of this one.</param>
    public static int[] Meeting(ScalarNode condition, Block all, bool ofModel, Func<int[], Block>? take = null)
    {
        int[]? kept = null;
        var rows = all;
        foreach (var part in ConditionsNode.InTurn(condition, ofModel, all.Frame, all.Filters))
        {
            if (rows.Count == 0)
                break;
            var holds = part.Values(rows);
            var (left, count) = (new int[rows.Count], 0);
            for (var row = 0; row < holds.Length; row++)
            {
                if (Conversion.Logical(holds[row], all.Frame.Run).Logical)
                    left[count++] = kept == null ? row : kept[row];
            }
            if (count == rows.Count)
                continue;
            kept = left[..count];
            rows = take == null ? all.Take(kept) : take(kept);
        }
        return kept ?? [.. Enumerable.Range(0, all.Count)];
    }

    /// <summary>Puts a table at its place in the frame and gives its rows as a block.</summary>
    public static Block Over(Frame frame, FilterContext filters, int place, TableValue table)
    {
        frame.Tables[place] = table;
        return Block.Of(frame, filters, place, table.Count);
    }
}
