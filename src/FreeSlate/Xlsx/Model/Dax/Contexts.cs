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
    /// <param name="Keeps">Whether what it filters joins the filters there are.</param>
    /// <param name="Behind">The places of the groups of a SUMMARIZE that were made for it.</param>
    public readonly record struct Row(int Place, Schema Schema, bool Keeps, int[] Behind)
    {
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

    /// <summary>The places of the rows, as bits.</summary>
    public ulong Rows
    {
        get
        {
            var bits = 0UL;
            foreach (var scope in scopes)
            {
                bits |= Node.Bit(scope.Place);
                foreach (var place in scope.Behind)
                    bits |= Node.Bit(place);
            }
            return bits;
        }
    }

    public FilterContext Apply(Frame frame, FilterContext filters)
    {
        // The outermost first: a row further in filters the same columns anew.
        foreach (var scope in scopes)
        {
            var covered = scope.Covered(frame);
            var made = Of(scope.Schema, frame.Tables[scope.Place], frame.Rows[scope.Place], covered);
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

    static List<ContextFilter> Of(Schema schema, TableValue table, int row, ColumnSet? covered)
    {
        var made = new List<ContextFilter>(1);
        var shadow = table.Shadow(schema);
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
            var (place, schema, _, _) = scope;
            var (table, covered) = (block.Frame.Tables[place], scope.Covered(block.Frame));
            var columns = scope.Keeps ? null : Freed(schema, covered) ?? new ColumnSet();
            if (!block.Has(place))
            {
                var common = Of(schema, table, block.Frame.Rows[place], covered);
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
            var shadow = table.Shadow(schema);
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
        {
            foreach (var column in filter.Columns)
            {
                if (column.IsDateKey)
                    Remove(new ColumnSet().Add(column.Table));
            }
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

    public override void AddTo(ContextParts parts, Frame frame, FilterContext filters) => Add(parts, Known(frame, filters, (f, c) =>
    {
        var rows = Table.Evaluate(f, c);
        // By what rows were chosen is only asked where rows are put into groups.
        return Of(Table.Schema, rows, f.Run.Store.Groups && Table.Schema.Parts.Length == 1 ? Table.Chosen(f, c) : null);
    }));

    /// <summary>Puts what the table filters to the others.</summary>
    public void Add(ContextParts parts, IReadOnlyList<ContextFilter> made) => (Keeps ? parts.Kept : parts.Added).AddRange(made);

    /// <summary>What a table filters: all rows of the tables of the model it is made of, and the columns that come from the model.</summary>
    /// <param name="chosen">The columns by which the rows of the model were chosen, where it is known (<see cref="TableNode.Chosen"/>).</param>
    public static IReadOnlyList<ContextFilter> Of(Schema schema, TableValue table, ColumnSet? chosen = null)
    {
        var (columns, codes) = (new List<ColumnStore>(), new List<int[]>());
        for (var i = 0; i < schema.Columns.Length; i++)
        {
            var info = schema.Columns[i];
            if (info.Source is not { } source || info.Part >= 0 && schema.Parts.Length == 1 || columns.Contains(source))
                continue;
            columns.Add(source);
            var (vector, own) = (table.Columns[i], new int[table.Count]);
            var same = ReferenceEquals(vector.Source, source);
            for (var row = 0; row < own.Length; row++)
                own[row] = same ? vector.Code(row) : source.Find(vector[row]);
            codes.Add(own);
        }
        if (schema.Parts.Length == 1)
        {
            var rows = RowSet.Of(table.Parts[0]);
            var whole = new RowsFilter(rows, table.Parts[0].Expansion) { Chosen = chosen };
            return columns.Count == 0 ? [whole] : [whole, TuplesFilter.Of([.. columns], [.. codes], table.Count)];
        }
        return columns.Count == 0 ? [] : [TuplesFilter.Of([.. columns], [.. codes], table.Count)];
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

    public override void AddTo(ContextParts parts, Frame frame, FilterContext filters)
    {
        if (table == null)
        {
            parts.Remove(columns.Length == 0 ? ColumnSet.All : new ColumnSet().AddAll(columns));
            return;
        }
        var all = new ColumnSet().Add(filters.Expand(table));
        foreach (var column in columns)
            all.Remove(column);
        parts.Remove(all);
    }
}

/// <summary>USERELATIONSHIP and CROSSFILTER.</summary>
sealed class SwitchArgument(Relation relation, Direction? direction) : FilterArgument
{
    public override void AddTo(ContextParts parts, Frame frame, FilterContext filters) => parts.Switches.Add((relation, direction));
}

/// <summary>What a CALCULATE changes of the filters: the rows at hand become filters, then its arguments set theirs.</summary>
sealed class ContextChange : Node
{
    readonly Transition? transition;
    readonly FilterArgument[] arguments;

    /// <summary>What the arguments depend on that are worked out under the filters outside.</summary>
    readonly GivenNode given;

    sealed class GivenNode : Node
    {
        public GivenNode(FilterArgument[] arguments)
        {
            foreach (var argument in arguments)
            {
                if (argument is not SelectedArgument)
                    Uses(argument);
            }
        }
    }

    public ContextChange(Transition? transition, FilterArgument[] arguments)
    {
        (this.transition, this.arguments, given) = (transition, arguments, new GivenNode(arguments));
        foreach (var argument in arguments)
            Uses(argument);
        if (transition != null)
            Rows |= transition.Rows;
        // Under other relationships the filters reach other tables.
        if (IsSwitching)
            Reads = Everything;
    }

    /// <summary>Whether it leaves the filters as they are.</summary>
    public bool IsNothing => transition == null && arguments.Length == 0;

    /// <summary>Whether it says something of relationships.</summary>
    public bool IsSwitching => Array.Exists(arguments, a => a is SwitchArgument);

    ContextParts Parts(Frame frame, FilterContext filters)
    {
        // The arguments are worked out under the filters outside, not under one another's.
        var parts = new ContextParts();
        foreach (var argument in arguments)
            argument.AddTo(parts, frame, filters);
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

    /// <summary>Does something under the changed filters: for all elements, or part by part for those for which the arguments are the same.</summary>
    /// <returns>False where the arguments are others for each element.</returns>
    public bool Apply(Block block, Action<Block, int[]?> work)
    {
        if (Apply(block) is { } whole)
        {
            work(whole, null);
            return true;
        }
        return block.Each(given, (part, elements) => work(Apply(part)!, elements));
    }

    /// <summary>The same for a block; null where the arguments are not the same for all elements.</summary>
    public Block? Apply(Block block)
    {
        if (block.Varies(given))
            return null;
        var (filters, keys) = transition == null ? (block.Filters, block.Keys) : transition.Apply(block);
        (filters, keys) = Selected(filters, keys);
        var parts = Parts(block.Frame, block.Filters);
        return block.With(block.Frame, parts.Apply(filters), Transition.Without(keys, parts.Overridden), true);
    }
}

/// <summary>CALCULATE: a value under other filters.</summary>
sealed class CalculateNode : ScalarNode
{
    readonly ContextChange change;
    readonly ScalarNode body;

    public CalculateNode(ContextChange change, ScalarNode body) : base(body.Type) => (this.change, this.body, Format) = (Uses(change), Uses(body), body.Format);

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
}

/// <summary>CALCULATETABLE: a table under other filters.</summary>
sealed class CalculateTableNode : TableNode
{
    readonly ContextChange change;
    readonly TableNode body;

    // KEEPFILTERS further in lasts only where nothing is filtered anew (measured).
    public CalculateTableNode(ContextChange change, TableNode body) : base(body.Schema) =>
        (this.change, this.body, Keeps) = (Uses(change), Uses(body), body.Keeps && change.IsNothing);

    public override TableValue Evaluate(Frame frame, FilterContext filters) => body.Evaluate(frame, change.Apply(frame, filters));

    /// <summary>
    /// Rows read by other relationships count as they are (measured: for SUMMARIZE(CALCULATETABLE(Sales, USERELATIONSHIP(Sales[ShipDate], Dates[Date])),
    /// Dates[Year], …) ALL(Dates) leaves each year the sales shipped in it).
    /// </summary>
    public override ColumnSet? Chosen(Frame frame, FilterContext filters) => change.IsSwitching ? null : body.Chosen(frame, change.Apply(frame, filters));

    public override BlockTable All(Block block) => block.Varies(this) && change.Apply(block) is { } inner ? body.All(inner) : base.All(block);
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
        (Reads, Follows, Selects, Changes) = (body.Root.Reads, body.Root.Follows, body.Root.Selects, body.Root.Changes);
        if (transition != null && UsesFilters)
            Rows = transition.Rows;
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
