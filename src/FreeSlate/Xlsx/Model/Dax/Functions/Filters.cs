namespace FreeSlate.Xlsx.Model.Dax;

// CALCULATE and what stands in it, the values of columns, rows further out.
static partial class DaxFunctions
{
    static void AddFilters(Dictionary<string, DaxFunction> all)
    {
        all.Special("CALCULATE", "a expression, [a filter], ...", (b, call) =>
        {
            var change = b.Change(call.Arguments.AsSpan(1));
            return new CalculateNode(change, b.Inside(() => b.Scalar(call.Arguments[0]!)));
        });
        all.Table("CALCULATETABLE", "a table, [a filter], ...", (b, call) =>
        {
            var change = b.Change(call.Arguments.AsSpan(1));
            return new CalculateTableNode(change, b.Inside(() => b.Table(call.Arguments[0]!)));
        });
        all.Table("RELATEDTABLE", "a table", (b, call) => new CalculateTableNode(b.Change([]), b.Inside(() => b.Table(call.Arguments[0]!))));
        all.Table("FILTER", "a table, b condition", (b, call) =>
        {
            var table = b.Each(call.Arguments[0]!);
            var place = 0;
            var condition = b.Reading(() => b.Over(table, out place, () => b.Condition(call.Arguments[1]!)), out var asked);
            return new FilterNode(table, place, condition, asked);
        });
        all.Table("VALUES", "a column", (b, call) => call.Arguments[0] is NameSyntax { Column: null } name && b.Table(name) is ModelTableNode table
            ? new ModelTableNode(table.Table, true) : new ValuesNode(b.Column(call.Arguments[0], "VALUES"), Reach.Seen));
        all.Table("DISTINCT", "a column", (b, call) => call.Arguments[0] is NameSyntax { Column: not null }
            ? new ValuesNode(b.Column(call.Arguments[0], "DISTINCT"), Reach.SeenWithoutBlank) : new DistinctNode(b.Table(call.Arguments[0]!)));
        all.Table("ALL", "[a column], ...", (b, call) => All(b, call, "ALL", true));
        all.Table("ALLNOBLANKROW", "a column, ...", (b, call) => All(b, call, "ALLNOBLANKROW", false));
        all.Table("ALLEXCEPT", "a table, a column, ...", (b, call) =>
        {
            var (table, except) = Except(b, call);
            var left = table.Columns.Where(c => !except.Contains(c)).ToArray();
            if (left.Length == 0)
                throw new DaxException(DaxError.Meaning, "ALLEXCEPT leaves no column of the table.");
            return new AllNode(new Schema([.. left.Select(c => ColumnInfo.Of(c))]), left, null, true);
        });
        all.Table("REMOVEFILTERS", "[a column], ...", (_, _) => throw new DaxException(DaxError.Meaning, "REMOVEFILTERS stands only among the filters of CALCULATE."), true);
        all.Table("KEEPFILTERS", "a filter", (_, _) => throw new DaxException(DaxError.Meaning, "KEEPFILTERS stands only among the filters of CALCULATE and around the table a function goes over."));
        all.Table("USERELATIONSHIP", "a column, a other", (_, _) => throw new DaxException(DaxError.Meaning, "USERELATIONSHIP stands only among the filters of CALCULATE."));
        all.Table("CROSSFILTER", "a column, a other, a direction", (_, _) => throw new DaxException(DaxError.Meaning, "CROSSFILTER stands only among the filters of CALCULATE."));
        all.Table("ALLSELECTED", "[a column], ...", (b, call) => AllSelected(b, call));
        all.Table("ALLCROSSFILTERED", "a table", (_, _) => throw new DaxException(DaxError.Meaning, "ALLCROSSFILTERED stands only among the filters of CALCULATE."), true);
        all.Table("FILTERS", "a column", (b, call) => new FiltersNode(b.Column(call.Arguments[0], "FILTERS")));
        all.Special("SELECTEDVALUE", "a column, [a alternate]", (b, call) => new SelectedValueNode(b.Column(call.Arguments[0], "SELECTEDVALUE"), call.Arguments.Length > 1 ? b.Scalar(call.Arguments[1]!) : null), true);
        all.Special("RELATED", "a column", (b, call) => b.Related(b.Column(call.Arguments[0], "RELATED"), call));
        all.Special("EARLIER", "a column, [i number]", (b, call) => b.Earlier(call.Arguments[0]!, call.Arguments.Length > 1 ? call.Arguments[1] : null, call));
        all.Special("EARLIEST", "a column", (b, call) => b.Earlier(call.Arguments[0]!, null, call, true));
        all.Special("LOOKUPVALUE", "a result, a search, a value, ...2", (b, call) => LookUp(b, call));
        all.Table("TREATAS", "a table, a column, ...", (b, call) =>
        {
            var table = b.Table(call.Arguments[0]!);
            var columns = call.Arguments.Skip(1).Select(c => b.Column(c, "TREATAS")).ToArray();
            if (table.Schema.Columns.Length != columns.Length)
                throw new DaxException(DaxError.Meaning, $"The table has {table.Schema.Columns.Length} columns, not {columns.Length}.");
            return new TreatAsNode(table, columns);
        }, true);
    }

    static TableNode All(Binder b, CallSyntax call, string name, bool blank)
    {
        if (call.Arguments.Length == 0)
            throw new DaxException(DaxError.Meaning, "ALL without a table or column stands only among the filters of CALCULATE.");
        if (call.Arguments is [NameSyntax { Column: null } only])
        {
            return b.Table(only) is ModelTableNode table ? new AllNode(table.Schema, [], table.Table, blank)
                : throw Binder.Wrong($"{name} needs a table of the model or columns of one.", only);
        }
        var columns = Columns(b, call.Arguments, name);
        return columns.Length == 1 ? new ValuesNode(columns[0], blank ? Reach.All : Reach.AllWithoutBlank)
            : new AllNode(new Schema([.. columns.Select(c => ColumnInfo.Of(c))]), columns, null, blank);
    }

    /// <summary>Columns of one table.</summary>
    static ColumnStore[] Columns(Binder b, ReadOnlySpan<Syntax?> arguments, string name)
    {
        var columns = new ColumnStore[arguments.Length];
        for (var i = 0; i < columns.Length; i++)
        {
            columns[i] = b.Column(arguments[i], name);
            if (!ReferenceEquals(columns[i].Table, columns[0].Table))
                throw Binder.Wrong($"The columns of {name} are of one table.", arguments[i]!);
        }
        return columns;
    }

    /// <summary>The table of ALLEXCEPT and the columns it leaves as they are; of a table that is named, all it has and all its rows belong to.</summary>
    static (TableStore Table, ColumnStore[] Except) Except(Binder b, CallSyntax call)
    {
        if (b.Table(call.Arguments[0]!) is not ModelTableNode table)
            throw Binder.Wrong("ALLEXCEPT needs a table of the model.", call.Arguments[0]!);
        var except = new List<ColumnStore>();
        foreach (var argument in call.Arguments.AsSpan(1))
        {
            if (argument is NameSyntax { Column: null } && b.Table(argument) is ModelTableNode whole)
                except.AddRange(b.Store.Expand(whole.Table).Tables.SelectMany(t => t.Columns));
            else
                except.Add(b.Column(argument, "ALLEXCEPT"));
        }
        return (table.Table, [.. except]);
    }

    static AllSelectedNode AllSelected(Binder b, CallSyntax call)
    {
        if (call.Arguments.Length == 0)
            throw new DaxException(DaxError.Meaning, "ALLSELECTED without a table or column stands only among the filters of CALCULATE.");
        if (call.Arguments is [NameSyntax { Column: null } only])
            return b.AllSelected(b.Table(only) is ModelTableNode table ? table : throw Binder.Wrong("ALLSELECTED needs a table of the model or columns of one.", only));
        // The engine in Excel takes one column.
        b.Program.Newer |= call.Arguments.Length > 1;
        return b.AllSelected(Columns(b, call.Arguments, "ALLSELECTED"));
    }

    /// <summary>What an argument of CALCULATE makes of the filters.</summary>
    public static FilterArgument? Filter(Binder b, CallSyntax call, bool keeps)
    {
        switch (call.Name.ToUpperInvariant())
        {
            case ("ALL" or "ALLNOBLANKROW" or "ALLEXCEPT" or "ALLSELECTED" or "REMOVEFILTERS") and var name when keeps:
                // It is looked at all the same, for what is wrong in it.
                if (name == "REMOVEFILTERS")
                    Filter(b, call, false);
                else if (call.Arguments.Length > 0)
                    b.Table(call);
                else
                    b.Program.Newer |= name == "ALL";
                return new NoArgument();
            case "ALL" or "REMOVEFILTERS":
                if (call.Arguments.Length == 0)
                {
                    b.Program.Newer = true;
                    return new RemovingArgument(null, []);
                }
                if (call.Arguments is [NameSyntax { Column: null } only])
                    return b.Table(only) is ModelTableNode table ? new RemovingArgument(table.Table, []) : throw Binder.Wrong($"{call.Name} needs a table of the model or columns of one.", only);
                return new RemovingArgument(null, Columns(b, call.Arguments, call.Name.ToUpperInvariant()));
            case "ALLEXCEPT":
                {
                    var (table, except) = Except(b, call);
                    return new RemovingArgument(table, except);
                }
            case "ALLSELECTED":
                if (call.Arguments.Length > 0)
                    return new SelectedArgument(AllSelected(b, call));
                b.Selects(ColumnSet.All);
                return new SelectedArgument(null);
            case "ALLCROSSFILTERED":
                return b.Table(call.Arguments[0]!) is ModelTableNode crossed ? new CrossedArgument(crossed.Table) : throw Binder.Wrong("ALLCROSSFILTERED needs a table of the model.", call.Arguments[0]!);
            case "USERELATIONSHIP":
                return new SwitchArgument(Related(b, call), null);
            case "CROSSFILTER":
                {
                    var relation = Related(b, call);
                    var direction = b.Word(call.Arguments[2]) switch
                    {
                        "NONE" => Direction.None,
                        "ONEWAY" => Direction.OneWay,
                        "BOTH" => Direction.Both,
                        // Of a relationship both ways one alone; from many to one is none this engine knows between many and one.
                        "ONEWAY_LEFTFILTERSRIGHT" or "ONEWAY_RIGHTFILTERSLEFT" => Direction.OneWay,
                        _ => call.Arguments[2] is ConstantSyntax { Value: { IsBlank: false, Type: ModelType.WholeNumber, Whole: >= 0 and <= 2 } number }
                            ? (Direction)number.Whole : throw Binder.Wrong("The direction is None, OneWay or Both.", call.Arguments[2]!),
                    };
                    return new SwitchArgument(relation, direction);
                }
            default:
                return null;
        }
    }

    /// <summary>The relationship between two columns, named in either order.</summary>
    static Relation Related(Binder b, CallSyntax call)
    {
        var (one, other) = (b.Column(call.Arguments[0], call.Name), b.Column(call.Arguments[1], call.Name));
        return Array.Find(b.Store.Relations, r => r.From == one && r.To == other || r.From == other && r.To == one)
            ?? throw new DaxException(DaxError.Meaning, $"There is no relationship between {one} and {other}.", call.Start, call.Length);
    }

    static LookUpNode LookUp(Binder b, CallSyntax call)
    {
        var result = b.Column(call.Arguments[0], "LOOKUPVALUE");
        var pairs = new List<(ColumnStore, ScalarNode)>();
        var at = 1;
        for (; at + 1 < call.Arguments.Length; at += 2)
        {
            var column = b.Column(call.Arguments[at], "LOOKUPVALUE");
            var value = b.Scalar(call.Arguments[at + 1]!);
            if (!Comparison.Fits(column.Type, value.Type))
                throw Binder.Wrong($"A {value.Type.Called()} is not among the values of {column}.", call.Arguments[at + 1]!);
            pairs.Add((column, value));
        }
        // A value left over is what comes where nothing is found.
        ScalarNode? otherwise = null;
        if (at < call.Arguments.Length)
        {
            b.Program.Newer = true;
            otherwise = b.Scalar(call.Arguments[at]!);
        }
        return new LookUpNode(result, [.. pairs], otherwise);
    }
}

sealed partial class Binder
{
    /// <summary>ALLSELECTED of a table.</summary>
    public AllSelectedNode AllSelected(ModelTableNode table)
    {
        Selects(AllSelectedNode.Above(table.Table));
        return new AllSelectedNode(table.Schema, table.Table, [], Transition());
    }

    /// <summary>ALLSELECTED of columns of a table.</summary>
    public AllSelectedNode AllSelected(ColumnStore[] columns)
    {
        Selects(new ColumnSet().AddAll(columns));
        return new AllSelectedNode(new Schema([.. columns.Select(c => ColumnInfo.Of(c))]), null, columns, Transition());
    }

    /// <summary>What a CALCULATE changes: the rows at hand become filters, and then its arguments.</summary>
    public ContextChange Change(ReadOnlySpan<Syntax?> filters)
    {
        if (InCondition)
            throw new DaxException(DaxError.Meaning, "CALCULATE cannot stand in a condition among the filters of another; FILTER takes one.");
        var arguments = new FilterArgument[filters.Length];
        for (var i = 0; i < arguments.Length; i++)
            arguments[i] = Filter(filters[i]!);
        return new ContextChange(Transition(), arguments);
    }

    /// <summary>Whether a condition among the filters of a CALCULATE is being made ready.</summary>
    bool InCondition => scopes.Exists(s => s.Open != null);

    /// <summary>An argument of CALCULATE that says what is filtered.</summary>
    public FilterArgument Filter(Syntax syntax, bool keeps = false)
    {
        if (syntax is CallSyntax call && DaxFunctions.Find(call.Name) is { } function)
        {
            if (function.IsNewer)
                Program.Newer = true;
            function.Check(call);
            if (function.Name == "KEEPFILTERS")
            {
                var inner = Filter(call.Arguments[0]!, true);
                inner.Keeps = true;
                return inner;
            }
            if (Placed(call, () => DaxFunctions.Filter(this, call, keeps)) is { } special)
                return special;
        }
        return GivesTable(syntax) ? new TableArgument(Table(syntax)) : Condition(syntax, out _);
    }

    /// <summary>Whether a part gives a table, as far as its form tells.</summary>
    bool GivesTable(Syntax syntax) => syntax switch
    {
        RowsSyntax => true,
        NameSyntax { Column: null } name => Variable(name.Table!) is not ScalarNode,
        CallSyntax call => DaxFunctions.Find(call.Name) is { GivesTable: true },
        LetSyntax let => let.Body is NameSyntax { Column: null } name && Array.FindLast(let.Variables, v => DataModel.Same(v.Name, name.Table!)) is { } own
            ? GivesTable(own.Value) : GivesTable(let.Body),
        _ => false,
    };

    /// <summary>A condition as a filter: the values of the columns it names for which it holds.</summary>
    ConditionArgument Condition(Syntax syntax, out ColumnStore[] columns)
    {
        var scope = Enter(new Schema([]));
        scope.Open = [];
        try
        {
            var condition = Condition(syntax);
            columns = [.. scope.Open.Select(c => c.Source!)];
            if (columns.Length == 0)
                throw Wrong("A condition among the filters needs a column that it filters.", syntax);
            // An aggregation in it, Sales[Qty] > MAX(Budget[Planned]), came with newer engines.
            Program.Newer |= condition.Reads != 0;
            if (columns.Length > 1)
            {
                // The engine in Excel takes one column; newer ones several of one table.
                Program.Newer = true;
                foreach (var column in columns)
                {
                    if (!ReferenceEquals(column.Table, columns[0].Table))
                        throw Wrong($"A condition among the filters names columns of one table, not {columns[0]} and {column}; FILTER takes any.", syntax);
                }
            }
            return new ConditionArgument(columns, scope.Place, condition) { Start = syntax.Start, End = syntax.End };
        }
        finally
        {
            scopes.RemoveAt(scopes.Count - 1);
        }
    }

    /// <summary>RELATED: a column of a table that a row at hand belongs to.</summary>
    public RelatedNode Related(ColumnStore column, CallSyntax call)
    {
        for (var i = scopes.Count - 1; i >= 0; i--)
        {
            if (scopes[i].Hidden)
                continue;
            var parts = scopes[i].Schema.Parts;
            for (var part = 0; part < parts.Length; part++)
            {
                if (IsAbove(parts[part], column.Table))
                {
                    read?.Add(column);
                    direct |= Node.Bit(scopes[i].Place);
                    return new RelatedNode(scopes[i].Place, part, column);
                }
            }
        }
        throw Wrong(scopes.Count == 0 ? "RELATED needs a row: it stands in a calculated column or in what a function does for each row of a table."
            : $"No table at hand has rows that belong to one of {DaxLexer.Table(column.Table.Name)}.", call);
    }

    static bool IsAbove(TableStore table, TableStore other)
    {
        var seen = new HashSet<TableStore> { table };
        var open = new Queue<TableStore>(seen);
        while (open.TryDequeue(out var at))
        {
            foreach (var relation in at.Ups)
            {
                if (ReferenceEquals(relation.To.Table, other))
                    return true;
                if (seen.Add(relation.To.Table))
                    open.Enqueue(relation.To.Table);
            }
        }
        return false;
    }

    /// <summary>EARLIER and EARLIEST: the column in a row further out.</summary>
    public ScalarNode Earlier(Syntax syntax, Syntax? number, CallSyntax call, bool first = false)
    {
        if (syntax is not NameSyntax { Column: not null } name)
            throw Wrong($"{call.Name} needs a column.", syntax);
        var steps = 1L;
        if (number != null)
            steps = number is ConstantSyntax { Value: { IsBlank: false, Type: ModelType.WholeNumber, Whole: > 0 } value } ? value.Whole : throw Wrong("How far out is a whole number from 1 on.", number);
        ColumnNode? found = null;
        foreach (var scope in Scopes)
        {
            if (scope.Hidden)
                continue;
            var at = scope.Find(name.Table, name.Column);
            if (at < 0)
                continue;
            if (steps == 0 || first)
            {
                found = new ColumnNode(scope.Place, at, scope.Open?[at] ?? scope.Schema.Columns[at]);
                Means(name, Itself(found.Info), Reads(found));
            }
            if (steps-- == 0 && !first)
                break;
        }
        return found ?? throw Wrong($"There is no row of {name} so far out.", call);
    }
}

/// <summary>FILTERS: the values of a column that are filtered directly, or all where none are.</summary>
sealed class FiltersNode : TableNode
{
    readonly ColumnStore column;

    public FiltersNode(ColumnStore column) : base(new Schema([ColumnInfo.Of(column)])) => (this.column, Reads) = (column, Bit(column.Table.Index));

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var codes = Codes(column, filters);
        return new TableValue(codes.Length, [new CodeVector(column, codes)], []);
    }

    /// <summary>The codes the filters on a column itself let through.</summary>
    public static int[] Codes(ColumnStore column, FilterContext filters)
    {
        var own = new List<ContextFilter>();
        foreach (var filter in filters.Filters)
        {
            if (filter.Columns.Contains(column))
                own.Add(filter);
        }
        var others = new ColumnSet().AddAll(column.Table.Columns);
        others.Remove(column);
        var alone = own.Count == 0 ? null : new FilterContext(filters.Store, [.. own.Select(f => f.Without(others)).OfType<ContextFilter>()], filters.Switches);
        return ValuesNode.Codes(column, alone?.Visible(column.Table) ?? RowSet.Everything(column.Table), true);
    }
}

/// <summary>SELECTEDVALUE: the only value of a column that is left, or another.</summary>
sealed class SelectedValueNode : ScalarNode
{
    readonly ColumnStore column;
    readonly ScalarNode? otherwise;

    public SelectedValueNode(ColumnStore column, ScalarNode? otherwise) : base(otherwise == null ? column.Type : DaxTypes.Common(column.Type, otherwise.Type)) =>
        (this.column, this.otherwise, Format, Reads) = (column, Uses(otherwise), column.Format, Bit(column.Table.Index));

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var codes = ValuesNode.Codes(column, filters.Visible(column.Table), true);
        return Conversion.To(codes.Length == 1 ? column.Values[codes[0]] : otherwise?.Evaluate(frame, filters) ?? default, Type == DaxType.Variant ? DaxType.Variant : Type, frame.Run);
    }

    public override Origin? From(Origins all) => all.Made([all.At(column.Table), otherwise == null ? new Origin([], default(ModelValue)) : all.Of(otherwise)], v => Conversion.To(v[1], Type, all.Run));
}

/// <summary>TREATAS: a table whose columns stand for others of the model, without the rows whose values these do not have.</summary>
sealed class TreatAsNode : TableNode
{
    readonly TableNode table;
    readonly ColumnStore[] columns;

    public TreatAsNode(TableNode table, ColumnStore[] columns) : base(new Schema([.. columns.Select(c => ColumnInfo.Of(c))])) => (this.table, this.columns) = (Uses(table), columns);

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        var codes = Array.ConvertAll(columns, _ => new List<int>(rows.Count));
        for (var row = 0; row < rows.Count; row++)
        {
            var found = new int[columns.Length];
            for (var i = 0; i < found.Length; i++)
                found[i] = rows.Columns[i][row] is var value && value.IsBlank ? 0 : columns[i].Find(Conversion.To(value, columns[i].Type, frame.Run));
            if (Array.Exists(found, f => f < 0))
                continue;
            for (var i = 0; i < found.Length; i++)
                codes[i].Add(found[i]);
        }
        return new TableValue(codes[0].Count, [.. columns.Select((c, i) => new CodeVector(c, [.. codes[i]]))], []);
    }

    public override Origin? From(Origins all) => all.Of(table) is { } rows ? rows with { IsWithin = false } : null;
}

/// <summary>LOOKUPVALUE: the value of a column in the rows of its table where other columns have given values, whatever is filtered.</summary>
sealed class LookUpNode : ScalarNode
{
    readonly ColumnStore result;
    readonly (ColumnStore Column, ScalarNode Value)[] pairs;
    readonly ScalarNode? otherwise;

    public LookUpNode(ColumnStore result, (ColumnStore Column, ScalarNode Value)[] pairs, ScalarNode? otherwise) :
        base(otherwise == null ? result.Type : DaxTypes.Common(result.Type, otherwise.Type))
    {
        (this.result, this.pairs, this.otherwise, Format) = (result, pairs, Uses(otherwise), result.Format);
        foreach (var (_, value) in pairs)
            Uses(value);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var table = result.Table;
        var expansion = filters.Expand(table);
        var sought = new (CodeReader Reader, int Code)[pairs.Length];
        ReadOnlySpan<int> rows = default;
        var narrowed = false;
        for (var i = 0; i < sought.Length; i++)
        {
            var (column, value) = pairs[i];
            var asked = value.Evaluate(frame, filters);
            // A blank finds blanks only, and a number the same of another type.
            var code = asked.IsBlank ? 0 : column.Find(Conversion.To(asked, column.Type, frame.Run));
            if (code < 0)
                return otherwise?.Evaluate(frame, filters) ?? default;
            if (!expansion.Reaches(column.Table))
                throw Placed(new DaxException(DaxError.Meaning, $"The column {column} belongs to no table that rows of {table} belong to."));
            sought[i] = (new CodeReader(expansion, column), code);
            if (!narrowed && ReferenceEquals(column.Table, table))
            {
                rows = column.RowsOf(code);
                narrowed = true;
            }
        }
        var found = -1;
        for (var at = 0; at < (narrowed ? rows.Length : table.Rows); at++)
        {
            var row = narrowed ? rows[at] : at;
            var fits = true;
            for (var i = 0; i < sought.Length && fits; i++)
                fits = sought[i].Reader[row] == sought[i].Code;
            if (!fits)
                continue;
            var code = result.Codes[row];
            if (found >= 0 && found != code)
                throw Placed(new DaxException(DaxError.Value, $"Rows with different values of {result} have the values that are looked up."));
            found = code;
        }
        return found < 0 ? otherwise?.Evaluate(frame, filters) ?? default : result.Values[found];
    }
}

/// <summary>
/// ALLSELECTED: the values or rows that are left by what was filtered outside, without the filters of the rows and columns of the query. A row at hand
/// counts among them also where no CALCULATE has made a filter of it (measured: ADDCOLUMNS(FILTER(VALUES(Products[Color]), Products[Color] &lt;&gt;
/// "Red"), "n", COUNTROWS(ALLSELECTED(Products[Color]))) counts all but red).
/// </summary>
sealed class AllSelectedNode : TableNode
{
    readonly TableStore? table;
    readonly ColumnStore[] columns;
    readonly Transition? transition;

    /// <summary>What it gives, under the filters it goes back to.</summary>
    readonly TableNode seen;

    public AllSelectedNode(Schema schema, TableStore? table, ColumnStore[] columns, Transition? transition) : base(schema)
    {
        (this.table, this.columns, this.transition, Selects) = (table, columns, transition, true);
        seen = table != null ? new ModelTableNode(table, true) : columns.Length == 1 ? new ValuesNode(columns[0], Reach.Seen) : new SeenColumnsNode(schema, columns);
        if (transition != null)
            Rows = transition.Rows(ColumnSet.None);
        See(new Sight(Everything, transition?.Replaced ?? ColumnSet.None, table != null ? Above(table) : new ColumnSet().AddAll(columns)));
    }

    /// <summary>The columns of a table and of all its rows can belong to, by whatever relationships.</summary>
    public static ColumnSet Above(TableStore table)
    {
        var (columns, tables) = (new ColumnSet(), new List<TableStore> { table });
        for (var i = 0; i < tables.Count; i++)
        {
            columns.Add(tables[i]);
            foreach (var relation in tables[i].Ups)
            {
                if (!tables.Contains(relation.To.Table))
                    tables.Add(relation.To.Table);
            }
        }
        return columns;
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters) => seen.Evaluate(frame, Outside(frame, filters));

    /// <summary>What tells the cells of a query from one another is not left where it goes back: mostly one table is that of all.</summary>
    public override BlockTable All(Block block)
    {
        var speaks = Columns(block.Filters);
        var (filters, keys) = transition == null ? (block.Filters, block.Keys) : transition.Apply(block);
        (filters, keys) = Shadow.Back(filters, keys, speaks);
        return seen.All(block.With(block.Frame, Only(filters, speaks), [.. keys.Select(k => k.Only(speaks)).OfType<Key>()], false));
    }

    /// <summary>
    /// The filters that count: only what is said of the columns named here, also of the filters of all rows (measured: with one color chosen
    /// ALLSELECTED(Products[ProductKey]) has the keys of all products).
    /// </summary>
    FilterContext Outside(Frame frame, FilterContext filters)
    {
        var speaks = Columns(filters);
        if (transition != null)
            filters = transition.Apply(frame, filters);
        return Only(Shadow.Back(filters, [], speaks).Filters, speaks);
    }

    static FilterContext Only(FilterContext filters, ColumnSet speaks) => new(filters.Store, [.. filters.Filters.Select(f => f.Only(speaks)).OfType<ContextFilter>()], filters.Switches);

    public override ColumnSet Chosen(Frame frame, FilterContext filters) => new ColumnSet().AddAll(Outside(frame, filters).Filters.SelectMany(f => f.Reasons));

    /// <summary>The columns it speaks of.</summary>
    public ColumnSet Columns(FilterContext filters) => table != null ? new ColumnSet().Add(filters.Expand(table)) : new ColumnSet().AddAll(columns);
}

/// <summary>The rows of values some columns of a table have together in the rows left to see.</summary>
sealed class SeenColumnsNode : TableNode
{
    readonly ColumnStore[] columns;

    public SeenColumnsNode(Schema schema, ColumnStore[] columns) : base(schema) => (this.columns, Reads) = (columns, Bit(columns[0].Table.Index));

    public override TableValue Evaluate(Frame frame, FilterContext filters) => AllNode.Distinct(columns, filters.Visible(columns[0].Table), true);

    public override Origin? From(Origins all) => all.At(columns[0].Table);
}

/// <summary>ALLSELECTED among the filters of CALCULATE, which looks at what the rows at hand have become (see <see cref="ContextChange"/>).</summary>
sealed class SelectedArgument : FilterArgument
{
    readonly AllSelectedNode? columns;

    public SelectedArgument(AllSelectedNode? columns) => (this.columns, Selects) = (columns, true);

    /// <summary>The columns it speaks of: without any named all.</summary>
    public ColumnSet Speaks(FilterContext filters) => columns?.Columns(filters) ?? ColumnSet.All;

    public override ColumnSet Frees(Origins all) => Speaks(all.Filters);

    public override void AddTo(ContextParts parts, Frame frame, FilterContext filters)
    {
    }
}

/// <summary>ALLCROSSFILTERED: every filter that reaches a table goes, also those on other tables.</summary>
sealed class CrossedArgument : FilterArgument
{
    readonly TableStore table;

    public CrossedArgument(TableStore table) => (this.table, Follows) = (table, true);

    public override ColumnSet Frees(Origins all) => ColumnSet.All;

    public override void AddTo(ContextParts parts, Frame frame, FilterContext filters)
    {
        var all = new ColumnSet().Add(filters.Expand(table));
        if (filters.Switches != null)
        {
            foreach (var relation in filters.Switches.Both)
            {
                if (ReferenceEquals(relation.To.Table, table))
                    all.Add(filters.Expand(relation.From.Table));
            }
        }
        parts.Remove(all);
    }
}
