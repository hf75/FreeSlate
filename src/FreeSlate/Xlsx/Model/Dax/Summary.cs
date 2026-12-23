namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>A column rows are grouped by: one of the table itself, or one of a table its rows belong to.</summary>
/// <param name="Column">Its place in the table; below zero for a column of another table.</param>
/// <param name="Part">Which of the table's parts belongs to the other table.</param>
/// <param name="Rolled">For a column of a ROLLUP the number of the step in which it goes; 0 for others.</param>
sealed record GroupColumn(ColumnInfo Info, int Column, ColumnStore? Source, int Part, int Rolled = 0);

/// <summary>What stands for a column in rows that sum up over it: a blank, which filters nothing.</summary>
sealed class RolledVector : Vector
{
    public static readonly RolledVector Instance = new();
    public override ModelValue this[int row] => default;
    public override Vector Take(int[] places) => this;
    public override int[] Codes(int count, Collation collation) => new int[count];
}

/// <summary>SUMMARIZE, GROUPBY, SUMMARIZECOLUMNS and ADDMISSINGITEMS: how their calls are read.</summary>
static class Summary
{
    /// <summary>A column a function names of a table: one of its own, or of a table its rows belong to.</summary>
    public static (int Column, ColumnStore? Source, int Part, DaxType Type) Find(Binder b, Schema schema, Syntax syntax, string function)
    {
        if (syntax is not NameSyntax { Column: not null } name)
            throw Binder.Wrong($"{function} needs the name of a column here.", syntax);
        var at = new RowScope(schema, -1).Find(name.Table, name.Column);
        if (at >= 0)
            return (at, schema.Columns[at].Source, -1, schema.Columns[at].Type);
        if (b.Find(name) is not { } column)
            throw new DaxException(DaxError.Name, $"The table has no column {name}.", name.Start, name.Length);
        var own = schema.Find(column);
        if (own >= 0)
            return (own, column, -1, column.Type);
        for (var part = 0; part < schema.Parts.Length; part++)
        {
            if (b.Reaches(schema.Parts[part], column.Table))
                return (-1, column, part, column.Type);
        }
        throw Binder.Wrong($"The column {column} is neither in the table nor in one that its rows belong to.", syntax);
    }

    /// <summary>The values of such a column for the rows of the table.</summary>
    public static Vector Vector(TableValue rows, int column, ColumnStore? source, int part, FilterContext filters)
    {
        if (column >= 0)
            return rows.Columns[column];
        var (own, codes) = (rows.Parts[part], new int[rows.Count]);
        var expansion = filters.Expand(own.Table);
        if (expansion.Reaches(source!.Table))
        {
            var reader = new CodeReader(expansion, source);
            for (var row = 0; row < codes.Length; row++)
                codes[row] = reader[own[row]];
        }
        return new CodeVector(source, codes);
    }

    /// <summary>Names and formulas from an argument on.</summary>
    static (string[] Names, Syntax[] Formulas) Rest(CallSyntax call, int from)
    {
        var names = new string[(call.Arguments.Length - from) / 2];
        var formulas = new Syntax[names.Length];
        for (var i = 0; i < names.Length; i++)
            (names[i], formulas[i]) = (DaxFunctions.NewName(call.Arguments[from + 2 * i]!), call.Arguments[from + 2 * i + 1]!);
        if (names.Length * 2 != call.Arguments.Length - from)
            throw Binder.Wrong("Each name needs a formula behind it.", call.Arguments[^1]!);
        return (names, formulas);
    }

    /// <summary>The functions GROUPBY takes.</summary>
    static readonly HashSet<string> Aggregations = new(StringComparer.OrdinalIgnoreCase)
        { "AVERAGEX", "COUNTAX", "COUNTX", "GEOMEANX", "MAXX", "MINX", "PRODUCTX", "STDEVX.S", "STDEVX.P", "SUMX", "VARX.S", "VARX.P" };

    static bool IsText(Syntax? syntax) => syntax is ConstantSyntax { Value: { IsBlank: false, Type: ModelType.Text } };

    public static TableNode Summarize(Binder b, CallSyntax call)
    {
        var table = b.Table(call.Arguments[0]!);
        var groups = new List<GroupColumn>();
        var steps = 0;
        var at = 1;
        for (; at < call.Arguments.Length && !IsText(call.Arguments[at]); at++)
        {
            if (call.Arguments[at] is CallSyntax { Name: var name } rollup && name.Equals("ROLLUP", StringComparison.OrdinalIgnoreCase))
            {
                foreach (var argument in rollup.Arguments)
                {
                    steps++;
                    if (argument is CallSyntax { Name: var inner } group && inner.Equals("ROLLUPGROUP", StringComparison.OrdinalIgnoreCase))
                    {
                        foreach (var column in group.Arguments)
                            groups.Add(Column(column!, steps));
                    }
                    else
                        groups.Add(Column(argument!, steps));
                }
                continue;
            }
            groups.Add(Column(call.Arguments[at]!, 0));
        }
        var (names, formulas) = Rest(call, at);
        var scope = new Schema([.. groups.Select(g => g.Info)]);
        var before = b.Subtotals;
        ScalarNode[] values;
        int place;
        try
        {
            values = b.Over(scope, out place, () =>
            {
                var inner = b.Innermost;
                b.Subtotals = steps == 0 ? null : column =>
                {
                    var rolled = groups.FindIndex(g => ReferenceEquals(g.Source, column));
                    // The table of the rows at hand has a column for each step of the ROLLUP behind its own.
                    return rolled < 0 || groups[rolled].Rolled == 0 ? null
                        : new ColumnNode(inner, groups.Count + groups[rolled].Rolled - 1, new ColumnInfo(null, "", DaxType.Logical));
                };
                return b.Inside(b.Innermost, () => Array.ConvertAll(formulas, b.Scalar));
            });
        }
        finally
        {
            b.Subtotals = before;
        }
        var schema = b.Distinct(new Schema([.. scope.Columns, .. names.Select((n, i) => DaxFunctions.Named(n, values[i].Type, values[i].Format))]), call, groups.Count);
        b.Program.Store.Groups = true;
        return new SummarizeNode(schema, table, [.. groups], steps, place, values);

        GroupColumn Column(Syntax syntax, int rolled)
        {
            var (column, source, part, type) = Find(b, table.Schema, syntax, "SUMMARIZE");
            var info = column >= 0 ? table.Schema.Columns[column] with { Part = -1 } : ColumnInfo.Of(source!);
            return new GroupColumn(info, column, source, part, rolled);
        }
    }

    public static TableNode GroupBy(Binder b, CallSyntax call)
    {
        var table = b.Table(call.Arguments[0]!);
        var groups = new List<GroupColumn>();
        var at = 1;
        for (; at < call.Arguments.Length && !IsText(call.Arguments[at]); at++)
        {
            var (column, source, part, _) = Find(b, table.Schema, call.Arguments[at]!, "GROUPBY");
            groups.Add(new GroupColumn(column >= 0 ? table.Schema.Columns[column] with { Part = -1 } : ColumnInfo.Of(source!), column, source, part));
        }
        var (names, formulas) = Rest(call, at);
        foreach (var formula in formulas)
        {
            // Each formula is one aggregation over CURRENTGROUP(), and nothing around it (measured).
            if (formula is not CallSyntax { Name: var name, Arguments: [CallSyntax { Name: var rows }, ..] } || !rows.Equals("CURRENTGROUP", StringComparison.OrdinalIgnoreCase)
                || !Aggregations.Contains(name))
                throw Binder.Wrong("A formula of GROUPBY is an aggregation such as SUMX, COUNTX or MAXX over CURRENTGROUP().", formula);
        }
        var before = b.Group;
        try
        {
            b.Group = new CurrentGroupNode(table.Schema, b.Reserve());
            var values = b.Over(new Schema([.. groups.Select(g => g.Info)]), out var place, () => Array.ConvertAll(formulas, b.Scalar));
            var schema = b.Distinct(new Schema([.. groups.Select(g => g.Info), .. names.Select((n, i) => DaxFunctions.Named(n, values[i].Type, values[i].Format))]), call);
            return new GroupByNode(schema, table, [.. groups], b.Group.Place, place, values);
        }
        finally
        {
            b.Group = before;
        }
    }

    public static TableNode Columns(Binder b, CallSyntax call)
    {
        var (blocks, filters) = (new List<SummaryBlock>(), new List<FilterArgument>());
        var at = 0;
        // Columns first, filters behind them, then the names with their formulas.
        for (; at < call.Arguments.Length && !IsText(call.Arguments[at]); at++)
        {
            switch (call.Arguments[at])
            {
                case NameSyntax { Column: not null } name:
                    blocks.Add(new SummaryBlock([[b.Column(name, "SUMMARIZECOLUMNS")]], [], []));
                    break;
                case CallSyntax { Name: var function } rollup when function.Equals("ROLLUPADDISSUBTOTAL", StringComparison.OrdinalIgnoreCase):
                    blocks.Add(Rollup(b, rollup));
                    break;
                case CallSyntax { Name: var function } group when function.Equals("ROLLUPGROUP", StringComparison.OrdinalIgnoreCase):
                    blocks.Add(new SummaryBlock([[.. group.Arguments.Select(a => b.Column(a, "ROLLUPGROUP"))]], [], []));
                    break;
                case CallSyntax { Name: var function } visual when function.Equals("NONVISUAL", StringComparison.OrdinalIgnoreCase):
                    b.Program.Newer = true;
                    filters.Add(b.Filter(visual.Arguments[0]!));
                    break;
                case { } filter:
                    {
                        var made = b.Filter(filter);
                        if (made is not TableArgument && !made.Keeps)
                            throw Binder.Wrong("SUMMARIZECOLUMNS takes tables as filters.", filter);
                        filters.Add(made);
                        break;
                    }
                default:
                    throw new DaxException(DaxError.Meaning, "SUMMARIZECOLUMNS needs a column or a table here.", call.Start, call.Length);
            }
        }
        var (names, formulas) = Rest(call, at);
        var values = new ScalarNode[formulas.Length];
        var ignored = new bool[formulas.Length];
        for (var i = 0; i < values.Length; i++)
        {
            var formula = formulas[i];
            if (formula is CallSyntax { Name: var function, Arguments: [{ } inner] } && function.Equals("IGNORE", StringComparison.OrdinalIgnoreCase))
                (ignored[i], formula) = (true, inner);
            values[i] = b.Inside(() => b.Scalar(formula));
        }
        // First all columns, then those that tell the totals, then the formulas (measured).
        var columns = blocks.SelectMany(b => b.Levels).SelectMany(l => l).Select(c => ColumnInfo.Of(c)).ToList();
        columns.AddRange(blocks.SelectMany(b => b.Names).Select(n => DaxFunctions.Named(n!, DaxType.Logical, "")));
        columns.AddRange(names.Select((n, i) => DaxFunctions.Named(n, values[i].Type, values[i].Format)));
        b.Program.Store.Groups = true;
        return new SummarizeColumnsNode(b.Distinct(new Schema([.. columns]), call, blocks.Sum(b => b.Levels.Sum(l => l.Length))), [.. blocks], [.. filters], values, ignored);
    }

    /// <summary>ROLLUPADDISSUBTOTAL: columns, each with the name of the one that tells totals over it, and filters of the totals between them.</summary>
    static SummaryBlock Rollup(Binder b, CallSyntax call)
    {
        var (levels, names, filters) = (new List<ColumnStore[]>(), new List<string?>(), new List<FilterArgument?>());
        FilterArgument? pending = null;
        for (var i = 0; i < call.Arguments.Length; i++)
        {
            switch (call.Arguments[i])
            {
                case null:
                    break;
                case NameSyntax { Column: not null } name:
                    Level([b.Column(name, "ROLLUPADDISSUBTOTAL")], ref i);
                    break;
                case CallSyntax { Name: var function } group when function.Equals("ROLLUPGROUP", StringComparison.OrdinalIgnoreCase):
                    Level([.. group.Arguments.Select(a => b.Column(a, "ROLLUPGROUP"))], ref i);
                    break;
                case var filter:
                    pending = b.Filter(filter);
                    break;
            }
        }
        filters.Add(pending);
        return new SummaryBlock([.. levels], [.. names], [.. filters]);

        void Level(ColumnStore[] columns, ref int at)
        {
            if (at + 1 >= call.Arguments.Length || !IsText(call.Arguments[at + 1]))
                throw Binder.Wrong("Each column of ROLLUPADDISSUBTOTAL needs a name behind it for the column that tells the totals.", call.Arguments[at]!);
            filters.Add(pending);
            pending = null;
            levels.Add(columns);
            names.Add(DaxFunctions.Text(call.Arguments[++at]!, "The name of a column"));
        }
    }

    public static TableNode AddMissingItems(Binder b, CallSyntax call)
    {
        // The columns whose items are all shown, the table, the columns it is grouped by, filters.
        var (all, groups, filters, subtotals) = (new List<ColumnStore>(), new List<ColumnStore>(), new List<FilterArgument>(), new List<(ColumnStore[] Columns, string Name)>());
        TableNode? table = null;
        foreach (var argument in call.Arguments)
        {
            switch (argument)
            {
                case null:
                    break;
                case NameSyntax { Column: not null } name when table == null:
                    all.Add(b.Column(name, "ADDMISSINGITEMS"));
                    break;
                case NameSyntax { Column: not null } name:
                    groups.Add(b.Column(name, "ADDMISSINGITEMS"));
                    break;
                case CallSyntax { Name: var function } group when function.Equals("ROLLUPGROUP", StringComparison.OrdinalIgnoreCase):
                    (table == null ? all : groups).AddRange(group.Arguments.Select(a => b.Column(a, "ROLLUPGROUP")));
                    break;
                case CallSyntax { Name: var function } rollup when function.Equals("ROLLUPISSUBTOTAL", StringComparison.OrdinalIgnoreCase):
                    {
                        for (var i = 0; i < rollup.Arguments.Length; i++)
                        {
                            ColumnStore[]? columns = rollup.Arguments[i] switch
                            {
                                NameSyntax { Column: not null } name => [b.Column(name, "ROLLUPISSUBTOTAL")],
                                CallSyntax { Name: var inner } group when inner.Equals("ROLLUPGROUP", StringComparison.OrdinalIgnoreCase) => [.. group.Arguments.Select(a => b.Column(a, "ROLLUPGROUP"))],
                                _ => null,
                            };
                            if (columns == null)
                                continue;
                            groups.AddRange(columns);
                            if (i + 1 < rollup.Arguments.Length && rollup.Arguments[i + 1] is NameSyntax { Table: null, Column: { } flag })
                            {
                                subtotals.Add((columns, flag));
                                i++;
                            }
                        }
                        break;
                    }
                case { } other when table == null:
                    table = b.Table(other);
                    break;
                case { } filter:
                    filters.Add(b.Filter(filter));
                    break;
            }
        }
        if (table == null)
            throw new DaxException(DaxError.Meaning, "ADDMISSINGITEMS needs a table.", call.Start, call.Length);
        foreach (var column in groups.Concat(all))
        {
            if (table.Schema.Find(column) < 0)
                throw new DaxException(DaxError.Meaning, $"The table has no column {column}.", call.Start, call.Length);
        }
        return new AddMissingNode(table, [.. all], [.. filters], [.. subtotals]);
    }
}

sealed partial class Binder
{
    /// <summary>Whether rows of a table belong to one of another, as the relationships are that are active or can be used.</summary>
    public bool Reaches(TableStore table, TableStore other) => ReferenceEquals(table, other) || IsAbove(table, other);

    /// <summary>A place for rows that no scope names.</summary>
    public int Reserve() => rows++;

    /// <summary>The place of the innermost rows.</summary>
    public int Innermost => scopes[^1].Place;

    /// <summary>Makes ready what is calculated under filters that are those of one of the rows at hand already.</summary>
    public T Inside<T>(int place, Func<T> make)
    {
        var scope = scopes.Find(s => s.Place == place)!;
        var before = scope.Filtered;
        scope.Filtered = true;
        try
        {
            return make();
        }
        finally
        {
            scope.Filtered = before;
        }
    }
}

/// <summary>SUMMARIZE: the different values of some columns, and for each of them formulas calculated over the rows that have them.</summary>
sealed class SummarizeNode : TableNode
{
    readonly TableNode table;
    readonly GroupColumn[] groups;
    readonly int steps, place;
    readonly ScalarNode[] values;

    public SummarizeNode(Schema schema, TableNode table, GroupColumn[] groups, int steps, int place, ScalarNode[] values) : base(schema)
    {
        (this.table, this.groups, this.steps, this.place, this.values) = (table, groups, steps, place, values);
        foreach (var value in values)
            Uses(value);
        this.WithoutRow(place, table);
        Uses(table);
        Follows |= Array.Exists(groups, g => g.Column < 0);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        var chosen = values.Length > 0 && table.Schema.Parts.Length == 1 ? table.Chosen(frame, filters) : null;
        var vectors = Array.ConvertAll(groups, g => Summary.Vector(rows, g.Column, g.Source, g.Part, filters));
        var levels = new List<TableValue>();
        // With ROLLUP first the rows of all columns, then those that sum up over the last, over the last two, over all.
        for (var level = steps; level >= 0; level--)
        {
            // Without a row there is no sum over all of them either.
            if (rows.Count == 0 && level < steps)
                break;
            levels.Add(Level(frame, filters, rows, chosen, vectors, level));
        }
        return levels.Count == 1 ? levels[0] : GenerateNode.Joined(Schema, levels, frame.Run.Collation);
    }

    TableValue Level(Frame frame, FilterContext filters, TableValue rows, ColumnSet? chosen, Vector[] vectors, int level)
    {
        (ColumnStore? Source, int[] Codes)[] by = [.. Enumerable.Range(0, groups.Length).Where(g => groups[g].Rolled <= level).Select(g => (groups[g].Source, vectors[g].Codes(rows.Count, frame.Run.Collation)))];
        var count = Tuples.Groups([.. by.Select(b => b.Codes)], rows.Count, out var groupOf);
        var (firsts, at) = (new int[count], 0);
        for (var row = 0; row < rows.Count && at < count; row++)
        {
            if (groupOf[row] == at)
                firsts[at++] = row;
        }
        var columns = new Vector[groups.Length + steps];
        for (var g = 0; g < groups.Length; g++)
            columns[g] = groups[g].Rolled <= level ? Loose(vectors[g].Take(firsts), count) : RolledVector.Instance;
        for (var step = 1; step <= steps; step++)
            columns[groups.Length + step - 1] = new ConstantVector(ModelValue.Of(step > level));
        var made = new TableValue(count, columns, []);
        if (values.Length == 0)
            return new TableValue(count, columns[..groups.Length], []);

        // Each group filters by its rows of the tables of the model, and by those of columns that come from it by themselves.
        var sets = GroupSet.Of(table.Schema, rows, by, groupOf, count, filters, chosen, []);
        var numbers = new int[count];
        for (var group = 0; group < count; group++)
            numbers[group] = group;
        frame.Tables[place] = made;
        var block = Block.Of(frame, filters.With([], new ColumnSet().AddAll(sets.SelectMany(s => s.Columns))), [.. sets.Select(s => new Key(s, numbers))], place, count);
        var results = Array.ConvertAll(values, v => v.Values(block));
        return new TableValue(count, [.. columns.AsSpan(0, groups.Length), .. results.Select(r => ValueVector.Of(r, frame.Run.Collation))], []);
    }

    /// <summary>A column apart from the rows of its table.</summary>
    static Vector Loose(Vector vector, int count)
    {
        if (vector is not BaseVector { Source: { } source })
            return vector;
        var codes = new int[count];
        for (var row = 0; row < count; row++)
            codes[row] = vector.Code(row);
        return new CodeVector(source, codes);
    }
}

/// <summary>CURRENTGROUP: the rows of the group a formula of GROUPBY is calculated for.</summary>
sealed class CurrentGroupNode : TableNode
{
    public readonly int Place;

    public CurrentGroupNode(Schema schema, int place) : base(schema)
    {
        Place = place;
        Rows = Bit(place);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters) => frame.Tables[Place];
}

/// <summary>GROUPBY: like SUMMARIZE, but the formulas go over the rows of each group themselves and nothing is filtered.</summary>
sealed class GroupByNode : TableNode
{
    readonly TableNode table;
    readonly GroupColumn[] groups;
    readonly int group, place;
    readonly ScalarNode[] values;

    public GroupByNode(Schema schema, TableNode table, GroupColumn[] groups, int group, int place, ScalarNode[] values) : base(schema)
    {
        (this.table, this.groups, this.group, this.place, this.values) = (table, groups, group, place, values);
        foreach (var value in values)
            Uses(value);
        this.WithoutRow(place, table);
        this.WithoutRow(group, table);
        Uses(table);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        var vectors = Array.ConvertAll(groups, g => Summary.Vector(rows, g.Column, g.Source, g.Part, filters));
        var count = Tuples.Groups(Array.ConvertAll(vectors, v => v.Codes(rows.Count, frame.Run.Collation)), rows.Count, out var groupOf);
        var lists = new List<int>[count];
        for (var row = 0; row < rows.Count; row++)
            (lists[groupOf[row]] ??= []).Add(row);
        var firsts = Array.ConvertAll(lists, l => l[0]);
        var columns = Array.ConvertAll(vectors, v => v.Take(firsts));
        frame.Tables[place] = new TableValue(count, columns, []);
        var results = Array.ConvertAll(values, _ => new ModelValue[count]);
        for (var g = 0; g < count; g++)
        {
            frame.Rows[place] = g;
            frame.Tables[group] = rows.Take([.. lists[g]]);
            frame.Run.Step();
            for (var i = 0; i < values.Length; i++)
                results[i][g] = values[i].Evaluate(frame, filters);
        }
        return new TableValue(count, [.. columns, .. results.Select(r => ValueVector.Of(r, frame.Run.Collation))], []);
    }
}

/// <summary>Columns of a SUMMARIZECOLUMNS that stand together: one alone, or the steps of a ROLLUPADDISSUBTOTAL.</summary>
/// <param name="Levels">The columns of each step.</param>
/// <param name="Names">For each step the name of the column that tells totals over it; none for columns without totals.</param>
/// <param name="Filters">For each step what filters the total that comes before it, and last what filters the rows of all steps.</param>
sealed record SummaryBlock(ColumnStore[][] Levels, string?[] Names, FilterArgument?[] Filters)
{
    public bool HasTotals => Names.Length > 0;
}

/// <summary>
/// SUMMARIZECOLUMNS: the values of some columns, each with each, but of one table only those that stand together in a row; formulas for them, and of
/// all that the rows for which a formula gives something.
/// </summary>
sealed class SummarizeColumnsNode : TableNode
{
    readonly SummaryBlock[] blocks;
    readonly FilterArgument[] filters;
    readonly ScalarNode[] values;
    readonly bool[] ignored;

    public SummarizeColumnsNode(Schema schema, SummaryBlock[] blocks, FilterArgument[] filters, ScalarNode[] values, bool[] ignored) : base(schema)
    {
        (this.blocks, this.filters, this.values, this.ignored) = (blocks, filters, values, ignored);
        foreach (var filter in filters)
            Uses(filter);
        foreach (var value in values)
            Uses(value);
        foreach (var block in blocks)
        {
            foreach (var filter in block.Filters)
                Uses(filter);
            foreach (var column in block.Levels.SelectMany(l => l))
                Reads |= Bit(column.Table.Index);
        }
    }

    /// <summary>What one of the filters came to.</summary>
    /// <param name="Table">The table it is, with its rows and the columns by which they were chosen; null for a condition.</param>
    /// <param name="Made">What it filters.</param>
    sealed record Filter(TableArgument? Table, TableValue? Rows, ColumnSet? Chosen, ContextParts Made);

    public override TableValue Evaluate(Frame frame, FilterContext context)
    {
        var made = Array.ConvertAll(filters, filter =>
        {
            var parts = new ContextParts();
            if (filter is not TableArgument { Table: var table } argument)
            {
                filter.AddTo(parts, frame, context);
                return new Filter(null, null, null, parts);
            }
            var rows = table.Evaluate(frame, context);
            var chosen = table.Schema.Parts.Length == 1 ? table.Chosen(frame, context) : null;
            argument.Add(parts, TableArgument.Of(table.Schema, rows, context, chosen));
            return new Filter(argument, rows, chosen, parts);
        });
        // How many steps of each block are there: all of them, or fewer in the totals.
        var depth = Array.ConvertAll(blocks, b => b.Levels.Length);
        var levels = new List<TableValue>();
        while (true)
        {
            levels.Add(Level(frame, context, made, depth));
            var at = blocks.Length - 1;
            for (; at >= 0; at--)
            {
                if (blocks[at].HasTotals && depth[at] > 0)
                {
                    depth[at]--;
                    break;
                }
                depth[at] = blocks[at].Levels.Length;
            }
            if (at < 0)
                break;
        }
        return levels.Count == 1 ? levels[0] : GenerateNode.Joined(Schema, levels, frame.Run.Collation);
    }

    TableValue Level(Frame frame, FilterContext context, Filter[] filters, int[] depth)
    {
        var columns = new List<ColumnStore>();
        for (var i = 0; i < blocks.Length; i++)
        {
            for (var level = 0; level < depth[i]; level++)
                columns.AddRange(blocks[i].Levels[level]);
        }
        // A table among the filters that says something of the columns of the cells is put into groups by them: each cell sees its group, and there
        // are no cells but those that stand together there (measured, tests/corpus/xlsx/questions/dax/32).
        var (all, plain) = (new ContextParts(), new ContextParts());
        var (merged, loose) = (new List<(Filter Filter, ColumnStore[] By)>(), new List<ContextFilter>());
        foreach (var filter in filters)
        {
            ColumnStore[] by = filter.Table == null ? [] : [.. columns.Where(c => GroupSet.Names(filter.Table.Table.Schema, c, context)).Distinct()];
            all.Add(filter.Made);
            if (by.Length == 0)
            {
                plain.Add(filter.Made);
                continue;
            }
            merged.Add((filter, by));
            plain.Remove(filter.Made.Overridden);
        }
        ContextFilter[] others = [.. plain.Added, .. plain.Kept];
        var (sets, keys, covered) = (new List<GroupSet>(), new List<(GroupSet Set, int At)>(), new ColumnSet());
        foreach (var (filter, by) in merged)
        {
            var (schema, rows) = (filter.Table!.Table.Schema, filter.Rows!);
            if (others.Length > 0 && rows.Parts.Length > 0)
            {
                // The rows the other filters leave of it count (measured: of sales of more than five pieces and the days of 2023 ALL(Dates) leaves
                // for a color those of the products and quantities that were sold in 2023, of all years).
                var met = new FilterContext(context.Store, others, context.Switches);
                rows = rows.Take([.. Enumerable.Range(0, rows.Count).Where(row => Array.TrueForAll(filter.Rows!.Parts, p => met.Visible(p.Table).Contains(p[row])))]);
            }
            var own = GroupSet.Of(schema, rows, by, context, filter.Chosen, others);
            sets.Add(own[0]);
            if (schema.Parts.Length == 0 && own[0].Columns.All(by.Contains))
            {
                // Such a table says no more of a cell than what its columns are.
                loose.AddRange(filter.Made.Added);
                loose.AddRange(filter.Made.Kept);
                continue;
            }
            keys.AddRange(own.Select(s => (s, sets.Count - 1)));
            covered.AddAll(by);
        }
        var (seen, under) = (all.Apply(context), plain.Apply(context));
        for (var i = 0; i < blocks.Length; i++)
        {
            if (blocks[i].Filters.Length > depth[i] && blocks[i].Filters[depth[i]] is { } filter)
                (seen, under) = (With(filter, seen), With(filter, under));
        }
        var cells = Cells.Of([.. columns], seen, frame.Run, sets);
        // ALLSELECTED goes back to the filters outside, which are common to all cells.
        var outside = new Shadow(() => loose);
        var block = Block.Of(frame, under, [.. keys.Select(k => new Key(k.Set, cells.Groups[k.At])),
            .. Enumerable.Range(0, columns.Count).Where(i => !covered.Contains(columns[i])).Select(i => new Key(columns[i], cells.Codes[i]) { Shadow = outside })], cells.Count);
        var results = Array.ConvertAll(values, v => v.Values(block));
        // Rows where every formula gives a blank are left out; without formulas, or with none but those of IGNORE, all stay (measured).
        var kept = new List<int>(cells.Count);
        var asked = Enumerable.Range(0, values.Length).Where(i => !ignored[i]).ToArray();
        for (var row = 0; row < cells.Count; row++)
        {
            if (asked.Length == 0 || Array.Exists(asked, i => !results[i][row].IsBlank))
                kept.Add(row);
        }
        int[] places = [.. kept];
        var (made, flags) = (new List<Vector>(), new List<Vector>());
        var next = 0;
        for (var i = 0; i < blocks.Length; i++)
        {
            for (var level = 0; level < blocks[i].Levels.Length; level++)
            {
                foreach (var column in blocks[i].Levels[level])
                {
                    if (level >= depth[i])
                    {
                        made.Add(RolledVector.Instance);
                        continue;
                    }
                    var codes = cells.Codes[next++];
                    made.Add(new CodeVector(column, Array.ConvertAll(places, p => codes[p])));
                }
                if (blocks[i].Names.Length > level)
                    flags.Add(new ConstantVector(ModelValue.Of(level >= depth[i])));
            }
        }
        made.AddRange(flags);
        foreach (var result in results)
            made.Add(new ValueVector(Array.ConvertAll(places, p => result[p])));
        return new TableValue(places.Length, [.. made], []);

        FilterContext With(FilterArgument filter, FilterContext under)
        {
            var parts = new ContextParts();
            filter.AddTo(parts, frame, seen);
            return parts.Apply(under);
        }
    }
}

/// <summary>Values of columns, each with each; of columns of one table only those that stand together in one of its rows that is left to see.</summary>
sealed class Cells
{
    readonly ColumnStore[] columns;

    /// <summary>For each column the code of each row; null for a column that is still to come.</summary>
    readonly int[]?[] codes;

    readonly int[]?[] groups;

    public readonly int Count;

    /// <summary>For each column the code of each row.</summary>
    public int[][] Codes => codes!;

    /// <summary>For each of the groups the cells were made with the number of the one each cell is in.</summary>
    public int[][] Groups => groups!;

    Cells(ColumnStore[] columns, int[]?[] codes, int[]?[] groups, int count) => (this.columns, this.codes, this.groups, Count) = (columns, codes, groups, count);

    /// <param name="sets">Groups by some of the columns: what does not stand together in one of them does not here.</param>
    public static Cells Of(ColumnStore[] columns, FilterContext filters, Run run, List<GroupSet>? sets = null)
    {
        var made = new Cells(columns, new int[columns.Length][], new int[sets?.Count ?? 0][], 1);
        for (var i = 0; i < made.groups.Length; i++)
        {
            var set = sets![i];
            var numbers = new int[set.Count];
            for (var group = 0; group < numbers.Length; group++)
                numbers[group] = group;
            made = made.With(Array.ConvertAll(columns, c => set.By.Contains(c) ? set.Codes(c) : null), [.. made.groups.Select((_, at) => at == i ? numbers : null)], set.Count, run);
        }
        foreach (var table in columns.Select(c => c.Table).Distinct())
        {
            var own = Array.FindAll(columns, c => ReferenceEquals(c.Table, table));
            var rows = AllNode.Distinct(own, filters.Visible(table), true);
            made = made.With(Array.ConvertAll(columns, c => Array.IndexOf(own, c) is >= 0 and var at ? rows.Columns[at].Codes(rows.Count, run.Collation) : null), new int[made.groups.Length][], rows.Count, run);
        }
        return made;
    }

    /// <summary>Puts other rows to these, each to each; where both have a column only those that are the same in it.</summary>
    Cells With(int[]?[] more, int[]?[] moreGroups, int count, Run run)
    {
        var shared = Enumerable.Range(0, columns.Length).Where(i => codes[i] != null && more[i] != null).ToArray();
        int[] mine, others;
        if (shared.Length == 0)
        {
            var both = run.Fits((long)Count * count);
            (mine, others) = (new int[both], new int[both]);
            for (int a = 0, at = 0; a < Count; a++)
            {
                for (var b = 0; b < count; b++, at++)
                    (mine[at], others[at]) = (a, b);
            }
        }
        else
        {
            var index = new TupleIndex([.. shared.Select(i => more[i]!)], [.. shared.Select(i => columns[i].Values.Length)], count);
            var (starts, rows) = Tuples.Sorted(index.Ids, index.Count);
            var (ids, both) = (new int[Count], 0L);
            for (var a = 0; a < ids.Length; a++)
            {
                for (var i = 0; i < shared.Length; i++)
                    ids[a] = index.Next(i, ids[a], codes[shared[i]]![a]);
                if (ids[a] >= 0)
                    both += starts[ids[a] + 1] - starts[ids[a]];
            }
            (mine, others) = (new int[run.Fits(both)], new int[(int)both]);
            for (int a = 0, at = 0; a < ids.Length; a++)
            {
                if (ids[a] < 0)
                    continue;
                foreach (var b in rows.AsSpan(starts[ids[a]]..starts[ids[a] + 1]))
                    (mine[at], others[at++]) = (a, b);
            }
        }
        return new Cells(columns, Both(codes, more), Both(groups, moreGroups), mine.Length);

        int[]?[] Both(int[]?[] first, int[]?[] second)
        {
            var both = new int[first.Length][];
            for (var i = 0; i < both.Length; i++)
            {
                if ((first[i] ?? second[i]) is { } all)
                    both[i] = Array.ConvertAll(first[i] != null ? mine : others, row => all[row]);
            }
            return both;
        }
    }
}

/// <summary>
/// ADDMISSINGITEMS: to a table from SUMMARIZECOLUMNS the combinations of the columns shown whole that it does not have; the other columns of such a
/// row are blank (measured).
/// </summary>
sealed class AddMissingNode : TableNode
{
    readonly TableNode table;
    readonly ColumnStore[] all;
    readonly FilterArgument[] filters;
    readonly (ColumnStore[] Columns, string Name)[] subtotals;

    public AddMissingNode(TableNode table, ColumnStore[] all, FilterArgument[] filters, (ColumnStore[] Columns, string Name)[] subtotals) : base(table.Schema)
    {
        (this.table, this.all, this.filters, this.subtotals) = (Uses(table), all, filters, subtotals);
        foreach (var filter in filters)
            Uses(filter);
        foreach (var column in all)
            Reads |= Bit(column.Table.Index);
    }

    public override TableValue Evaluate(Frame frame, FilterContext context)
    {
        var rows = table.Evaluate(frame, context);
        var parts = new ContextParts();
        foreach (var filter in filters)
            filter.AddTo(parts, frame, context);
        var filtered = parts.Apply(context);
        var places = Array.ConvertAll(all, g => table.Schema.Find(g));
        var known = new HashSet<ModelValue[]>(new RowComparer(frame.Run.Collation));
        for (var row = 0; row < rows.Count; row++)
        {
            if (!IsTotal(rows, row))
                known.Add(Array.ConvertAll(places, p => rows.Columns[p][row]));
        }
        var cells = Cells.Of(all, filtered, frame.Run);
        var missing = new List<int>();
        for (var row = 0; row < cells.Count; row++)
        {
            if (!known.Contains(all.Select((g, i) => g.Values[cells.Codes[i][row]]).ToArray()))
                missing.Add(row);
        }
        if (missing.Count == 0)
            return rows;
        var columns = new Vector[Schema.Columns.Length];
        for (var c = 0; c < columns.Length; c++)
        {
            var group = Array.IndexOf(places, c);
            columns[c] = group >= 0 ? new CodeVector(all[group], [.. missing.Select(m => cells.Codes[group][m])])
                : new ConstantVector(Array.Exists(subtotals, s => DataModel.Same(s.Name, Schema.Columns[c].Name)) ? ModelValue.Of(false) : default);
        }
        return GenerateNode.Joined(Schema, [rows, new TableValue(missing.Count, columns, [])], frame.Run.Collation);
    }

    bool IsTotal(TableValue rows, int row)
    {
        foreach (var (_, name) in subtotals)
        {
            var at = Array.FindIndex(Schema.Columns, c => DataModel.Same(c.Name, name));
            if (at >= 0 && rows.Columns[at][row].Logical)
                return true;
        }
        return false;
    }
}
