namespace FreeSlate.Xlsx.Model.Dax;

// Functions that make tables of tables, and those that make one value of a table.
static partial class DaxFunctions
{
    static void AddTables(Dictionary<string, DaxFunction> all)
    {
        all.Table("ADDCOLUMNS", "a table, s name, a expression, ...2", (b, call) =>
        {
            var table = b.Each(call.Arguments[0]!);
            var place = 0;
            var (names, values) = b.Reading(() => Named(b, call.Arguments.AsSpan(1), table, out place), out var asked);
            var columns = names.Select((n, i) => Added(n, values[i], place, table.Schema));
            var schema = new Schema([.. table.Schema.Columns, .. columns], table.Schema.Parts);
            return new AddColumnsNode(b.Distinct(schema, call, table.Schema.Columns.Length), table, place, values, false, asked);
        });
        all.Table("SELECTCOLUMNS", "a table, a name, [a expression], ...", (b, call) => SelectColumns(b, call));
        all.Table("ROW", "s name, a expression, ...2", (b, call) =>
        {
            var (names, values) = Named(b, call.Arguments, null, out _);
            return new RowNode(b.Distinct(new Schema([.. names.Select((n, i) => Named(n, values[i].Type, values[i].Format))]), call), values);
        });
        all.Table("CROSSJOIN", "a table, a other, ...", (b, call) =>
        {
            var tables = Array.ConvertAll(call.Arguments, a => b.Table(a!));
            return new CrossJoinNode(b.Distinct(tables.Select(t => t.Schema).Aggregate(Schema.Of), call), tables);
        });
        all.Table("GENERATE", "a table, a other", (b, call) => Generate(b, call, false));
        all.Table("GENERATEALL", "a table, a other", (b, call) => Generate(b, call, true));
        all.Table("UNION", "a table, a other, ...", (b, call) =>
        {
            var tables = Array.ConvertAll(call.Arguments, a => b.Table(a!));
            return new UnionNode(Same(tables, call, "UNION"), tables);
        });
        all.Table("INTERSECT", "a table, a other", (b, call) => Meet(b, call, true));
        all.Table("EXCEPT", "a table, a other", (b, call) => Meet(b, call, false));
        all.Table("TOPN", "i count, a table, [a key], [a order], ...2", (b, call) => TopN(b, call), leavesOut: true);
        all.Table("SAMPLE", "i count, a table, a key, [a order], ...2", (b, call) => Sample(b, call), leavesOut: true);
        all.Table("SUMMARIZE", "a table, [a column], ...", (b, call) => Summary.Summarize(b, call));
        all.Table("GROUPBY", "a table, [a column], ...", (b, call) => Summary.GroupBy(b, call));
        all.Table("SUMMARIZECOLUMNS", "[a column], ...", (b, call) => Summary.Columns(b, call));
        all.Table("CURRENTGROUP", "", (b, _) => b.Group ?? throw new DaxException(DaxError.Meaning, "CURRENTGROUP stands only in an aggregation of GROUPBY."));
        foreach (var name in new[] { "ROLLUP", "ROLLUPGROUP", "ROLLUPADDISSUBTOTAL", "ROLLUPISSUBTOTAL", "NONVISUAL" })
            all.Table(name, "a column, ...", (_, call) => throw new DaxException(DaxError.Meaning, $"{call.Name} stands only among the columns of SUMMARIZE, SUMMARIZECOLUMNS or ADDMISSINGITEMS."), leavesOut: true);
        all.Special("IGNORE", "a expression", (_, _) => throw new DaxException(DaxError.Meaning, "IGNORE stands only among the expressions of SUMMARIZECOLUMNS."));
        all.Special("ISSUBTOTAL", "a column", (b, call) => b.Subtotal(b.Column(call.Arguments[0], "ISSUBTOTAL"), call));
        all.Table("ADDMISSINGITEMS", "a column, ...", (b, call) => Summary.AddMissingItems(b, call), leavesOut: true);
        all.Table("NATURALINNERJOIN", "a table, a other", (b, call) => NaturalJoinNode.Of(b, call, false));
        all.Table("NATURALLEFTOUTERJOIN", "a table, a other", (b, call) => NaturalJoinNode.Of(b, call, true));
        all.Table("DATATABLE", "s name, a type, a rows, ...", (b, call) => DataTable(b, call));
        all.Table("GENERATESERIES", "n start, n end, [n step]", (b, call) =>
        {
            var parts = Array.ConvertAll(call.Arguments, a => PlainNode.Argument(b, a!, 'n'));
            var type = parts.Select(p => p.Type).Aggregate(DaxTypes.Common);
            if (type is DaxType.Date)
                type = parts[0].Type;
            return new SeriesNode(Array.ConvertAll(parts, p => p), type is DaxType.Blank ? DaxType.Whole : type);
        }, true);
        all.Table("SUBSTITUTEWITHINDEX", "a table, s name, a other, a key, [a order], ...2", (b, call) => SubstituteWithIndex(b, call), leavesOut: true);
        all.Table("DETAILROWS", "a measure", (b, call) => DetailRows(b, call));

        all.Special("CONTAINS", "a table, a column, a value, ...2", (b, call) =>
        {
            var table = b.Table(call.Arguments[0]!);
            var pairs = new List<(int, ColumnStore?, int, ScalarNode)>();
            for (var i = 1; i + 1 < call.Arguments.Length; i += 2)
            {
                var (column, source, part, type) = Summary.Find(b, table.Schema, call.Arguments[i]!, "CONTAINS");
                var value = b.Scalar(call.Arguments[i + 1]!);
                if (!Comparison.Fits(type, value.Type))
                    throw Binder.Wrong($"A {value.Type.Called()} is not among values of the type {type.Called()}.", call.Arguments[i + 1]!);
                pairs.Add((column, source, part, value));
            }
            if (call.Arguments.Length % 2 == 0)
                throw new DaxException(DaxError.Meaning, "CONTAINS needs a value for each column.");
            return new ContainsNode(table, [.. pairs]);
        });
        all.Special("CONTAINSROW", "a table, a value, ...", (b, call) =>
        {
            var table = b.Table(call.Arguments[0]!);
            var values = call.Arguments.Skip(1).Select(a => b.Scalar(a!)).ToArray();
            if (values.Length != table.Schema.Columns.Length)
                throw new DaxException(DaxError.Meaning, $"The table has {table.Schema.Columns.Length} columns, not {values.Length} as there are values.");
            for (var i = 0; i < values.Length; i++)
            {
                if (!Comparison.Fits(values[i].Type, table.Schema.Columns[i].Type))
                    throw Binder.Wrong($"A {values[i].Type.Called()} is not among values of the type {table.Schema.Columns[i].Type.Called()}.", call.Arguments[i + 1]!);
            }
            return new InNode(values, table);
        });
        all.Special("ISEMPTY", "a table", (b, call) => new IsEmptyNode(b.Table(call.Arguments[0]!)));
        all.Special("RANKX", "a table, a expression, [a value], [a order], [a ties]", (b, call) => RankX(b, call), leavesOut: true);
        all.Special("CONCATENATEX", "a table, a expression, [s delimiter], [a key], [a order], ...2", (b, call) => ConcatenateX(b, call), leavesOut: true);
        all.Special("ISONORAFTER", "a value, a start, [a order], ...", (b, call) => AfterNode.Of(b, call, true, Ascending), leavesOut: true);
        all.Special("ISAFTER", "a value, a start, [a order], ...", (b, call) => AfterNode.Of(b, call, false, Ascending), true, true);
        all.Table("FIRSTNONBLANK", "a column, a expression", (b, call) => NonBlank(b, call, false));
        all.Table("LASTNONBLANK", "a column, a expression", (b, call) => NonBlank(b, call, true));
        all.Special("FIRSTNONBLANKVALUE", "a column, a expression", (b, call) => new NonBlankValueNode(NonBlank(b, call, false)), true);
        all.Special("LASTNONBLANKVALUE", "a column, a expression", (b, call) => new NonBlankValueNode(NonBlank(b, call, true)), true);
    }

    /// <summary>A column a formula adds: one that is only a column of the table at hand keeps where it comes from.</summary>
    static ColumnInfo Added(string name, ScalarNode value, int place, Schema table) =>
        value is ColumnNode own && own.Place == place && table.Columns[own.Column] is { Source: { } source }
            ? Named(name, value.Type, value.Format, source) : Named(name, value.Type, value.Format);

    /// <summary>A name may say a table: "Sales[Total]" (measured).</summary>
    public static ColumnInfo Named(string name, DaxType type, string format, ColumnStore? source = null)
    {
        if (name.Length > 2 && name[^1] == ']' && name.IndexOf('[') is > 0 and var open)
            return new ColumnInfo(name[..open].Trim('\''), name[(open + 1)..^1], type, source, Format: format);
        return new ColumnInfo(null, name, type, source, Format: format);
    }

    /// <summary>Pairs of a name and a formula, which is calculated for each row of a table.</summary>
    static (string[] Names, ScalarNode[] Values) Named(Binder b, ReadOnlySpan<Syntax?> arguments, TableNode? table, out int place)
    {
        if (arguments.Length % 2 != 0)
            throw Binder.Wrong("Each name needs a formula behind it.", arguments[^1]!);
        var names = new string[arguments.Length / 2];
        var formulas = new Syntax[names.Length];
        for (var i = 0; i < names.Length; i++)
            (names[i], formulas[i]) = (NewName(arguments[2 * i]!), arguments[2 * i + 1]!);
        if (table != null)
            return (names, b.Over(table, out place, () => Array.ConvertAll(formulas, b.Scalar)));
        place = -1;
        return (names, Array.ConvertAll(formulas, b.Scalar));
    }

    /// <summary>A text that is written as such.</summary>
    public static string Text(Syntax syntax, string what) =>
        syntax is ConstantSyntax { Value: { IsBlank: false, Type: ModelType.Text } text } ? text.Text : throw Binder.Wrong($"{what} is written in quotation marks.", syntax);

    /// <summary>The name a formula gives a column.</summary>
    public static string NewName(Syntax syntax) => Text(syntax, "The name of a column") is { Length: > 0 } name ? name : throw Binder.Wrong("A column needs a name.", syntax);

    static AddColumnsNode SelectColumns(Binder b, CallSyntax call)
    {
        var table = b.Each(call.Arguments[0]!);
        var (names, formulas) = (new List<string?>(), new List<Syntax>());
        for (var i = 1; i < call.Arguments.Length; i++)
        {
            // A name may be missing where the formula is a column, which then keeps its own (newer engines).
            if (call.Arguments[i] is ConstantSyntax { Value: { IsBlank: false, Type: ModelType.Text } text } && i + 1 < call.Arguments.Length)
            {
                names.Add(text.Text);
                formulas.Add(call.Arguments[++i]!);
                continue;
            }
            if (call.Arguments[i] is not NameSyntax { Column: not null })
                throw Binder.Wrong("Each name needs a formula behind it.", call.Arguments[i]!);
            names.Add(null);
            formulas.Add(call.Arguments[i]!);
            b.Program.Newer = true;
        }
        var values = b.Over(table, out var place, () => formulas.Select(b.Scalar).ToArray());
        var columns = names.Select((n, i) => n != null ? Added(n, values[i], place, table.Schema)
            : values[i] is ColumnNode own ? own.Info with { Part = -1 } : new ColumnInfo(null, ((NameSyntax)formulas[i]).Column!, values[i].Type));
        return new AddColumnsNode(b.Distinct(new Schema([.. columns]), call), table, place, values, true);
    }

    static GenerateNode Generate(Binder b, CallSyntax call, bool all)
    {
        var table = b.Each(call.Arguments[0]!);
        var other = b.Over(table, out var place, () => b.Table(call.Arguments[1]!));
        return new GenerateNode(b.Distinct(Schema.Of(table.Schema, other.Schema), call), table, place, other, all);
    }

    /// <summary>The columns of tables that are laid one below the other: names of the first, types that hold all, and where they come from if it is the same for all.</summary>
    static Schema Same(TableNode[] tables, CallSyntax call, string name)
    {
        var first = tables[0].Schema.Columns;
        var columns = new ColumnInfo[first.Length];
        for (var i = 0; i < columns.Length; i++)
        {
            var (type, source) = (first[i].Type, first[i].Source);
            foreach (var table in tables.AsSpan(1))
            {
                if (table.Schema.Columns.Length != columns.Length)
                    throw new DaxException(DaxError.Meaning, $"The tables of {name} have different numbers of columns.", call.Start, call.Length);
                type = DaxTypes.Together(type, table.Schema.Columns[i].Type);
                if (!ReferenceEquals(source, table.Schema.Columns[i].Source))
                    source = null;
            }
            columns[i] = first[i] with { Type = type, Source = source, Part = -1 };
        }
        return new Schema(columns);
    }

    static MeetNode Meet(Binder b, CallSyntax call, bool both)
    {
        var (table, other) = (b.Table(call.Arguments[0]!), b.Table(call.Arguments[1]!));
        if (table.Schema.Columns.Length != other.Schema.Columns.Length)
            throw new DaxException(DaxError.Meaning, $"The tables of {call.Name} have different numbers of columns.");
        for (var i = 0; i < table.Schema.Columns.Length; i++)
        {
            if (!Comparison.Fits(table.Schema.Columns[i].Type, other.Schema.Columns[i].Type))
                throw new DaxException(DaxError.Meaning, $"The columns {table.Schema.Columns[i].FullName} and {other.Schema.Columns[i].FullName} are of types that are never the same.");
        }
        return new MeetNode(table, other, both);
    }

    /// <summary>Keys to sort by with their directions, from an argument on; each may leave its direction out.</summary>
    static (Syntax Key, bool Descending)[] Keys(Binder b, CallSyntax call, int from, bool descending)
    {
        var keys = new List<(Syntax, bool)>();
        for (var i = from; i < call.Arguments.Length; i += 2)
        {
            if (call.Arguments[i] is not { } key)
                throw new DaxException(DaxError.Meaning, $"{call.Name} needs a formula to sort by.", call.Start, call.Length);
            keys.Add((key, i + 1 < call.Arguments.Length && call.Arguments[i + 1] is { } order ? !Ascending(b, order) : descending));
        }
        return [.. keys];
    }

    /// <summary>ASC, 1 or TRUE; DESC, 0 or FALSE.</summary>
    static bool Ascending(Binder b, Syntax order) => b.Word(order) switch
    {
        "ASC" => true,
        "DESC" => false,
        _ => order is ConstantSyntax { Value: { IsBlank: false } value } && value.Type is ModelType.WholeNumber or ModelType.TrueFalse or ModelType.DecimalNumber ? value.Number != 0
            : throw Binder.Wrong("The direction is ASC or DESC.", order),
    };

    static TopNNode TopN(Binder b, CallSyntax call)
    {
        Required(call, 0, "a number of rows");
        Required(call, 1, "a table");
        var count = b.Scalar(call.Arguments[0]!, DaxType.Whole);
        var table = b.Each(call.Arguments[1]!);
        var keys = Keys(b, call, 2, true);
        var place = 0;
        var values = b.Reading(() => b.Over(table, out place, () => Array.ConvertAll(keys, k => b.Scalar(k.Key))), out var asked);
        return new TopNNode(count, table, place, [.. values.Select((v, i) => (v, keys[i].Descending))], asked);
    }

    static SampleNode Sample(Binder b, CallSyntax call)
    {
        Required(call, 0, "a number of rows");
        Required(call, 1, "a table");
        var count = b.Scalar(call.Arguments[0]!, DaxType.Whole);
        var table = b.Each(call.Arguments[1]!);
        var keys = Keys(b, call, 2, true);
        var values = b.Over(table, out var place, () => Array.ConvertAll(keys, k => b.Scalar(k.Key)));
        return new SampleNode(count, table, place, [.. values.Select((v, i) => (v, keys[i].Descending))]);
    }

    static void Required(CallSyntax call, int place, string what)
    {
        if (place >= call.Arguments.Length || call.Arguments[place] == null)
            throw new DaxException(DaxError.Meaning, $"{call.Name} needs {what}.", call.Start, call.Length);
    }

    static RankXNode RankX(Binder b, CallSyntax call)
    {
        Required(call, 0, "a table");
        Required(call, 1, "a formula");
        var table = b.Each(call.Arguments[0]!);
        var each = b.Over(table, out var place, () => b.Scalar(call.Arguments[1]!));
        // Without a value of its own the formula is calculated where the function stands.
        var value = b.Scalar((call.Arguments.Length > 2 ? call.Arguments[2] : null) ?? call.Arguments[1]!);
        var ascending = call.Arguments.Length > 3 && call.Arguments[3] is { } order && Ascending(b, order);
        var dense = false;
        if (call.Arguments.Length > 4 && call.Arguments[4] is { } ties)
            dense = b.Word(ties) switch { "DENSE" => true, "SKIP" => false, _ => throw Binder.Wrong("Ties are SKIP or DENSE.", ties) };
        if (!Comparison.Fits(each.Type, value.Type))
            throw new DaxException(DaxError.Meaning, $"A {value.Type.Called()} has no rank among values of the type {each.Type.Called()}.");
        return new RankXNode(table, place, each, value, ascending, dense);
    }

    static ConcatenateXNode ConcatenateX(Binder b, CallSyntax call)
    {
        Required(call, 0, "a table");
        Required(call, 1, "a formula");
        var table = b.Each(call.Arguments[0]!);
        var delimiter = call.Arguments.Length > 2 && call.Arguments[2] is { } between ? b.Scalar(between, DaxType.Text) : null;
        var keys = Keys(b, call, 3, false);
        var (value, sort) = b.Over(table, out var place, () => (b.Scalar(call.Arguments[1]!, DaxType.Text), Array.ConvertAll(keys, k => b.Scalar(k.Key))));
        return new ConcatenateXNode(table, place, value, delimiter, [.. sort.Select((v, i) => (v, keys[i].Descending))]);
    }

    static NonBlankNode NonBlank(Binder b, CallSyntax call, bool last)
    {
        var table = b.ColumnTable(call.Arguments[0]!, call.Name.ToUpperInvariant());
        var value = b.Over(table, out var place, () => b.Scalar(call.Arguments[1]!));
        return new NonBlankNode(table, place, value, last);
    }

    static KnownTableNode DataTable(Binder b, CallSyntax call)
    {
        var columns = new List<ColumnInfo>();
        var at = 0;
        for (; at + 2 < call.Arguments.Length; at += 2)
        {
            var type = b.Word(call.Arguments[at + 1]) switch
            {
                "INTEGER" => DaxType.Whole,
                "DOUBLE" => DaxType.Decimal,
                "STRING" => DaxType.Text,
                "BOOLEAN" => DaxType.Logical,
                "CURRENCY" => DaxType.Currency,
                "DATETIME" => DaxType.Date,
                _ => throw Binder.Wrong("The type of a column is INTEGER, DOUBLE, STRING, BOOLEAN, CURRENCY or DATETIME.", call.Arguments[at + 1]!),
            };
            columns.Add(new ColumnInfo(null, Text(call.Arguments[at]!, "The name of a column"), type));
        }
        if (at != call.Arguments.Length - 1 || call.Arguments[^1] is not RowsSyntax rows)
            throw new DaxException(DaxError.Meaning, "DATATABLE takes names with types and then the rows: { { 1, \"a\" }, { 2, \"b\" } }.");
        var values = Array.ConvertAll(columns.ToArray(), _ => new ModelValue[rows.Rows.Length]);
        var run = new Run(b.Store, DaxOptions.Default);
        for (var r = 0; r < rows.Rows.Length; r++)
        {
            var cells = rows.Rows[r] is RowsSyntax { Rows: var several } ? several : throw Binder.Wrong("Each row stands in braces of its own.", rows.Rows[r]);
            if (cells.Length != columns.Count)
                throw Binder.Wrong($"The row has {cells.Length} values for {columns.Count} columns.", rows.Rows[r]);
            for (var c = 0; c < cells.Length; c++)
                values[c][r] = Known(cells[c], columns[c].Type, run);
        }
        return new KnownTableNode(b.Distinct(new Schema([.. columns]), call), new TableValue(rows.Rows.Length, [.. values.Select(v => ValueVector.Of(v, run.Collation))], []));
    }

    /// <summary>A value as DATATABLE takes it: written as it is, with a sign or BLANK() at the most.</summary>
    static ModelValue Known(Syntax syntax, DaxType type, Run run)
    {
        switch (syntax)
        {
            case ConstantSyntax constant:
                return Conversion.To(constant.Value, type, run);
            case UnarySyntax { Op: Operator.Minus, Operand: ConstantSyntax { Value: { IsBlank: false, Type: ModelType.WholeNumber or ModelType.DecimalNumber } number } }:
                return Conversion.To(number.Type == ModelType.WholeNumber ? ModelValue.Of(-number.Whole) : ModelValue.Of(-number.Number), type, run);
            case CallSyntax { Arguments.Length: 0 } call when call.Name.Equals("BLANK", StringComparison.OrdinalIgnoreCase):
                return default;
            default:
                throw Binder.Wrong("DATATABLE takes values as they are written, no formulas.", syntax);
        }
    }

    static SubstituteNode SubstituteWithIndex(Binder b, CallSyntax call)
    {
        for (var i = 0; i < 4; i++)
            Required(call, i, "a table, a name, another table and a formula to sort by");
        var table = b.Table(call.Arguments[0]!);
        var name = Text(call.Arguments[1]!, "The name of the new column");
        var other = b.Table(call.Arguments[2]!);
        var keys = Keys(b, call, 3, false);
        var values = b.Over(other.Schema, out var place, () => Array.ConvertAll(keys, k => b.Scalar(k.Key)));
        return SubstituteNode.Of(b, call, table, name, other, place, [.. values.Select((v, i) => (v, keys[i].Descending))]);
    }

    static TableNode DetailRows(Binder b, CallSyntax call)
    {
        if (call.Arguments[0] is not NameSyntax { Column: { } name } || b.Program.Find(name) is not { } measure)
            throw Binder.Wrong("DETAILROWS needs a measure.", call.Arguments[0]!);
        b.Means((NameSyntax)call.Arguments[0]!, measure, 0);
        // A model of a workbook has no formulas for the rows behind a measure; what is shown then are the rows of its table.
        return new CalculateTableNode(b.Change([]), new ModelTableNode(measure.Home));
    }
}

sealed partial class Binder
{
    /// <summary>The rows of the group a formula of GROUPBY is calculated for; null elsewhere.</summary>
    public CurrentGroupNode? Group;

    /// <summary>For formulas of a summary with subtotals: which column says whether a row is one.</summary>
    public Func<ColumnStore, ScalarNode?>? Subtotals;

    public ScalarNode Subtotal(ColumnStore column, CallSyntax call) =>
        Subtotals?.Invoke(column) ?? throw Wrong("ISSUBTOTAL stands only in the formulas of a SUMMARIZE with ROLLUP, for one of its columns.", call);

    /// <summary>Refuses tables with two columns of one name.</summary>
    /// <param name="added">
    /// From which place on the columns are added to those of a table: they may not be called as one of these, whatever table that comes from
    /// (measured: ADDCOLUMNS(VALUES(Products[Color]), "Color", 1) is an error; GENERATE and GROUPBY take such names).
    /// </param>
    public Schema Distinct(Schema schema, CallSyntax call, int added = int.MaxValue)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < schema.Columns.Length; i++)
        {
            var column = schema.Columns[i];
            if (!names.Add(column.FullName) || i >= added && column.Table == null && schema.Columns.AsSpan(0, added).ToArray().Any(c => DataModel.Same(c.Name, column.Name)))
                throw Wrong($"The table that {call.Name} makes has two columns {column.FullName}.", call);
        }
        return schema;
    }

    /// <summary>A table written out in braces.</summary>
    TableNode Written(RowsSyntax written)
    {
        // Braces with nothing in them are an error only when they are calculated (measured).
        if (written.Rows.Length == 0)
            return new WrittenNode(new Schema([new ColumnInfo(null, "Value", DaxType.Blank)]), []);
        var width = written.Rows[0] is TupleSyntax first ? first.Items.Length : 1;
        var rows = new ScalarNode[written.Rows.Length][];
        var types = new DaxType[width];
        for (var r = 0; r < rows.Length; r++)
        {
            var items = written.Rows[r] is TupleSyntax tuple ? tuple.Items : [written.Rows[r]];
            if (items.Length != width)
                throw Wrong($"The row has {items.Length} values, the first {width}.", written.Rows[r]);
            rows[r] = Array.ConvertAll(items, Scalar);
            for (var c = 0; c < width; c++)
                types[c] = DaxTypes.Together(types[c], rows[r][c].Type);
        }
        for (var r = 0; r < rows.Length; r++)
        {
            for (var c = 0; c < width; c++)
                rows[r][c] = ConvertNode.To(rows[r][c], types[c]);
        }
        var columns = Enumerable.Range(0, width).Select(c => new ColumnInfo(null, width == 1 ? "Value" : $"Value{c + 1}", types[c]));
        return new WrittenNode(new Schema([.. columns]), rows);
    }

    /// <summary>
    /// A table of one column where a function asks for a column: the values of one that is named, a table that a formula makes, or the values for
    /// which a condition holds. A column that is named stands for its values under the rows at hand, as in CALCULATETABLE(VALUES(…)) (measured:
    /// for the colors FIRSTNONBLANK(Products[Product], 1) is the first product of each, FIRSTNONBLANK(VALUES(Products[Product]), 1) that of all).
    /// </summary>
    public TableNode ColumnTable(Syntax syntax, string function)
    {
        if (syntax is NameSyntax { Column: not null })
        {
            var values = new ValuesNode(Column(syntax, function), Reach.Seen);
            return Transition() is null ? values : new CalculateTableNode(Change([]), values);
        }
        if (!GivesTable(syntax))
        {
            var condition = Condition(syntax, out var columns);
            return new ConditionTableNode(columns[0], condition);
        }
        var table = Table(syntax);
        return table.Schema.Columns.Length == 1 ? table : throw Wrong($"{function} needs a table of one column.", syntax);
    }
}

/// <summary>The values of a column for which a condition holds, as a table.</summary>
sealed class ConditionTableNode : TableNode
{
    readonly ColumnStore column;
    readonly ConditionArgument condition;

    public ConditionTableNode(ColumnStore column, ConditionArgument condition) : base(new Schema([ColumnInfo.Of(column)])) => (this.column, this.condition) = (column, Uses(condition));

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var parts = new ContextParts();
        condition.AddTo(parts, frame, filters);
        var codes = ((CodesFilter)parts.Added[0]).Codes.Codes;
        return new TableValue(codes.Length, [new CodeVector(column, codes)], []);
    }
}

/// <summary>Keys by which rows are sorted.</summary>
sealed class Sorting
{
    readonly ModelValue[][] keys;
    readonly bool[] descending;
    readonly Collation collation;

    /// <summary>For a key that has numbers of one type what stands for them, which is compared more quickly; null for others.</summary>
    readonly double[]?[] numbers;

    /// <param name="keys">For each key the values of the rows.</param>
    public Sorting(ModelValue[][] keys, bool[] descending, Collation collation) =>
        (this.keys, this.descending, this.collation, numbers) = (keys, descending, collation, Array.ConvertAll(keys, Numbers));

    static double[]? Numbers(ModelValue[] values)
    {
        const long Exact = 1L << 53;
        var kind = Array.Find(values, v => !v.IsBlank).Kind;
        var whole = kind is ModelValue.WholeKind or ModelValue.MoneyKind;
        if (!whole && kind is not (ModelValue.DecimalKind or ModelValue.DateKind))
            return null;
        var numbers = new double[values.Length];
        for (var i = 0; i < numbers.Length; i++)
        {
            ref readonly var value = ref values[i];
            // A blank stands before zero and behind all that is less.
            if (value.IsBlank)
                numbers[i] = whole ? -0.5 : -double.Epsilon;
            else if (value.Kind != kind || (whole ? value.Whole is > Exact or < -Exact : double.IsNaN(value.Number)))
                return null;
            else
                numbers[i] = whole ? value.Whole : value.Number;
        }
        return numbers;
    }

    /// <summary>Which of two rows comes first: below zero the first, zero where they are the same in all keys.</summary>
    public int Compare(int a, int b)
    {
        for (var i = 0; i < keys.Length; i++)
        {
            var by = numbers[i] is { } own ? own[a].CompareTo(own[b]) : collation.Compare(keys[i][a], keys[i][b]);
            if (by != 0)
                return descending[i] ? -by : by;
        }
        return 0;
    }

    /// <summary>Some rows that stand one after the other in their order; those that are the same in all keys stay as they were.</summary>
    public int[] Order(int from, int count)
    {
        var order = new int[count];
        for (var i = 0; i < count; i++)
            order[i] = from + i;
        if (keys.Length > 0)
            Array.Sort(order, (a, b) => Compare(a, b) is var by && by != 0 ? by : a.CompareTo(b));
        return order;
    }

    /// <summary>The first of some rows in their order, with all that are the same as the last of them.</summary>
    /// <param name="most">How many; with less than none there is none.</param>
    public int[] First(int from, int count, long most)
    {
        if (most <= 0 || count == 0)
            return [];
        if (most >= count || keys.Length == 0)
            return [.. Enumerable.Range(from, (int)Math.Min(most, count))];
        var last = (int)most;
        if (most > count / 4)
        {
            var order = Order(from, count);
            while (last < count && Compare(order[most - 1], order[last]) == 0)
                last++;
            return order[..last];
        }
        // Few of many: each row is only looked at whether it comes before the last of the best so far.
        var (best, there) = (new int[last], 0);
        for (var row = from; row < from + count; row++)
        {
            if (there == best.Length && Compare(row, best[^1]) >= 0)
                continue;
            var (low, high) = (0, there);
            while (low < high)
            {
                var middle = (low + high) / 2;
                if (Compare(row, best[middle]) < 0)
                    high = middle;
                else
                    low = middle + 1;
            }
            if (there < best.Length)
                there++;
            Array.Copy(best, low, best, low + 1, there - low - 1);
            best[low] = row;
        }
        // Those that are the same as the last and stand before it are among the best.
        List<int>? same = null;
        for (var row = best[^1] + 1; row < from + count; row++)
        {
            if (Compare(row, best[^1]) == 0)
                (same ??= []).Add(row);
        }
        return same == null ? best : [.. best, .. same];
    }
}

/// <summary>TOPN: the first rows of a table in the order of some keys, with all that are the same as the last of them.</summary>
sealed class TopNNode : TableNode
{
    readonly ScalarNode count;
    readonly TableNode table;
    readonly int place;
    readonly ScalarNode[] keys;
    readonly bool[] descending;
    readonly ColumnSet? asked;

    /// <summary>What says which rows are taken: the keys and the number.</summary>
    readonly PartsNode choice;

    public TopNNode(ScalarNode count, TableNode table, int place, (ScalarNode Value, bool Descending)[] keys, ColumnSet? asked) : base(table.Schema)
    {
        (this.count, this.table, this.place, this.asked) = (count, table, place, asked);
        (this.keys, descending) = (Array.ConvertAll(keys, k => k.Value), Array.ConvertAll(keys, k => k.Descending));
        choice = new PartsNode([.. this.keys, count]);
        foreach (var value in this.keys)
            Uses(value);
        this.WithoutRow(place, table);
        Uses(table);
        Uses(count);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var most = count.Evaluate(frame, filters).Whole;
        var rows = table.Evaluate(frame, filters);
        if (most <= 0 || rows.Count == 0)
            return rows.Take([]);
        if (rows.Count <= most)
            return rows;
        var block = RowBlock.Over(frame, filters, place, rows);
        return rows.Take(new Sorting(Array.ConvertAll(keys, k => k.Values(block)), descending, frame.Run.Collation).First(0, rows.Count, most));
    }

    public override BlockTable All(Block block)
    {
        if (!block.Varies(this) || choice.Changes)
            return base.All(block);
        var all = table.All(block);
        if (choice.Selects && all.Count > 1)
            return base.All(block);
        var some = all.Fewer(block, choice, out all, out var of);
        var (most, kept, starts) = (count.Values(some), new List<int>(), new int[some.Count + 1]);
        foreach (var (from, to, elements, rows) in all.Pieces())
        {
            block.Frame.Run.Step();
            // Where all rows of every element are taken nothing is sorted.
            Sorting? sorting = null;
            var at = 0;
            for (var i = from; i < to; i++)
            {
                var own = all.RowsOf(all.Of[i]);
                if (most[i].Whole >= own)
                    kept.AddRange(rows.AsSpan(at, own));
                else if (most[i].Whole > 0)
                {
                    if (sorting == null)
                    {
                        var part = some.Over(place, all.Table, elements, rows);
                        sorting = new Sorting(Array.ConvertAll(keys, k => k.Values(part)), descending, block.Frame.Run.Collation);
                    }
                    foreach (var row in sorting.First(at, own, most[i].Whole))
                        kept.Add(rows[row]);
                }
                at += own;
                starts[i + 1] = block.Fits(kept.Count);
            }
        }
        return new BlockTable(all.Table.Take([.. kept]), starts, of ?? [.. Enumerable.Range(0, block.Count)]);
    }

    public override ColumnSet? Chosen(Frame frame, FilterContext filters) => asked == null ? null : table.Chosen(frame, filters)?.And(asked);

    public override Origin? From(Origins all)
    {
        var rows = all.Of(table);
        return rows is not { IsBlank: false } ? rows : Origins.Open([rows, all.Of(count), .. keys.Select(k => all.Over(place, rows, k))]) is { } origin ? origin with { IsWithin = rows.IsWithin } : null;
    }
}

/// <summary>
/// SAMPLE: rows spread evenly over a table in the order of some keys, the first and the last among them (measured: of 1,097 dates four are the first,
/// the 366th, the 732nd and the last, which is each place to the nearest). Rows that are the same in all keys stand in their order, where the first
/// key descends in the reverse.
/// </summary>
sealed class SampleNode : TableNode
{
    readonly ScalarNode count;
    readonly TableNode table;
    readonly int place;
    readonly (ScalarNode Value, bool Descending)[] keys;

    public SampleNode(ScalarNode count, TableNode table, int place, (ScalarNode Value, bool Descending)[] keys) : base(table.Schema)
    {
        (this.count, this.table, this.place, this.keys) = (count, table, place, keys);
        foreach (var (value, _) in keys)
            Uses(value);
        this.WithoutRow(place, table);
        Uses(table);
        Uses(count);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var most = count.Evaluate(frame, filters).Whole;
        var rows = table.Evaluate(frame, filters);
        if (most <= 0)
            return rows.Take([]);
        if (rows.Count <= most)
            return rows;
        var block = RowBlock.Over(frame, filters, place, rows);
        var (values, back) = (Array.ConvertAll(keys, k => k.Value.Values(block)), keys.Length > 0 && keys[0].Descending);
        var order = new Sorting(values, Array.ConvertAll(keys, k => k.Descending != back), frame.Run.Collation).Order(0, rows.Count);
        if (back)
            Array.Reverse(order);
        var taken = new int[(int)most];
        for (var i = 0; i < taken.Length; i++)
            taken[i] = order[taken.Length == 1 ? 0 : (int)((2L * i * (order.Length - 1) + taken.Length - 1) / (2L * (taken.Length - 1)))];
        return rows.Take(taken);
    }
}

/// <summary>RANKX: the place of a value among those a formula has for the rows of a table.</summary>
sealed class RankXNode : ScalarNode
{
    readonly TableNode table;
    readonly int place;
    readonly ScalarNode each, value;
    readonly bool ascending, dense;

    public RankXNode(TableNode table, int place, ScalarNode each, ScalarNode value, bool ascending, bool dense) : base(DaxType.Whole)
    {
        (this.table, this.place, this.each, this.value, this.ascending, this.dense) = (table, place, Uses(each), value, ascending, dense);
        this.WithoutRow(place, table);
        Uses(table);
        Uses(value);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters) => Rank(Sorted(frame, filters), value.Evaluate(frame, filters), frame.Run);

    ModelValue[] Sorted(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        return Sorted(each.Values(RowBlock.Over(frame, filters, place, rows)), frame.Run.Collation);
    }

    /// <summary>The values in their order, for dense ranks each once; a blank counts as zero.</summary>
    ModelValue[] Sorted(ModelValue[] values, Collation collation)
    {
        Array.Sort(values, (a, b) => Order(a, b, collation));
        if (!dense)
            return values;
        var (different, count) = (new ModelValue[values.Length], 0);
        foreach (var one in values)
        {
            if (count == 0 || Order(different[count - 1], one, collation) != 0)
                different[count++] = one;
        }
        return different[..count];
    }

    static int Order(in ModelValue a, in ModelValue b, Collation collation) =>
        Comparison.Holds(Operator.Less, a, b, collation) ? -1 : Comparison.Holds(Operator.Greater, a, b, collation) ? 1 : 0;

    ModelValue Rank(ModelValue[] sorted, in ModelValue sought, Run run)
    {
        // How many values are before the one sought: from below or from above.
        var (low, high) = (0, sorted.Length);
        while (low < high)
        {
            var middle = (low + high) / 2;
            var order = Order(sorted[middle], sought, run.Collation);
            if (ascending ? order < 0 : order <= 0)
                low = middle + 1;
            else
                high = middle;
        }
        return ModelValue.Of(ascending ? low + 1L : sorted.Length - low + 1L);
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || each.Changes)
        {
            base.Fill(block, values);
            return;
        }
        var all = table.All(block);
        if (each.Selects && all.Count > 1)
        {
            // ALLSELECTED looks at the rows of one table alone.
            base.Fill(block, values);
            return;
        }
        value.Fill(block, values);
        var run = block.Frame.Run;
        if (!block.Varies(each))
        {
            // Each table is sorted once, for all elements that have it.
            var (every, sorted) = (all.Common(block, place, each), new ModelValue[]?[all.Count]);
            for (var i = 0; i < block.Count; i++)
            {
                var own = all.Of[i];
                values[i] = Rank(sorted[own] ??= Sorted(every.AsSpan(all.StartOf(own), all.RowsOf(own)).ToArray(), run.Collation), values[i], run);
            }
            return;
        }
        // Elements that have the same table and the same values for its rows look into one list.
        var some = all.Fewer(block, each, out all, out var of);
        int[] starts = [], places = [];
        if (of != null)
            (starts, places) = Tuples.Sorted(of, some.Count);
        foreach (var (from, to, _, _, every) in all.Values(some, place, each))
        {
            var at = 0;
            for (var i = from; i < to; i++)
            {
                var count = all.RowsOf(all.Of[i]);
                var sorted = Sorted(every.AsSpan(at, count).ToArray(), run.Collation);
                at += count;
                if (of == null)
                {
                    values[i] = Rank(sorted, values[i], run);
                    continue;
                }
                foreach (var element in places.AsSpan(starts[i]..starts[i + 1]))
                    values[element] = Rank(sorted, values[element], run);
            }
        }
    }
}

/// <summary>CONCATENATEX: texts of all rows of a table joined.</summary>
sealed class ConcatenateXNode : ScalarNode
{
    readonly TableNode table;
    readonly int place;
    readonly ScalarNode value;
    readonly ScalarNode? delimiter;
    readonly (ScalarNode Value, bool Descending)[] keys;

    public ConcatenateXNode(TableNode table, int place, ScalarNode value, ScalarNode? delimiter, (ScalarNode Value, bool Descending)[] keys) : base(DaxType.Text)
    {
        (this.table, this.place, this.value, this.delimiter, this.keys) = (table, place, value, delimiter, keys);
        formulas = Uses(new PartsNode([value, .. keys.Select(k => k.Value)]));
        this.WithoutRow(place, table);
        Uses(table);
        Uses(delimiter);
    }

    /// <summary>What is calculated for each row.</summary>
    readonly PartsNode formulas;

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        if (rows.Count == 0)
            return default;
        var block = RowBlock.Over(frame, filters, place, rows);
        var texts = value.Values(block);
        var order = new Sorting(Array.ConvertAll(keys, k => k.Value.Values(block)), Array.ConvertAll(keys, k => k.Descending), frame.Run.Collation).Order(0, rows.Count);
        var between = delimiter?.Evaluate(frame, filters).Text ?? "";
        return ModelValue.Of(string.Join(between, order.Select(row => texts[row].Text)));
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || formulas.Changes || delimiter != null && block.Varies(delimiter))
        {
            base.Fill(block, values);
            return;
        }
        var all = table.All(block);
        if (formulas.Selects && all.Count > 1)
        {
            base.Fill(block, values);
            return;
        }
        var between = delimiter?.Evaluate(block.Frame, block.Filters).Text ?? "";
        var some = all.Fewer(block, formulas, out all, out var of);
        var own = of == null ? values : new ModelValue[some.Count];
        foreach (var (from, to, elements, rows) in all.Pieces())
        {
            block.Frame.Run.Step();
            var part = some.Over(place, all.Table, elements, rows);
            var texts = value.Values(part);
            var sorting = new Sorting(Array.ConvertAll(keys, k => k.Value.Values(part)), Array.ConvertAll(keys, k => k.Descending), block.Frame.Run.Collation);
            var at = 0;
            for (var i = from; i < to; i++)
            {
                var count = all.RowsOf(all.Of[i]);
                own[i] = count == 0 ? default : ModelValue.Of(string.Join(between, sorting.Order(at, count).Select(row => texts[row].Text)));
                at += count;
            }
        }
        for (var i = 0; of != null && i < of.Length; i++)
            values[i] = own[of[i]];
    }
}

/// <summary>
/// ISONORAFTER and ISAFTER: whether a row comes at or behind another in an order of several values, the first that differs telling. A blank stands
/// before zero (measured).
/// </summary>
sealed class AfterNode : ScalarNode
{
    readonly (ScalarNode Value, ScalarNode Start, bool Descending)[] keys;
    readonly bool same;

    AfterNode((ScalarNode, ScalarNode, bool)[] keys, bool same) : base(DaxType.Logical)
    {
        (this.keys, this.same) = (keys, same);
        foreach (var (value, start, _) in keys)
        {
            Uses(value);
            Uses(start);
        }
    }

    public static AfterNode Of(Binder b, CallSyntax call, bool same, Func<Binder, Syntax, bool> ascending)
    {
        var keys = new List<(ScalarNode, ScalarNode, bool)>();
        for (var i = 0; i < call.Arguments.Length;)
        {
            if (i + 1 >= call.Arguments.Length || call.Arguments[i] is not { } value || call.Arguments[i + 1] is not { } start)
                throw new DaxException(DaxError.Meaning, $"{call.Name} takes a value, where the order starts and perhaps ASC or DESC, one after the other.", call.Start, call.Length);
            var (one, other) = (b.Scalar(value), b.Scalar(start));
            if (!Comparison.Fits(one.Type, other.Type))
                throw Binder.Wrong($"A {other.Type.Called()} is no place in an order of values of the type {one.Type.Called()}.", start);
            i += 2;
            var descending = false;
            if (i < call.Arguments.Length && (call.Arguments[i] == null || b.Word(call.Arguments[i]) is "ASC" or "DESC"))
                descending = call.Arguments[i++] is { } order && !ascending(b, order);
            keys.Add((one, other, descending));
        }
        return new AfterNode([.. keys], same);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        foreach (var (value, start, descending) in keys)
        {
            var by = frame.Run.Collation.Compare(value.Evaluate(frame, filters), start.Evaluate(frame, filters));
            if (by != 0)
                return ModelValue.Of(descending ? by < 0 : by > 0);
        }
        return ModelValue.Of(same);
    }
}

/// <summary>
/// FIRSTNONBLANK and LASTNONBLANK: the first value of a column, in its order, for which a formula gives something. A blank among the values is none
/// (measured: FIRSTNONBLANK(Products[Color], 1) is "Black" where a product has no color).
/// </summary>
sealed class NonBlankNode : TableNode
{
    readonly TableNode table;
    readonly int place;
    readonly ScalarNode value;
    readonly bool last;

    public NonBlankNode(TableNode table, int place, ScalarNode value, bool last) : base(table.Schema)
    {
        (this.table, this.place, this.value, this.last) = (table, place, Uses(value), last);
        this.WithoutRow(place, table);
        Uses(table);
    }

    public DaxType Type => value.Type;
    public string Format => value.Format;

    public override TableValue Evaluate(Frame frame, FilterContext filters) => Evaluate(frame, filters, out _);

    public TableValue Evaluate(Frame frame, FilterContext filters, out ModelValue found)
    {
        var rows = table.Evaluate(frame, filters);
        var values = value.Values(RowBlock.Over(frame, filters, place, rows));
        var best = Best(rows.Columns[0], null, values, 0, rows.Count, frame.Run.Collation);
        found = best < 0 ? default : values[best];
        return rows.Take(best < 0 ? [] : [best]);
    }

    /// <summary>Which of some rows is the first, or the last, that has a value; below zero for none.</summary>
    /// <param name="places">Where they stand in the column; null for as many in their order.</param>
    int Best(Vector column, int[]? places, ModelValue[] values, int from, int count, Collation collation)
    {
        var best = -1;
        var ranks = column.Source?.Ranks;
        for (var row = from; row < from + count; row++)
        {
            if (values[row].IsBlank)
                continue;
            var at = places == null ? row : places[row];
            if (column[at].IsBlank)
                continue;
            var than = best < 0 || places == null ? best : places[best];
            if (best < 0 || (ranks != null ? ranks[column.Code(at)].CompareTo(ranks[column.Code(than)]) : collation.Compare(column[at], column[than])) is var order && (last ? order > 0 : order < 0))
                best = row;
        }
        return best;
    }

    public override BlockTable All(Block block) => Found(block, null) ?? base.All(block);

    /// <summary>The tables for all elements; null where each has to be made by itself.</summary>
    /// <param name="found">Takes for each of the tables what the formula gives for its row.</param>
    public BlockTable? Found(Block block, List<ModelValue>? found)
    {
        if (!block.Varies(this) || value.Changes)
            return null;
        var all = table.All(block);
        // ALLSELECTED looks at the rows of one table alone.
        if (value.Selects && all.Count > 1)
            return null;
        var some = all.Fewer(block, value, out all, out var of);
        var (kept, starts) = (new List<int>(), new int[some.Count + 1]);
        foreach (var (from, to, _, rows, values) in all.Values(some, place, value))
        {
            var at = 0;
            for (var i = from; i < to; i++)
            {
                var count = all.RowsOf(all.Of[i]);
                var best = Best(all.Table.Columns[0], rows, values, at, count, block.Frame.Run.Collation);
                found?.Add(best < 0 ? default : values[best]);
                if (best >= 0)
                    kept.Add(rows[best]);
                starts[i + 1] = kept.Count;
                at += count;
            }
        }
        return new BlockTable(all.Table.Take([.. kept]), starts, of ?? [.. Enumerable.Range(0, block.Count)]);
    }

    public override Origin? From(Origins all)
    {
        var rows = all.Of(table);
        var given = all.Over(place, rows, value);
        return (all.Least(rows, given) ?? Origins.Open(rows, given)) is { } origin ? origin with { IsWithin = rows is { IsWithin: true } } : null;
    }
}

/// <summary>FIRSTNONBLANKVALUE and LASTNONBLANKVALUE: what the formula gives there.</summary>
sealed class NonBlankValueNode : ScalarNode
{
    readonly NonBlankNode table;

    public NonBlankValueNode(NonBlankNode table) : base(table.Type) => (this.table, Format) = (Uses(table), table.Format);

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        table.Evaluate(frame, filters, out var found);
        return found;
    }

    public override void Fill(Block block, ModelValue[] values)
    {
        var found = new List<ModelValue>();
        if (table.Found(block, found) is not { } all)
        {
            base.Fill(block, values);
            return;
        }
        for (var i = 0; i < block.Count; i++)
            values[i] = found[all.Of[i]];
    }

    public override Origin? From(Origins all) => all.Of(table) is { } rows ? rows with { IsWithin = false } : null;
}

/// <summary>ISEMPTY.</summary>
sealed class IsEmptyNode : ScalarNode
{
    readonly TableNode table;

    public IsEmptyNode(TableNode table) : base(DaxType.Logical) => this.table = Uses(table);

    public override ModelValue Evaluate(Frame frame, FilterContext filters) =>
        ModelValue.Of((table is ModelTableNode { CountsBlank: false } whole ? filters.Visible(whole.Table).Count : table.Evaluate(frame, filters).Count) == 0);

    public override void Fill(Block block, ModelValue[] values)
    {
        if (!block.Varies(this) || CountRowsNode.Counts(table, block) is not { } counts)
        {
            base.Fill(block, values);
            return;
        }
        for (var i = 0; i < counts.Length; i++)
            values[i] = ModelValue.Of(counts[i] == 0);
    }

    public override Origin? From(Origins all) => all.Of(table) is { } rows ? rows with { Without = rows.IsBlank ? ModelValue.Of(true) : (ModelValue?)null, IsWithin = false } : null;
}

/// <summary>CONTAINS: whether a row of a table has given values in some columns, those of tables its rows belong to among them.</summary>
sealed class ContainsNode : ScalarNode
{
    readonly TableNode table;
    readonly (int Column, ColumnStore? Source, int Part, ScalarNode Value)[] pairs;

    public ContainsNode(TableNode table, (int, ColumnStore?, int, ScalarNode)[] pairs) : base(DaxType.Logical)
    {
        (this.table, this.pairs) = (Uses(table), pairs);
        foreach (var (_, _, _, value) in pairs)
            Uses(value);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var rows = table.Evaluate(frame, filters);
        var (sought, vectors, codes) = (new ModelValue[pairs.Length], new Vector[pairs.Length], new int[pairs.Length]);
        for (var i = 0; i < pairs.Length; i++)
        {
            sought[i] = pairs[i].Value.Evaluate(frame, filters);
            vectors[i] = Summary.Vector(rows, pairs[i].Column, pairs[i].Source, pairs[i].Part);
            // Of a column of the model the value is looked up once.
            codes[i] = -1;
            if (vectors[i].Source is { } source && (sought[i].IsBlank || DaxTypes.Of(sought[i]) == source.Type) && (codes[i] = source.Find(sought[i])) < 0)
                return ModelValue.Of(false);
        }
        for (var row = 0; row < rows.Count; row++)
        {
            var fits = true;
            for (var i = 0; i < sought.Length && fits; i++)
                fits = codes[i] >= 0 ? vectors[i].Code(row) == codes[i] : Comparison.Identical(sought[i], vectors[i][row], frame.Run.Collation);
            if (fits)
                return ModelValue.Of(true);
        }
        return ModelValue.Of(false);
    }
}

/// <summary>
/// NATURALINNERJOIN and NATURALLEFTOUTERJOIN. Rows of tables of the model belong together over the relationships: where both belong to the same row of
/// a table, which may be one of the two or one further up (measured: Returns and Budget over the category of the product and that of the plan). All
/// other columns do where they come from the same column of the model or, if formulas made them, have the same name; such a column is there once.
/// </summary>
sealed class NaturalJoinNode : TableNode
{
    readonly TableNode left, right;

    /// <summary>The tables of the model over which rows belong together: the part of the left table, that of the right one, and where they meet.</summary>
    readonly (int Left, int Right, TableStore Table)[] common;

    readonly (int Left, int Right)[] shared;

    /// <summary>
    /// Columns that one table has by themselves and that the rows of the other belong to: which part of the other that is, and the column's place
    /// (measured: Sales joined with the colors of a SUMMARIZE goes by the color of each sale's product).
    /// </summary>
    readonly (int Part, ColumnStore Column, int Own)[] fromLeft, fromRight;

    /// <summary>The columns of the result, those of the right table counted behind those of the left.</summary>
    readonly int[] columns;
    readonly bool outer;

    NaturalJoinNode(Schema schema, TableNode left, TableNode right, (int, int, TableStore)[] common, (int, int)[] shared, (int, ColumnStore, int)[] fromLeft, (int, ColumnStore, int)[] fromRight,
        int[] columns, bool outer) : base(schema) =>
        (this.left, this.right, this.common, this.shared, this.fromLeft, this.fromRight, this.columns, this.outer) = (Uses(left), Uses(right), common, shared, fromLeft, fromRight, columns, outer);

    public static NaturalJoinNode Of(Binder b, CallSyntax call, bool outer)
    {
        var (left, right) = (b.Table(call.Arguments[0]!), b.Table(call.Arguments[1]!));
        var (one, other) = (left.Schema, right.Schema);
        var common = new List<(int, int, TableStore)>();
        var rightFirst = false;
        for (var l = 0; l < one.Parts.Length; l++)
        {
            var above = b.Store.Expand(one.Parts[l]);
            for (var r = 0; r < other.Parts.Length; r++)
            {
                var both = Array.FindAll(above.Tables, b.Store.Expand(other.Parts[r]).Reaches);
                // Of tables that belong to one another the nearest says all.
                foreach (var table in both)
                {
                    if (!Array.Exists(both, t => t != table && b.Store.Expand(t).Reaches(table)))
                        common.Add((l, r, table));
                }
                rightFirst |= above.Reaches(other.Parts[r]) && one.Parts[l] != other.Parts[r];
            }
        }
        var (shared, dropped) = (new List<(int, int)>(), new HashSet<int>());
        for (var r = 0; r < other.Columns.Length; r++)
        {
            var column = other.Columns[r];
            var l = Array.FindIndex(one.Columns, c => ReferenceEquals(c.Source, column.Source) && (column.Source != null || DataModel.Same(c.Name, column.Name)));
            if (l < 0)
                continue;
            // Columns of rows that belong together anyway need no comparison.
            if (one.Columns[l].Part < 0 || column.Part < 0)
                shared.Add((l, r));
            dropped.Add(one.Columns.Length + r);
        }
        var fromLeft = Reached(b, one, other, i => dropped.Contains(one.Columns.Length + i));
        var fromRight = Reached(b, other, one, i => shared.Exists(s => s.Item1 == i));
        if (common.Count == 0 && shared.Count == 0 && fromLeft.Length == 0 && fromRight.Length == 0)
            throw new DaxException(DaxError.Meaning, "The two tables have no column in common, and no relationship leads from both to one table.");
        // The table whose rows the other's belong to comes first, whatever their order in the call (measured).
        var all = Enumerable.Range(0, one.Columns.Length + other.Columns.Length).Where(c => !dropped.Contains(c));
        if (rightFirst)
            all = all.OrderBy(c => c < one.Columns.Length);
        else if (fromLeft.Length > 0)
            all = all.OrderBy(c => !Array.Exists(fromLeft, f => f.Own == c - one.Columns.Length));
        int[] columns = [.. all];
        var schema = new Schema([.. columns.Select(c => (c < one.Columns.Length ? one.Columns[c] : other.Columns[c - one.Columns.Length]) with { Part = -1 })]);
        return new NaturalJoinNode(b.Distinct(schema, call), left, right, [.. common], [.. shared], fromLeft, fromRight, columns, outer);
    }

    /// <summary>The columns of a table that stand by themselves and come from one that rows of another table belong to.</summary>
    static (int Part, ColumnStore Column, int Own)[] Reached(Binder b, Schema from, Schema table, Func<int, bool> isShared)
    {
        var found = new List<(int, ColumnStore, int)>();
        for (var i = 0; i < table.Columns.Length; i++)
        {
            if (table.Columns[i] is not { Part: < 0, Source: { } source } || isShared(i))
                continue;
            var part = Array.FindIndex(from.Parts, p => b.Store.Expand(p).Reaches(source.Table));
            if (part >= 0)
                found.Add((part, source, i));
        }
        return [.. found];
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var (one, other) = (left.Evaluate(frame, filters), right.Evaluate(frame, filters));
        var known = new Dictionary<ModelValue[], List<int>>(new RowComparer(frame.Run.Collation));
        var keys = Keys(other, [.. common.Select(c => (c.Right, c.Table))], [.. shared.Select(s => s.Right), .. fromLeft.Select(f => f.Own)], fromRight);
        for (var row = 0; row < other.Count; row++)
        {
            if (keys[row] is not { } key)
                continue;
            if (!known.TryGetValue(key, out var rows))
                known[key] = rows = [];
            rows.Add(row);
        }
        keys = Keys(one, [.. common.Select(c => (c.Left, c.Table))], [.. shared.Select(s => s.Left)], fromLeft, [.. fromRight.Select(f => f.Own)]);
        var (first, second) = (new List<int>(), new List<int>());
        for (var row = 0; row < one.Count; row++)
        {
            if (keys[row] is { } key && known.TryGetValue(key, out var rows))
            {
                foreach (var match in rows)
                {
                    first.Add(row);
                    second.Add(match);
                }
            }
            else if (outer)
            {
                first.Add(row);
                second.Add(-1);
            }
            frame.Run.Fits(first.Count);
        }
        int[] places = [.. first];
        var taken = one.Take(places);
        return new TableValue(places.Length, Array.ConvertAll(columns, c => c < one.Columns.Length ? taken.Columns[c] : Other(other.Columns[c - one.Columns.Length], second)), []);
    }

    /// <summary>What the rows of a table are joined by; null for one that belongs to none of a common table.</summary>
    static ModelValue[]?[] Keys(TableValue rows, (int Part, TableStore Table)[] common, int[] shared, (int Part, ColumnStore Column, int Own)[] reached, params int[] last)
    {
        var readers = Array.ConvertAll(common, c => rows.Parts[c.Part].Expansion is var own && own.Reaches(c.Table) ? new CodeReader(own, c.Table) : null);
        var others = Array.ConvertAll(reached, r => rows.Parts[r.Part].Expansion is var own && own.Reaches(r.Column.Table) ? new CodeReader(own, r.Column) : null);
        var keys = new ModelValue[]?[rows.Count];
        for (var row = 0; row < keys.Length; row++)
        {
            var key = new ModelValue[common.Length + shared.Length + reached.Length + last.Length];
            var there = true;
            for (var i = 0; i < common.Length && there; i++)
            {
                var at = readers[i]?[rows.Parts[common[i].Part][row]] ?? common[i].Table.Rows;
                there = at < common[i].Table.Rows;
                key[i] = ModelValue.Of((long)at);
            }
            var at2 = common.Length;
            foreach (var column in shared)
                key[at2++] = Comparison.Plain(rows.Columns[column][row]);
            for (var i = 0; i < reached.Length; i++)
                key[at2++] = Comparison.Plain(reached[i].Column.Values[others[i]?[rows.Parts[reached[i].Part][row]] ?? 0]);
            foreach (var column in last)
                key[at2++] = Comparison.Plain(rows.Columns[column][row]);
            keys[row] = there ? key : null;
        }
        return keys;
    }

    /// <summary>A column of the right table for the rows it goes with; blank where there is none.</summary>
    static Vector Other(Vector vector, List<int> rows)
    {
        if (vector.Source is { } source)
        {
            var codes = new int[rows.Count];
            for (var row = 0; row < codes.Length; row++)
                codes[row] = rows[row] < 0 ? 0 : vector.Code(rows[row]);
            return new CodeVector(source, codes);
        }
        var values = new ModelValue[rows.Count];
        for (var row = 0; row < values.Length; row++)
            values[row] = rows[row] < 0 ? default : vector[rows[row]];
        return new ValueVector(values);
    }
}

/// <summary>GENERATESERIES: numbers or dates from one to another in steps.</summary>
sealed class SeriesNode : TableNode
{
    readonly ScalarNode[] parts;
    readonly DaxType type;

    public SeriesNode(ScalarNode[] parts, DaxType type) : base(new Schema([new ColumnInfo(null, "Value", type)]))
    {
        (this.parts, this.type) = (parts, type);
        foreach (var part in parts)
            Uses(part);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var numbers = Array.ConvertAll(parts, p => p.Evaluate(frame, filters));
        var step = numbers.Length > 2 ? numbers[2].Number : 1;
        if (!(step > 0))
            throw Placed(new DaxException(DaxError.Value, "The step of GENERATESERIES is more than zero."));
        var (from, to) = (numbers[0].Number, numbers[1].Number);
        var count = to < from ? 0 : Math.Floor((to - from) / step + 1e-9) + 1;
        if (!(count < int.MaxValue))
            throw new DaxException(DaxError.Limit, "The series has too many values.");
        var values = new ModelValue[frame.Run.Fits((long)count)];
        for (var i = 0; i < values.Length; i++)
            values[i] = Conversion.To(ModelValue.Of(from + i * step), type, frame.Run);
        return new TableValue(values.Length, [new ValueVector(values)], []);
    }
}

/// <summary>SUBSTITUTEWITHINDEX: the columns two tables share are taken out of the first, and the place of their row in the second put in.</summary>
sealed class SubstituteNode : TableNode
{
    readonly TableNode table, other;
    readonly int place;
    readonly (ScalarNode Value, bool Descending)[] keys;
    readonly (int Own, int Other)[] shared;
    readonly int[] rest;

    SubstituteNode(Schema schema, TableNode table, TableNode other, int place, (ScalarNode, bool)[] keys, (int, int)[] shared, int[] rest) : base(schema)
    {
        (this.table, this.other, this.place, this.keys, this.shared, this.rest) = (table, other, place, keys, shared, rest);
        foreach (var (value, _) in keys)
            Uses(value);
        this.WithoutRow(place, other);
        Uses(table);
        Uses(other);
    }

    public static SubstituteNode Of(Binder b, CallSyntax call, TableNode table, string name, TableNode other, int place, (ScalarNode, bool)[] keys)
    {
        var shared = new List<(int, int)>();
        for (var i = 0; i < other.Schema.Columns.Length; i++)
        {
            var column = other.Schema.Columns[i];
            var own = Array.FindIndex(table.Schema.Columns, c => column.Source != null ? ReferenceEquals(c.Source, column.Source) : c.Source == null && DataModel.Same(c.FullName, column.FullName));
            if (own >= 0)
                shared.Add((own, i));
        }
        if (shared.Count == 0)
            throw new DaxException(DaxError.Meaning, "The two tables have no column in common.");
        var rest = Enumerable.Range(0, table.Schema.Columns.Length).Where(i => !shared.Exists(s => s.Item1 == i)).ToArray();
        var columns = rest.Select(r => table.Schema.Columns[r] with { Part = -1 }).Append(new ColumnInfo(null, name, DaxType.Whole));
        return new SubstituteNode(b.Distinct(new Schema([.. columns]), call), table, other, place, keys, [.. shared], rest);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var (rows, others) = (table.Evaluate(frame, filters), other.Evaluate(frame, filters));
        var block = RowBlock.Over(frame, filters, place, others);
        var order = new Sorting(Array.ConvertAll(keys, k => k.Value.Values(block)), Array.ConvertAll(keys, k => k.Descending), frame.Run.Collation).Order(0, others.Count);
        var known = new Dictionary<ModelValue[], int>(new RowComparer(frame.Run.Collation));
        for (var i = 0; i < order.Length; i++)
            known.TryAdd(Array.ConvertAll(shared, s => Comparison.Plain(others.Columns[s.Other][order[i]])), i);
        var (kept, index) = (new List<int>(), new List<ModelValue>());
        for (var row = 0; row < rows.Count; row++)
        {
            if (known.TryGetValue(Array.ConvertAll(shared, s => Comparison.Plain(rows.Columns[s.Own][row])), out var at))
            {
                kept.Add(row);
                index.Add(ModelValue.Of((long)at));
            }
        }
        var taken = rows.Take([.. kept]);
        return new TableValue(kept.Count, [.. rest.Select(r => taken.Columns[r]), new ValueVector([.. index])], []);
    }
}
