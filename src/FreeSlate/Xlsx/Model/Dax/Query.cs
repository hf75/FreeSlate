namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>A query: what it defines, and the tables it asks for one after the other.</summary>
sealed class Query
{
    readonly DaxOptions options;
    Run run;
    Program program;

    /// <summary>What all of the query is calculated under.</summary>
    FilterContext context = null!;

    /// <summary>Whether the query is only looked at: then no column it defines is calculated.</summary>
    bool isLookedAt;

    Query(ModelStore store, DaxOptions options, bool defines) => (this.options, run, program) = (options, new Run(store, options), defines ? new Program(store) : store.Program);

    /// <summary>Makes a query ready without calculating it, for what its names mean.</summary>
    /// <exception cref="DaxException">It is wrong.</exception>
    public static void Look(DataModel model, QuerySyntax syntax, Dictionary<NameSyntax, object?> named)
    {
        var query = new Query(ModelStore.Of(model), DaxOptions.Default, true) { isLookedAt = true };
        query.program.Named = named;
        query.Define(syntax.Definitions, null);
        foreach (var definition in syntax.Definitions)
        {
            if (definition is not ObjectSyntax { Kind: DaxWord.Measure } measure)
                continue;
            named[measure.Name] = query.program.Find(measure.Name.Column!);
            query.program.Find(measure.Name.Column!)!.Body(query.program);
        }
        foreach (var evaluation in syntax.Evaluations)
            query.Ready(evaluation);
    }

    /// <summary>Whether the last query of the thread used something the engine in Excel does not know, for those who compare the two.</summary>
    [ThreadStatic]
    public static bool WasNewer;

    /// <param name="first">Whether only the first table is asked for.</param>
    public static DaxTable[] Run(DataModel model, string text, IEnumerable<DaxFilter>? filters, DaxOptions options, bool first)
    {
        WasNewer = false;
        var syntax = DaxParser.Query(text);
        return new Query(ModelStore.Of(model), options, syntax.Definitions.Length > 0).Tables(syntax, filters, first);
    }

    DaxTable[] Tables(QuerySyntax syntax, IEnumerable<DaxFilter>? filters, bool first)
    {
        Made[] ready;
        // The measures of a model are made ready once for all; those of a query are its own.
        lock (program)
        {
            program.Newer = false;
            try
            {
                Define(syntax.Definitions, filters);
                // All of the query is made ready before any of it is calculated: what is wrong in the last table spoils the first (measured).
                ready = Array.ConvertAll(syntax.Evaluations, Ready);
            }
            finally
            {
                WasNewer = program.Newer;
            }
        }
        return Array.ConvertAll(first ? ready[..1] : ready, Calculate);
    }

    // ---- Definitions

    void Define(DefinitionSyntax[] definitions, IEnumerable<DaxFilter>? outside)
    {
        var store = program.Store;
        // Measures and functions first: they are made ready when something calls them, and may call one another in any order.
        foreach (var definition in definitions)
        {
            switch (definition)
            {
                case ObjectSyntax { Kind: DaxWord.Measure } measure:
                    program.Define(measure.Name.Column!, Home(measure.Name), measure.Value);
                    break;
                case FunctionSyntax function:
                    program.Newer = true;
                    if (DaxFunctions.Find(function.Name) != null || DaxWords.IsReserved(function.Name) || !program.Functions.TryAdd(function.Name, function))
                        throw new DaxException(DaxError.Name, $"A function cannot be called {function.Name}: there is one of the name, or it is a word of the language.", function.Start, function.Length);
                    break;
            }
        }
        // A column a query defines is calculated and then one of its table, for this query.
        foreach (var definition in definitions)
        {
            if (definition is not ObjectSyntax { Kind: DaxWord.Column } column)
                continue;
            program.Newer = true;
            var home = Home(column.Name);
            if (home[column.Name.Column!] != null)
                throw Binder.Wrong($"The table {home} has a column {column.Name.Column} already.", column.Name);
            var data = Calculation.Column(program, run, home, column.Value, $"{column.Name}", isLookedAt);
            var before = program;
            store = store.With(home, column.Name.Column!, data);
            program = new Program(store) { Newer = true, Named = before.Named };
            run = new Run(store, options);
            foreach (var (name, function) in before.Functions)
                program.Functions[name] = function;
            foreach (var other in definitions)
            {
                if (other is ObjectSyntax { Kind: DaxWord.Measure } measure)
                    program.Define(measure.Name.Column!, store[measure.Name.Table!]!, measure.Value);
            }
        }
        // Variables and tables in their order: each may use those before it, and is calculated when it is first read.
        var shared = new List<Variable>();
        run.Shared = new Frame(run, 0, 0);
        var filters = context = Request.Filtered(program, run, outside);
        foreach (var definition in definitions)
        {
            var binder = new Binder(program, null);
            switch (definition)
            {
                case SharedVariableSyntax { Variable: var variable }:
                    binder.CheckName(variable, program.Variables.Keys);
                    Share(program.Variables, variable.Name, binder, binder.Bind(variable.Value));
                    break;
                case ObjectSyntax { Kind: DaxWord.Table } table:
                    if (program.Tables.ContainsKey(table.Name.Table!) || program.Variables.ContainsKey(table.Name.Table!))
                        throw new DaxException(DaxError.Name, $"There are two of the name {table.Name}.", table.Name.Start, table.Name.Length);
                    Share(program.Tables, table.Name.Table!, binder, binder.Table(table.Value));
                    break;
            }
        }
        run.Shared = new Frame(run, 0, shared.Count);
        shared.CopyTo(run.Shared.Variables);

        void Share(Dictionary<string, SharedVariable> into, string name, Binder binder, Node value)
        {
            into[name] = new SharedVariable(shared.Count, value);
            var body = binder.Finish(value, name);
            shared.Add(new Variable(value is TableNode ? new ApartTableNode(body) : new ApartNode(body), filters));
        }
    }

    TableStore Home(NameSyntax name) => program.Store[name.Table!] ?? throw new DaxException(DaxError.Name, $"There is no table {DaxLexer.Table(name.Table!)}.", name.Start, name.Length);

    // ---- Tables

    sealed record Made(TableNode Table, int Place, (ScalarNode Key, bool Descending)[] Order, ScalarNode[] From, Body Body);

    Made Ready(EvaluateSyntax syntax)
    {
        var binder = new Binder(program, null);
        var table = binder.Table(syntax.Table);
        var keys = binder.Over(table.Schema, out var place, () => Array.ConvertAll(syntax.Order, o => (Key(o.Key), o.Descending)));
        var from = new ScalarNode[syntax.StartAt.Length];
        for (var i = 0; i < from.Length; i++)
        {
            from[i] = binder.Scalar(syntax.StartAt[i]);
            if (!Comparison.Fits(from[i].Type, keys[i].Item1.Type))
                throw Binder.Wrong($"A {from[i].Type.Called()} is no place in an order of values of the type {keys[i].Item1.Type.Called()}.", syntax.StartAt[i]);
        }
        return new Made(table, place, keys, from, binder.Finish(table, ""));

        ScalarNode Key(Syntax key)
        {
            var node = binder.Scalar(key);
            return node.Type == DaxType.Binary ? throw Binder.Wrong("Bytes have no order.", key) : node;
        }
    }

    DaxTable Calculate(Made made)
    {
        var frame = new Frame(run, made.Body.Rows, made.Body.Variables);
        var filters = context;
        var rows = made.Table.Evaluate(frame, filters);
        if (made.Order.Length > 0)
        {
            var block = RowBlock.Over(frame, filters, made.Place, rows);
            var keys = Array.ConvertAll(made.Order, o => o.Key.Values(block));
            var descending = Array.ConvertAll(made.Order, o => o.Descending);
            var order = new Sorting(keys, descending, run.Collation).Order(0, rows.Count);
            if (made.From.Length > 0)
            {
                var from = Array.ConvertAll(made.From, f => f.Evaluate(frame, filters));
                order = [.. order.SkipWhile(row => Before(row))];
                bool Before(int row)
                {
                    for (var i = 0; i < from.Length; i++)
                    {
                        var by = run.Collation.Compare(keys[i][row], from[i]);
                        if (by != 0)
                            return descending[i] ? by > 0 : by < 0;
                    }
                    return false;
                }
            }
            rows = rows.Take(order);
        }
        return Result(made.Table.Schema, rows, run);
    }

    /// <summary>A table a formula made as those outside see it.</summary>
    public static DaxTable Result(Schema schema, TableValue rows, Run run)
    {
        var values = new ModelValue[schema.Columns.Length][];
        for (var c = 0; c < values.Length; c++)
        {
            var (vector, column) = (rows.Columns[c], new ModelValue[rows.Count]);
            for (var row = 0; row < column.Length; row++)
                column[row] = vector[row];
            values[c] = column;
        }
        var columns = schema.Columns.Select(c => new DaxColumn(c.FullName, c.Type.Column(), c.Format, c.Source?.Model));
        return new DaxTable([.. columns], values, rows.Count, run.Culture);
    }
}

/// <summary>A formula with room of its own for its rows and variables, whatever stands around it.</summary>
sealed class ApartNode(Body body) : ScalarNode(body.Scalar.Type)
{
    public override ModelValue Evaluate(Frame frame, FilterContext filters) => body.Scalar.Evaluate(new Frame(frame.Run, body.Rows, body.Variables), filters);
}

/// <summary>The same for one that gives a table.</summary>
sealed class ApartTableNode(Body body) : TableNode(((TableNode)body.Root).Schema)
{
    public override TableValue Evaluate(Frame frame, FilterContext filters) => ((TableNode)body.Root).Evaluate(new Frame(frame.Run, body.Rows, body.Variables), filters);
}
