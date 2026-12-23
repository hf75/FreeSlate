namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>Formulas calculated under filters that come from outside: for one cell, for many, for all there are.</summary>
sealed class Request
{
    readonly Run run;
    readonly Program program;

    /// <summary>The filters common to all cells.</summary>
    readonly FilterContext context;

    public Request(DataModel model, IEnumerable<DaxFilter>? filters, DaxOptions options)
    {
        var store = ModelStore.Of(model);
        (run, program) = (new Run(store, options), store.Program);
        run.Shared = new Frame(run, 0, 0);
        context = Filtered(program, run, filters);
    }

    /// <summary>What some filters from outside come to, together, as the arguments of one CALCULATE.</summary>
    public static FilterContext Filtered(Program program, Run run, IEnumerable<DaxFilter>? filters)
    {
        var context = new FilterContext(program.Store, [], null);
        if (filters == null)
            return context;
        var parts = new ContextParts();
        foreach (var filter in filters)
        {
            ArgumentNullException.ThrowIfNull(filter);
            if (filter.Argument is { } text)
            {
                FilterArgument argument;
                Body body;
                lock (program)
                {
                    var binder = new Binder(program, null);
                    argument = binder.Filter(DaxParser.Formula(text));
                    body = binder.Finish(argument, "");
                }
                argument.AddTo(parts, new Frame(run, body.Rows, body.Variables), context);
                continue;
            }
            var columns = Array.ConvertAll(filter.Columns, program.Store.Column);
            var codes = Array.ConvertAll(columns, _ => new int[filter.Rows.Length]);
            for (var c = 0; c < columns.Length; c++)
            {
                for (var row = 0; row < filter.Rows.Length; row++)
                    codes[c][row] = Code(columns[c], filter.Rows[row][c], run);
            }
            parts.Added.Add(TuplesFilter.Of(columns, codes, filter.Rows.Length));
        }
        return parts.Apply(context);
    }

    /// <summary>The code of a value from outside; -1 where no row has it, or it cannot be one of the column.</summary>
    static int Code(ColumnStore column, in ModelValue value, Run run)
    {
        if (value.IsBlank)
            return 0;
        try
        {
            return column.Find(Conversion.To(value, column.Type, run));
        }
        catch (DaxException e) when (e.Error == DaxError.Value)
        {
            return -1;
        }
    }

    // ---- Formulas

    /// <summary>Formulas made ready, each as it is or with what is wrong with it.</summary>
    sealed record Ready(string[] Texts, ScalarNode?[] Nodes, DaxException?[] Errors, Body Body);

    Ready Read(string[] formulas)
    {
        var (nodes, errors) = (new ScalarNode?[formulas.Length], new DaxException?[formulas.Length]);
        lock (program)
        {
            var together = new Binder(program, null);
            for (var i = 0; i < formulas.Length; i++)
            {
                try
                {
                    // First by itself: a formula that is wrong leaves nothing behind among the others.
                    var syntax = DaxParser.Formula(formulas[i]);
                    _ = new Binder(program, null).Scalar(syntax);
                    nodes[i] = together.Scalar(syntax);
                }
                catch (DaxException e) when (e.Error != DaxError.Limit)
                {
                    errors[i] = e;
                }
            }
            return new Ready(formulas, nodes, errors, together.Finish(null!, ""));
        }
    }

    public ModelValue Value(string formula)
    {
        ScalarNode node;
        Body body;
        lock (program)
        {
            var binder = new Binder(program, null);
            node = binder.Scalar(DaxParser.Formula(formula));
            body = binder.Finish(node, "");
        }
        return node.Evaluate(new Frame(run, body.Rows, body.Variables), context);
    }

    static DaxColumn Column(Ready ready, int formula) =>
        ready.Nodes[formula] is { } node ? new DaxColumn(ready.Texts[formula], node.Type.Column(), node.Format, null) : new DaxColumn(ready.Texts[formula], null, "", null);

    // ---- Many cells

    public DaxTable Cells(ModelColumn[] columns, IReadOnlyList<IReadOnlyList<ModelValue?>> cells, string[] formulas)
    {
        run.Fits(cells.Count);
        var stores = Array.ConvertAll(columns, program.Store.Column);
        // For each column the code of each cell, and whether it stands for all values.
        var codes = Array.ConvertAll(stores, _ => new int[cells.Count]);
        var all = Array.ConvertAll(stores, _ => new int[cells.Count]);
        for (var cell = 0; cell < cells.Count; cell++)
        {
            var values = cells[cell];
            if (values.Count != columns.Length)
                throw new ArgumentException("Each cell has one value for each of the columns, or null.", nameof(cells));
            for (var c = 0; c < stores.Length; c++)
            {
                if (values[c] is { } value)
                    codes[c][cell] = Code(stores[c], value, run);
                else
                    all[c][cell] = 1;
            }
        }
        var ready = Read(formulas);
        var results = Array.ConvertAll(formulas, _ => new ModelValue[cells.Count]);
        var errors = new DaxException?[]?[formulas.Length];
        for (var f = 0; f < formulas.Length; f++)
        {
            if (ready.Errors[f] is { } wrong)
                Array.Fill(errors[f] = new DaxException?[cells.Count], wrong);
        }
        // Cells that filter the same columns are calculated together.
        var kinds = Tuples.Groups(all, cells.Count, out var kindOf);
        var members = new List<int>[kinds];
        for (var kind = 0; kind < kinds; kind++)
            members[kind] = [];
        for (var cell = 0; cell < cells.Count; cell++)
            members[kindOf[cell]].Add(cell);
        foreach (var some in members)
        {
            var outside = new Shadow(() => []);
            var keys = new List<Key>();
            for (var c = 0; c < stores.Length; c++)
            {
                if (all[c][some[0]] == 0)
                    keys.Add(new Key(stores[c], [.. some.Select(cell => codes[c][cell])]) { Shadow = outside });
            }
            var made = Calculate(ready, Block.Of(new Frame(run, ready.Body.Rows, ready.Body.Variables), context, [.. keys], some.Count));
            for (var f = 0; f < formulas.Length; f++)
            {
                if (ready.Nodes[f] == null)
                    continue;
                for (var i = 0; i < some.Count; i++)
                {
                    results[f][some[i]] = made[f].Values[i];
                    if (made[f].Errors[i] is { } error)
                        (errors[f] ??= new DaxException?[cells.Count])[some[i]] = error;
                }
            }
        }
        return new DaxTable([.. formulas.Select((_, f) => Column(ready, f))], results, cells.Count, run.Culture, errors);
    }

    (ModelValue[] Values, DaxException?[] Errors)[] Calculate(Ready ready, Block block) => Array.ConvertAll(ready.Nodes, node =>
    {
        var errors = new DaxException?[node == null ? 0 : block.Count];
        return (node == null ? [] : node.Values(block, errors), errors);
    });

    // ---- All there are

    public DaxTable Group(ModelColumn[] columns, string[] formulas)
    {
        var stores = Array.ConvertAll(columns, program.Store.Column);
        var ready = Read(formulas);
        var (outside, frame, count) = (new Shadow(() => []), new Frame(run, ready.Body.Rows, ready.Body.Variables), 0);
        var codes = Array.ConvertAll(stores, _ => new List<int[]>());
        var (given, failed) = (Array.ConvertAll(formulas, _ => new List<ModelValue[]>()), Array.ConvertAll(formulas, _ => new List<DaxException?[]>()));
        foreach (var cells in Dax.Cells.Of(stores, context, new ContextParts(), run, [], formulas.Length == 0 ? null : () => Origins.Of(frame, context, stores, ready.Nodes.OfType<ScalarNode>()), context))
        {
            var made = Calculate(ready, Block.Of(frame, context, [.. stores.Select((s, c) => new Key(s, cells.Codes[c]) { Shadow = outside })], cells.Count));
            var some = new List<int>();
            for (var cell = 0; cell < cells.Count; cell++)
            {
                var there = formulas.Length == 0;
                for (var f = 0; f < formulas.Length && !there; f++)
                    there = ready.Nodes[f] != null && (!made[f].Values[cell].IsBlank || made[f].Errors[cell] != null);
                if (there)
                    some.Add(cell);
            }
            count = run.Fits((long)count + some.Count);
            for (var c = 0; c < stores.Length; c++)
                codes[c].Add([.. some.Select(cell => cells.Codes[c][cell])]);
            for (var f = 0; f < formulas.Length; f++)
            {
                given[f].Add(ready.Nodes[f] == null ? new ModelValue[some.Count] : [.. some.Select(cell => made[f].Values[cell])]);
                failed[f].Add(ready.Errors[f] is { } wrong ? [.. Enumerable.Repeat(wrong, some.Count)] : [.. some.Select(cell => made[f].Errors[cell])]);
            }
        }
        var (ranks, all) = (Array.ConvertAll(stores, Order), Array.ConvertAll(codes, Dax.Cells.Whole));
        int[] order = [.. Enumerable.Range(0, count)];
        Array.Sort(order, (a, b) =>
        {
            for (var c = 0; c < ranks.Length; c++)
            {
                var by = ranks[c][all[c][a]].CompareTo(ranks[c][all[c][b]]);
                if (by != 0)
                    return by;
            }
            return a.CompareTo(b);
        });
        var (values, errors) = (new ModelValue[stores.Length + formulas.Length][], new DaxException?[]?[stores.Length + formulas.Length]);
        for (var c = 0; c < stores.Length; c++)
            values[c] = Array.ConvertAll(order, cell => stores[c].Values[all[c][cell]]);
        for (var f = 0; f < formulas.Length; f++)
        {
            var (own, wrong) = (Dax.Cells.Whole(given[f]), Dax.Cells.Whole(failed[f]));
            values[stores.Length + f] = Array.ConvertAll(order, cell => own[cell]);
            if (Array.Exists(wrong, e => e != null))
                errors[stores.Length + f] = Array.ConvertAll(order, cell => wrong[cell]);
        }
        var described = stores.Select(s => new DaxColumn(s.ToString(), s.Type.Column(), s.Model!.Format, s.Model)).Concat(formulas.Select((_, f) => Column(ready, f)));
        return new DaxTable([.. described], values, count, run.Culture, errors);
    }

    /// <summary>For each code of a column where it stands in the order the column is shown in: by itself, or by the column it is sorted by.</summary>
    public static int[] Order(ColumnStore column)
    {
        if (column.Model?.SortBy is not { } model || Array.Find(column.Table.Columns, c => ReferenceEquals(c.Model, model)) is not { } by)
            return column.Ranks;
        // The rows of a value have one value there; the first that is met counts.
        var (ranks, own) = (by.Ranks, column.Ranks);
        var places = new (int By, int Own, int Code)[own.Length];
        for (var code = 0; code < places.Length; code++)
        {
            var rows = column.RowsOf(code);
            places[code] = (rows.Length == 0 ? -1 : ranks[by.Codes[rows[0]]], own[code], code);
        }
        Array.Sort(places);
        var order = new int[places.Length];
        for (var i = 0; i < places.Length; i++)
            order[places[i].Code] = i;
        return order;
    }
}
