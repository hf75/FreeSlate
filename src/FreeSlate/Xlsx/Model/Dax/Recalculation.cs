namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// Calculates the columns and tables of a model that formulas give, each after those it needs. A formula that is wrong, or needs itself, leaves its
/// column as it was; all others are calculated nevertheless.
/// </summary>
sealed class Recalculation(DataModel model, DaxOptions options)
{
    enum State : byte
    {
        Open,
        Done,
        Failed,
    }

    readonly Dictionary<object, State> states = [];
    readonly List<DaxException> errors = [];

    /// <summary>Formulas as they are written, for a look at the names in them; null for one that cannot be read.</summary>
    readonly Dictionary<object, Syntax?> read = [];

    public IReadOnlyList<DaxException> Run()
    {
        foreach (var table in model.Tables.ToArray())
        {
            if (table.Formula != null && !states.ContainsKey(table))
                Visit(table);
        }
        foreach (var column in model.Tables.SelectMany(t => t.Columns).ToArray())
        {
            if (column.Formula != null && !states.ContainsKey(column))
                Visit(column);
        }
        return errors;
    }

    /// <summary>Calculates a column or table once what it needs is there.</summary>
    void Visit(object item)
    {
        Dax.Run.EnoughStack();
        states[item] = State.Open;
        var circle = false;
        foreach (var (needed, isSoft) in Needs(item))
        {
            if (!states.TryGetValue(needed, out var state))
                Visit(needed);
            else if (state == State.Open && !isSoft)
                circle = true;
        }
        try
        {
            if (circle)
                throw new DaxException(DaxError.Circle, $"{Called(item)} needs its own values.").In(Called(item));
            Calculate(item);
            states[item] = State.Done;
        }
        catch (DaxException e)
        {
            errors.Add(e.In(Called(item)));
            states[item] = State.Failed;
        }
    }

    static string Called(object item) => item is ModelColumn column ? DaxLexer.Table(column.Table.Name) + DaxLexer.Bracket(column.Name) : DaxLexer.Table(((ModelTable)item).Name);

    void Calculate(object item)
    {
        if (item is ModelColumn column)
            column.Data = Column(column.Table, column.Formula!, Called(column), options);
        else
            ((ModelTable)item).Take(Table(model, ((ModelTable)item).Formula!, Called(item), options));
    }

    /// <summary>The values a formula gives for the rows of a table.</summary>
    public static ModelData Column(ModelTable table, string formula, string name, DaxOptions options)
    {
        var (program, run) = Start(table.Model, options);
        lock (program)
            return Calculation.Column(program, run, Array.Find(program.Store.Tables, t => ReferenceEquals(t.Table, table))!, DaxParser.Formula(formula), name);
    }

    /// <summary>The columns of the table a formula gives.</summary>
    public static (string Name, ModelData Data)[] Table(DataModel model, string formula, string name, DaxOptions options)
    {
        var (program, run) = Start(model, options);
        lock (program)
            return Calculation.Table(program, run, DaxParser.Formula(formula), name);
    }

    /// <summary>The type of the column a formula gives, whatever values it fails for; null where the formula itself is wrong.</summary>
    public static ModelType? TypeOf(ModelTable table, string formula)
    {
        var program = ModelStore.Of(table.Model).Program;
        lock (program)
        {
            try
            {
                var store = Array.Find(program.Store.Tables, t => ReferenceEquals(t.Table, table))!;
                var binder = new Binder(program, store);
                return binder.Over(Schema.Of(store), out _, () => binder.Scalar(DaxParser.Formula(formula))).Type.Column();
            }
            catch (DaxException)
            {
                return null;
            }
        }
    }

    static (Program, Run) Start(DataModel model, DaxOptions options)
    {
        var store = ModelStore.Of(model);
        var run = new Run(store, options);
        run.Shared = new Frame(run, 0, 0);
        return (store.Program, run);
    }

    // ---- What a formula needs

    /// <summary>The calculated columns and tables a formula names, also through measures.</summary>
    /// <returns>Each with whether it only may be needed: a column by which tables are related, for a formula that goes over relationships.</returns>
    IEnumerable<(object Item, bool IsSoft)> Needs(object item)
    {
        var home = (item as ModelColumn)?.Table;
        var found = new Dictionary<object, bool>();
        if (home?.Formula != null)
            found[home] = false;
        var seen = new HashSet<object>();
        var others = false;
        Read(item, item is ModelColumn column ? column.Formula! : ((ModelTable)item).Formula!, home);
        if (others)
        {
            foreach (var relationship in model.Relationships)
            {
                foreach (var end in new[] { relationship.From, relationship.To })
                {
                    if (end.Formula != null)
                        found.TryAdd(end, true);
                }
            }
        }
        return [.. found.Select(f => (f.Key, f.Value))];

        void Read(object owner, string formula, ModelTable? home)
        {
            if (!seen.Add(owner))
                return;
            if (!read.TryGetValue(owner, out var syntax))
                read[owner] = syntax = Parsed(formula);
            if (syntax == null)
                return;
            var texts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var names = new List<NameSyntax>();
            foreach (var part in syntax.All())
            {
                if (part is NameSyntax name)
                    names.Add(name);
                else if (part is ConstantSyntax { Value.Kind: ModelValue.TextKind } text)
                    texts.Add(text.Value.Text);
            }
            foreach (var name in names)
            {
                var table = name.Table == null ? null : model[name.Table];
                if (table != null)
                {
                    others |= !ReferenceEquals(table, home);
                    if (table.Formula != null && !ReferenceEquals(table, item))
                        found[table] = false;
                    // A table made of another takes over its columns, those that are calculated too.
                    if (name.Column == null && item is ModelTable)
                    {
                        foreach (var own in table.Columns)
                        {
                            if (own.Formula != null)
                                found[own] = false;
                        }
                    }
                }
                if (name.Column == null)
                    continue;
                if (model.Measure(name.Column) is { } measure && (table == null || ReferenceEquals(measure.Table, table)))
                {
                    others = true;
                    Read(measure, measure.Formula, measure.Table);
                    continue;
                }
                // Brackets alone may also mean a column that a function adds and the formula names in a text.
                var column = table != null ? table[name.Column] : name.Table == null && !texts.Contains(name.Column) ? home?[name.Column] : null;
                if (column?.Formula != null)
                    found[column] = false;
            }
        }
    }

    static Syntax? Parsed(string formula)
    {
        try
        {
            return DaxParser.Formula(formula);
        }
        catch (DaxException)
        {
            // What is wrong with it shows when it is calculated.
            return null;
        }
    }
}
