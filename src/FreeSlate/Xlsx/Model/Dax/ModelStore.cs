namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// The model as calculation reads it: made once from its tables and kept until the model changes; columns whose values stayed keep what was
/// worked out from them.
/// </summary>
sealed class ModelStore
{
    public readonly DataModel Model;
    public readonly Collation Collation;
    public readonly TableStore[] Tables;
    public readonly Relation[] Relations;

    readonly Dictionary<string, TableStore> named;
    readonly Expansion?[] expansions;

    /// <summary>Columns a query adds, with their tables by name.</summary>
    readonly (string Table, string Name, ModelData Data)[] added = [];

    /// <summary>Tables a query adds.</summary>
    readonly MadeTable[] made = [];

    /// <summary>The model with one more column, for a query that defines it.</summary>
    public ModelStore With(TableStore table, string name, ModelData data) => new(Model, this, false, [.. added, (table.Name, name, data)], made) { version = version };

    /// <summary>The model with one more table, for a query that defines it.</summary>
    public ModelStore With(MadeTable table) => new(Model, this, false, added, [.. made, table]) { version = version };

    /// <summary>A model of such a table alone: what the calculations of a visual see.</summary>
    public ModelStore Alone(MadeTable table) => new(Model, this, true, [], [table]) { version = version };

    /// <param name="isAlone">Whether the tables of the model are left out.</param>
    ModelStore(DataModel model, ModelStore? before, bool isAlone, (string Table, string Name, ModelData Data)[] added, MadeTable[] made)
    {
        (Model, this.added, this.made) = (model, added, made);
        Collation = before != null && before.Collation.Culture == CultureOf(model.Language) ? before.Collation : new Collation(CultureOf(model.Language));
        var own = isAlone ? 0 : model.Tables.Count;
        Tables = new TableStore[own + made.Length];
        named = new Dictionary<string, TableStore>(Tables.Length, StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < own; i++)
        {
            var table = model.Tables[i];
            var store = new TableStore(this, i, table.Name, table.Rows, table);
            var kept = before?.Collation == Collation ? Array.Find(before.Tables, t => ReferenceEquals(t.Table, table)) : null;
            store.Columns = new ColumnStore[table.Columns.Count];
            for (var k = 0; k < store.Columns.Length; k++)
            {
                var column = table.Columns[k];
                var same = kept == null ? null : k < kept.Columns.Length && ReferenceEquals(kept.Columns[k].Model, column) ? kept.Columns[k] : Array.Find(kept.Columns, c => ReferenceEquals(c.Model, column));
                store.Columns[k] = same != null && same.IsOf(column) ? new ColumnStore(store, k, same) : new ColumnStore(store, k, column);
            }
            Add(store);
        }
        for (var i = 0; i < made.Length; i++)
        {
            var store = new TableStore(this, own + i, made[i].Name, made[i].Rows, null);
            store.Columns = [.. made[i].Columns.Select((c, k) => new ColumnStore(store, k, c.Name, c.Data, c.Format))];
            Add(store);
        }
        Relations = new Relation[isAlone ? 0 : model.Relationships.Count];
        for (var i = 0; i < Relations.Length; i++)
        {
            var relationship = model.Relationships[i];
            var (from, to) = (Column(relationship.From), Column(relationship.To));
            Relations[i] = new Relation(i, from, to, relationship.Active);
            from.Table.Ups.Add(Relations[i]);
            to.Table.Downs.Add(Relations[i]);
        }
        expansions = new Expansion?[Tables.Length];

        void Add(TableStore store)
        {
            foreach (var (home, name, data) in added)
            {
                if (DataModel.Same(home, store.Name))
                    store.Columns = [.. store.Columns, new ColumnStore(store, store.Columns.Length, name, data)];
            }
            Tables[store.Index] = store;
            named[store.Name] = store;
        }
    }

    /// <summary>
    /// The region of a model by its number for Windows, 1031 for German (Germany). Of a number without data the lower ten bits are the language, 7
    /// for German; every other one is English.
    /// </summary>
    static Culture CultureOf(int language) => language switch
    {
        0x409 => Culture.EnUS,
        0x407 => Culture.DeDE,
        _ => Region.Of(language) is { } region ? Culture.Get(region.Name) : (language & 0x3FF) == 7 ? Culture.DeDE : Culture.EnUS,
    };

    /// <summary>The store of a model as it is now.</summary>
    public static ModelStore Of(DataModel model)
    {
        lock (model.StoreLock)
        {
            if (model.Store is not { } store || store.version != model.Version || store.Collation.Culture != CultureOf(model.Language))
                model.Store = store = new ModelStore(model, model.Store, false, [], []) { version = model.Version };
            return store;
        }
    }

    int version;

    /// <summary>The model's measures, made ready once for all formulas that call them. Whoever reads a formula with it locks it.</summary>
    public Program Program
    {
        get
        {
            lock (Model.StoreLock)
                return program ??= new Program(this);
        }
    }

    Program? program;

    /// <summary>Whether a formula makes groups that remember by what their rows were chosen (SUMMARIZE, SUMMARIZECOLUMNS).</summary>
    public bool Groups;

    public TableStore? this[string name] => named.GetValueOrDefault(name);

    public ColumnStore Column(ModelColumn column) =>
        Array.Find(Tables, t => t.Table == column.Table)?.Columns.FirstOrDefault(c => c.Model == column)
        ?? throw new InvalidOperationException($"The column {column} is not in the model.");

    /// <summary>The tables a row of a table belongs to by the relationships that are active.</summary>
    public Expansion Expand(TableStore table) => expansions[table.Index] ??= new Expansion(table, null);

    readonly Dictionary<(Switches? Before, Relation Relation, Direction? Direction), Switches> switched = [];

    /// <summary>What one more word about a relationship makes of those before; the same comes to the same, with all that was found out for it.</summary>
    public Switches Switched(Switches? before, Relation relation, Direction? direction, Func<Switches> make)
    {
        lock (switched)
        {
            if (!switched.TryGetValue((before, relation, direction), out var known))
            {
                if (switched.Count > 1000)
                    switched.Clear();
                switched[(before, relation, direction)] = known = make();
            }
            return known;
        }
    }
}

/// <summary>A table that a query adds to the model, with columns that are its own.</summary>
sealed record MadeTable(string Name, int Rows, MadeColumn[] Columns);

sealed record MadeColumn(string Name, ModelData Data, string Format);

/// <summary>
/// A table with all tables its rows belong to a row of: the relationships from many to one, one after the other. A formula sees such a row as one
/// long row, and a filter on any part of it filters the table.
/// </summary>
sealed class Expansion
{
    public readonly TableStore Table;

    /// <summary>For each table of the model the relationship over which it is reached, from the table nearer to this one; null for this one and for those that are not reached.</summary>
    readonly Relation?[] over;

    readonly bool[] reached;

    /// <summary>The tables reached, this one first, each after the one it is reached from.</summary>
    public readonly TableStore[] Tables;

    /// <summary>The relationships that go out of a table and are taken.</summary>
    public readonly Relation[] Taken;

    readonly int[]?[] rows;

    public Expansion(TableStore table, Switches? switches)
    {
        Table = table;
        var count = table.Model.Tables.Length;
        (over, reached, rows) = (new Relation?[count], new bool[count], new int[]?[count]);
        // Two ways to one table are never open at once: a relationship a formula asks for goes before those that are active by themselves.
        var asked = switches == null ? null : Asked(table, switches);
        var tables = new List<TableStore> { table };
        var taken = new List<Relation>();
        reached[table.Index] = true;
        for (var i = 0; i < tables.Count; i++)
        {
            foreach (var relation in tables[i].Ups)
            {
                var to = relation.To.Table;
                if (reached[to.Index] || !IsOpen(relation, switches) || asked != null && asked[to.Index] is { } first && first != relation)
                    continue;
                (reached[to.Index], over[to.Index]) = (true, relation);
                tables.Add(to);
                taken.Add(relation);
            }
        }
        (Tables, Taken) = ([.. tables], [.. taken]);
    }

    static bool IsOpen(Relation relation, Switches? switches) => switches == null ? relation.Active : switches.IsOpen(relation);

    /// <summary>For each table the relationship to it that the formula asks for, where one can be reached.</summary>
    static Relation?[] Asked(TableStore table, Switches switches)
    {
        var asked = new Relation?[table.Model.Tables.Length];
        var seen = new HashSet<TableStore> { table };
        var open = new Queue<TableStore>(seen);
        while (open.TryDequeue(out var from))
        {
            foreach (var relation in from.Ups)
            {
                if (!switches.IsOpen(relation))
                    continue;
                if (switches.IsUsed(relation))
                    asked[relation.To.Table.Index] = relation;
                if (seen.Add(relation.To.Table))
                    open.Enqueue(relation.To.Table);
            }
        }
        return asked;
    }

    public bool Reaches(TableStore table) => table.Index < reached.Length && ReferenceEquals(table.Model, Table.Model) && reached[table.Index];

    /// <summary>Whether all of some tables are reached from one other than this: a filter on them is a filter on that one's rows.</summary>
    public bool IsAbove(FilterContext context, TableStore[] tables)
    {
        for (var i = 1; i < Tables.Length; i++)
        {
            var other = context.Expand(Tables[i]);
            if (Array.TrueForAll(tables, other.Reaches))
                return true;
        }
        return false;
    }

    /// <summary>The row of a table that a row of this one belongs to; the row behind the last where there is none.</summary>
    public int RowIn(TableStore table, int row)
    {
        if (ReferenceEquals(table, Table))
            return row;
        if (rows[table.Index] is { } all)
            return row >= Table.Rows ? table.Rows : all[row];
        var relation = over[table.Index]!;
        return relation.Partners[relation.From.Code(RowIn(relation.From.Table, row))];
    }

    /// <summary>The same for every row of this table, kept.</summary>
    public int[] RowsIn(TableStore table)
    {
        if (rows[table.Index] is { } known)
            return known;
        var relation = over[table.Index]!;
        var (partners, codes) = (relation.Partners, relation.From.Codes);
        var all = new int[Table.Rows];
        if (ReferenceEquals(relation.From.Table, Table))
        {
            for (var row = 0; row < all.Length; row++)
                all[row] = partners[codes[row]];
        }
        else
        {
            var near = RowsIn(relation.From.Table);
            var missing = relation.From.Table.Rows;
            for (var row = 0; row < all.Length; row++)
                all[row] = partners[near[row] == missing ? 0 : codes[near[row]]];
        }
        return rows[table.Index] = all;
    }

    /// <summary>The relationship over which a table is reached.</summary>
    public Relation Over(TableStore table) => over[table.Index]!;

    /// <summary>The relationship by which the rows of this table itself lead to another, over how many ever.</summary>
    public Relation Towards(TableStore table)
    {
        var relation = over[table.Index]!;
        while (!ReferenceEquals(relation.From.Table, Table))
            relation = over[relation.From.Table.Index]!;
        return relation;
    }

    /// <summary>Whether rows of the table belong to the same rows of others as in another expansion of it.</summary>
    public bool SameAs(Expansion other) => ReferenceEquals(this, other)
        || ReferenceEquals(Table, other.Table) && Tables.Length == other.Tables.Length && Array.TrueForAll(Tables, t => ReferenceEquals(over[t.Index], other.over[t.Index]));

    /// <summary>The tables that are reached here and in another expansion of the table, but over other relationships.</summary>
    public TableStore[] Apart(Expansion other) => ReferenceEquals(this, other) ? [] : Array.FindAll(Tables, t => other.Reaches(t) && !IsSameWay(other, Table, t));

    /// <summary>Whether from one of the tables to another the same relationships are taken here and in another expansion.</summary>
    public bool IsSameWay(Expansion other, TableStore from, TableStore to)
    {
        for (; !ReferenceEquals(to, from); to = over[to.Index]!.From.Table)
        {
            if (over[to.Index] == null || !ReferenceEquals(over[to.Index], other.over[to.Index]))
                return false;
        }
        return true;
    }

    /// <summary>
    /// For each row whether it belongs to the same rows of all tables reached here and in another expansion of the table; null where all do. A row that
    /// was read by other relationships filters by both: what the formula sees has to belong to the same ones (<see cref="RowsFilter"/>).
    /// </summary>
    public bool[]? Agreeing(Expansion other)
    {
        var apart = Apart(other);
        if (apart.Length == 0)
            return null;
        var agree = new bool[Table.Rows];
        Array.Fill(agree, true);
        foreach (var table in apart)
        {
            var (here, there) = (RowsIn(table), other.RowsIn(table));
            for (var row = 0; row < agree.Length; row++)
                agree[row] &= here[row] == there[row];
        }
        return agree;
    }
}

/// <summary>What a formula says about relationships while it is calculated: which are used that are not active, which are not, which filter both tables.</summary>
sealed class Switches
{
    readonly Dictionary<Relation, (bool Used, Direction Direction)> states;
    Expansion?[]? expansions;

    Switches(Dictionary<Relation, (bool, Direction)> states) => this.states = states;

    /// <summary>Those before and one more to be used; others between the same tables are out of use then.</summary>
    public static Switches Use(Switches? before, Relation relation) => relation.From.Table.Model.Switched(before, relation, null, () => Used(before, relation));

    static Switches Used(Switches? before, Relation relation)
    {
        var all = before == null ? [] : new Dictionary<Relation, (bool Used, Direction Direction)>(before.states);
        foreach (var other in relation.From.Table.Ups)
        {
            if (other != relation && other.To.Table == relation.To.Table && all.TryGetValue(other, out var state))
                all[other] = (false, state.Direction);
        }
        all[relation] = (true, all.TryGetValue(relation, out var own) ? own.Direction : Direction.OneWay);
        return new Switches(all);
    }

    /// <summary>Those before and how one filters.</summary>
    public static Switches Cross(Switches? before, Relation relation, Direction direction) =>
        relation.From.Table.Model.Switched(before, relation, direction, () => Crossed(before, relation, direction));

    static Switches Crossed(Switches? before, Relation relation, Direction direction)
    {
        var all = before == null ? [] : new Dictionary<Relation, (bool Used, Direction Direction)>(before.states);
        all[relation] = (all.TryGetValue(relation, out var own) && own.Used, direction);
        return new Switches(all);
    }

    /// <summary>The tables a row of a table belongs to by the relationships that are open.</summary>
    public Expansion Expand(TableStore table)
    {
        expansions ??= new Expansion?[table.Model.Tables.Length];
        if (expansions[table.Index] is { } known)
            return known;
        // Where nothing is said of the relationships that lead on from the table it is the one there is without a word.
        var (made, plain) = (new Expansion(table, this), table.Model.Expand(table));
        return expansions[table.Index] = made.SameAs(plain) ? plain : made;
    }

    /// <summary>Whether filters follow the relationship.</summary>
    public bool IsOpen(Relation relation) => states.TryGetValue(relation, out var state) ? (state.Used || relation.Active) && state.Direction != Direction.None : relation.Active;

    /// <summary>Whether the formula asks for the relationship.</summary>
    public bool IsUsed(Relation relation) => states.TryGetValue(relation, out var state) && state.Used;

    /// <summary>The relationships that filter both ways.</summary>
    public IEnumerable<Relation> Both => states.Where(d => d.Value.Direction == Direction.Both && IsOpen(d.Key)).Select(d => d.Key);
}

/// <summary>Which of two related tables a filter on the other filters.</summary>
enum Direction
{
    None,

    /// <summary>The table with many rows, as it is without a word.</summary>
    OneWay,

    /// <summary>Either table.</summary>
    Both,
}
