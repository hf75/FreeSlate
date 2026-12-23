namespace FreeSlate.Xlsx.Model;

/// <summary>
/// The data model of a workbook (Power Pivot): tables whose values are kept in columns, not in cells, the relationships between
/// them, and measures, formulas in the language DAX that pivot tables and cube functions calculate over them.
/// </summary>
public sealed partial class DataModel
{
    readonly List<ModelTable> tables = [];
    readonly List<ModelRelationship> relationships = [];

    /// <summary>The tables, in the order in which they were added.</summary>
    public IReadOnlyList<ModelTable> Tables => tables;

    public IReadOnlyList<ModelRelationship> Relationships => relationships;

    /// <summary>The measures of all tables: their names are unique in the model.</summary>
    public IEnumerable<ModelMeasure> Measures => tables.SelectMany(t => t.Measures);

    /// <summary>The language texts are compared and sorted in, by its number for Windows (1033 for English, 1031 for German).</summary>
    public int Language
    {
        get;
        set
        {
            field = value;
            Changed();
        }
    } = 1033;

    /// <summary>The table of a name (case does not count); null where there is none.</summary>
    public ModelTable? this[string name] => tables.Find(t => Same(t.Name, name));

    /// <summary>The measure of a name (case does not count); null where there is none.</summary>
    public ModelMeasure? Measure(string name) => Measures.FirstOrDefault(m => Same(m.Name, name));

    /// <summary>Adds a table without columns.</summary>
    /// <exception cref="InvalidOperationException">There is one of the name.</exception>
    public ModelTable AddTable(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (this[name] != null)
            throw new InvalidOperationException($"The model has a table {name}.");
        var table = new ModelTable(this, name);
        tables.Add(table);
        Changed();
        return table;
    }

    /// <summary>Adds a calculated table: its columns and rows are those a formula in DAX gives, and are there at once.</summary>
    /// <exception cref="DaxException">The formula is wrong; then there is no such table.</exception>
    /// <exception cref="InvalidOperationException">There is one of the name.</exception>
    public ModelTable AddTable(string name, string formula)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(formula);
        if (this[name] != null)
            throw new InvalidOperationException($"The model has a table {name}.");
        var made = Dax.Recalculation.Table(this, formula, name, DaxOptions.Default);
        var table = AddTable(name);
        table.Take(made);
        table.Formula = formula;
        return table;
    }

    /// <summary>Takes a table out of the model, with its relationships and measures.</summary>
    public void Remove(ModelTable table)
    {
        relationships.RemoveAll(r => r.From.Table == table || r.To.Table == table);
        tables.Remove(table);
        Changed();
    }

    /// <summary>
    /// Relates two tables: each row of the first belongs to the row of the second whose key it holds. Of several relationships between
    /// two tables one is active, the others are for measures that ask for them.
    /// </summary>
    /// <param name="from">The column with the keys, in the table with many rows for one.</param>
    /// <param name="to">The column whose values are unique.</param>
    /// <exception cref="InvalidOperationException">The columns are of one table, of different types, or the second has values twice.</exception>
    public ModelRelationship Relate(ModelColumn from, ModelColumn to, bool active = true)
    {
        ArgumentNullException.ThrowIfNull(from);
        ArgumentNullException.ThrowIfNull(to);
        if (from.Table == to.Table)
            throw new InvalidOperationException("A relationship joins two tables.");
        if (from.Type != to.Type)
            throw new InvalidOperationException($"The columns {from} and {to} are of different types.");
        var relationship = new ModelRelationship(from, to) { Active = active };
        relationships.Add(relationship);
        Changed();
        return relationship;
    }

    public void Remove(ModelRelationship relationship)
    {
        relationships.Remove(relationship);
        Changed();
    }

    /// <summary>The workbook the model is in; null for one that is in none.</summary>
    internal Workbook? Book { get; set; }

    /// <summary>The file the model was read from, for writing it again; null for one made anew.</summary>
    internal Storage.StoredModel? Stored { get; init; }

    /// <summary>
    /// Counts up with every change, for those who keep something they worked out from the model: what holds for a version holds whenever the model
    /// has it, also after a change was taken back.
    /// </summary>
    internal int Version { get; private set; }

    int latest;

    internal void Changed()
    {
        Version = ++latest;
        Book?.Touched();
    }

    /// <summary>Does something that is no change of what the model says: gives identifiers and names of connections to what has none.</summary>
    internal void Quietly(Action change)
    {
        var version = (Version, latest);
        change();
        (Version, latest) = version;
    }

    internal static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
}

/// <summary>Where the rows of a table of the data model come from.</summary>
public enum ModelSourceKind
{
    /// <summary>From nowhere: its values were given, or a formula gives them.</summary>
    None,
    /// <summary>A table or a range of the workbook.</summary>
    Worksheet,
    /// <summary>A query of the workbook.</summary>
    Query,
    /// <summary>A database, a feed or a file, which the engine behind Excel asks itself.</summary>
    External,
}

/// <summary>A table of the data model.</summary>
public sealed partial class ModelTable
{
    readonly List<ModelColumn> columns = [];
    readonly List<ModelMeasure> measures = [];
    readonly List<ModelHierarchy> hierarchies = [];

    internal ModelTable(DataModel model, string name) => (Model, Name) = (model, name);

    /// <summary>The number the table has in the file, by which the workbook names it too; null for one that is in none yet.</summary>
    internal string? Id { get; set; }

    /// <summary>The number of the object of the file that tells where a query or a database is, by which the workbook's connection names it; null for other tables.</summary>
    internal string? DataSourceId { get; set; }

    public DataModel Model { get; }

    public string Name { get; internal set; }

    public string Description
    {
        get;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            field = value;
            Model.Changed();
        }
    } = "";

    /// <summary>Whether field lists leave it out.</summary>
    public bool Hidden
    {
        get;
        set
        {
            field = value;
            Model.Changed();
        }
    }

    /// <summary>For a table that a formula in DAX gives: the formula; null for one with data of its own.</summary>
    public string? Formula
    {
        get;
        set
        {
            field = value;
            Model.Changed();
        }
    }

    /// <summary>Where its rows come from.</summary>
    public ModelSourceKind SourceKind
    {
        get;
        set
        {
            field = value;
            Model.Changed();
        }
    }

    /// <summary>
    /// The name of the workbook's connection its rows come from; null for one that is in no workbook yet. A table with values of its own has one
    /// too, from which nothing comes: Excel wants each table to have one.
    /// </summary>
    public string? Connection
    {
        get;
        set
        {
            field = value;
            Model.Changed();
        }
    }

    /// <summary>What it is called where they come from: the workbook's table or range, the query, the table of the database.</summary>
    public string? Source
    {
        get;
        set
        {
            field = value;
            Model.Changed();
        }
    }

    /// <summary>The column of dates that makes the table one of dates, over which functions of time reckon; null for others.</summary>
    public ModelColumn? DateColumn
    {
        get => dateColumn;
        set
        {
            dateColumn = value;
            Model.Changed();
        }
    }

    ModelColumn? dateColumn;

    public IReadOnlyList<ModelColumn> Columns => columns;
    public IReadOnlyList<ModelMeasure> Measures => measures;
    public IReadOnlyList<ModelHierarchy> Hierarchies => hierarchies;

    /// <summary>How many rows the table has.</summary>
    public int Rows => columns.Count == 0 ? 0 : columns.Max(c => c.Rows);

    /// <summary>The column of a name (case does not count); null where there is none.</summary>
    public ModelColumn? this[string name] => columns.Find(c => DataModel.Same(c.Name, name));

    /// <summary>
    /// Adds a column with its values, one for each row. Texts become what Excel's engine makes of them: they lose blanks at their end, and of those
    /// that differ in the case of letters only the first is kept.
    /// </summary>
    /// <exception cref="InvalidOperationException">There is one of the name, or the table has another number of rows.</exception>
    public ModelColumn AddColumn(string name, ModelData data)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(data);
        if (this[name] != null)
            throw new InvalidOperationException($"The table {Name} has a column {name}.");
        if (columns.Count > 0 && data.Count != Rows)
            throw new InvalidOperationException($"The table {Name} has {Rows} rows, the column {data.Count}.");
        var column = new ModelColumn(this, name, data.Loaded());
        columns.Add(column);
        Model.Changed();
        return column;
    }

    /// <summary>Adds a column of a file, whose values are read when they are asked for.</summary>
    internal ModelColumn AddColumn(string name, ModelType type, int rows, Func<ModelData> load)
    {
        var column = new ModelColumn(this, name, type, rows, load);
        columns.Add(column);
        return column;
    }

    /// <summary>Adds a measure: a formula in DAX, calculated for whatever cell of a pivot table asks for it.</summary>
    /// <exception cref="InvalidOperationException">The model has a measure of the name, or the table a column.</exception>
    public ModelMeasure AddMeasure(string name, string formula)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(formula);
        if (Model.Measure(name) != null || this[name] != null)
            throw new InvalidOperationException($"There is a measure or column {name}.");
        var measure = new ModelMeasure(this, name, formula);
        measures.Add(measure);
        Model.Changed();
        return measure;
    }

    /// <summary>Adds a hierarchy: columns from the coarsest to the finest, which pivot tables open level by level.</summary>
    public ModelHierarchy AddHierarchy(string name, params ReadOnlySpan<ModelColumn> levels)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        var hierarchy = new ModelHierarchy(this, name);
        foreach (var level in levels)
            hierarchy.Levels.Add(new ModelLevel(level.Name, level));
        hierarchies.Add(hierarchy);
        Model.Changed();
        return hierarchy;
    }

    /// <summary>Adds a calculated column: its values are those a formula in DAX gives for each row, and are there at once.</summary>
    /// <exception cref="DaxException">The formula is wrong, or has no value for a row; then there is no such column.</exception>
    /// <exception cref="InvalidOperationException">There is one of the name.</exception>
    public ModelColumn AddColumn(string name, string formula)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(formula);
        if (this[name] != null)
            throw new InvalidOperationException($"The table {Name} has a column {name}.");
        var column = AddColumn(name, Dax.Recalculation.Column(this, formula, name, DaxOptions.Default));
        column.Formula = formula;
        return column;
    }

    /// <summary>Takes over the columns its formula gives: those that are there get new values, others come and go.</summary>
    internal void Take((string Name, ModelData Data)[] made)
    {
        foreach (var column in columns.FindAll(c => c.Formula == null && !Array.Exists(made, m => DataModel.Same(m.Name, c.Name))))
        {
            foreach (var relationship in Model.Relationships.Where(r => r.From == column || r.To == column).ToArray())
                Model.Remove(relationship);
            columns.Remove(column);
        }
        for (var i = 0; i < made.Length; i++)
        {
            if (this[made[i].Name] is { } known)
                known.Data = made[i].Data;
            else
                columns.Insert(Math.Min(i, columns.Count), new ModelColumn(this, made[i].Name, made[i].Data.Loaded()));
        }
        // Columns that formulas add to the table are blank until they are calculated for its new rows.
        var rows = made.Length == 0 ? 0 : made[0].Data.Count;
        foreach (var column in columns)
        {
            if (column.Rows != rows)
                column.Data = ModelData.From(column.Type, Enumerable.Repeat(ModelValue.Blank, rows));
        }
        Model.Changed();
    }

    public void Remove(ModelColumn column) { columns.Remove(column); Model.Changed(); }
    public void Remove(ModelMeasure measure) { measures.Remove(measure); Model.Changed(); }
    public void Remove(ModelHierarchy hierarchy) { hierarchies.Remove(hierarchy); Model.Changed(); }

    public override string ToString() => Name;
}

/// <summary>A column of a table of the data model.</summary>
public sealed partial class ModelColumn
{
    ModelData? data;
    readonly ModelType type;
    readonly int rows;
    Func<ModelData>? load; // for values that are still in the file, until somebody asks for them
    Func<ModelData>? loaded; // what gave the values there are; null for others than the file's

    internal ModelColumn(ModelTable table, string name, ModelData data) => (Table, Name, this.data) = (table, name, data);

    /// <summary>A column of a file: its type and number of rows are known before its values are read.</summary>
    internal ModelColumn(ModelTable table, string name, ModelType type, int rows, Func<ModelData> load) =>
        (Table, Name, this.type, this.rows, this.load) = (table, name, type, rows, load);

    public ModelTable Table { get; }

    public string Name { get; internal set; }

    public ModelType Type => data?.Type ?? type;

    /// <summary>How many values it has.</summary>
    internal int Rows => data?.Count ?? rows;

    /// <summary>Its values, one for each row of the table; of a calculated column those calculated last. A file's are read when they are asked for.</summary>
    /// <exception cref="InvalidDataException">The file they are in is damaged.</exception>
    public ModelData Data
    {
        get
        {
            if (data == null)
            {
                data = load!();
                (loaded, load) = (load, null);
            }
            return data;
        }
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            (data, load, loaded) = (value.Loaded(), null, null);
            Table.Model.Changed();
        }
    }

    /// <summary>The values if somebody has asked for them or given them; null while they are only in the file.</summary>
    internal ModelData? LoadedData => data;

    /// <summary>For a calculated column its formula in DAX; null for one with data of its own.</summary>
    public string? Formula
    {
        get;
        set
        {
            field = value;
            Table.Model.Changed();
        }
    }

    /// <summary>How its values are shown, as the model writes formats ("#,0.00", "Short Date"); empty for the general one of its type.</summary>
    public string Format
    {
        get => format;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            format = value;
            Table.Model.Changed();
        }
    }

    string format = "";

    public string Description
    {
        get;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            field = value;
            Table.Model.Changed();
        }
    } = "";

    /// <summary>Whether field lists leave it out.</summary>
    public bool Hidden
    {
        get;
        set
        {
            field = value;
            Table.Model.Changed();
        }
    }

    /// <summary>The column by which its values are sorted ("Month" by "Month number"); null where they are sorted by themselves.</summary>
    public ModelColumn? SortBy
    {
        get;
        set
        {
            field = value;
            Table.Model.Changed();
        }
    }

    /// <summary>What its values are ("City", "WebUrl"); empty where nobody said.</summary>
    public string Category
    {
        get;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            field = value;
            Table.Model.Changed();
        }
    } = "";

    /// <summary>What the query or the database its values come from calls it; null where it has the same name there.</summary>
    public string? Source
    {
        get;
        set
        {
            field = value;
            Table.Model.Changed();
        }
    }

    public override string ToString() => $"{Table.Name}[{Name}]";
}

/// <summary>A measure of the data model: a formula in DAX.</summary>
public sealed partial class ModelMeasure
{
    string formula;

    internal ModelMeasure(ModelTable table, string name, string formula) => (Table, Name, this.formula) = (table, name, formula);

    /// <summary>The table that lists it; its formula may use any.</summary>
    public ModelTable Table { get; }

    public string Name { get; internal set; }

    /// <summary>The formula, without an equals sign ("SUM(Sales[Amount])").</summary>
    public string Formula
    {
        get => formula;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            formula = value;
            Table.Model.Changed();
        }
    }

    /// <summary>How its results are shown, as the model writes formats ("#,0.00", "0.0%"); empty for the general one.</summary>
    public string Format
    {
        get => format;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            format = value;
            Table.Model.Changed();
        }
    }

    string format = "";

    public string Description
    {
        get;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            field = value;
            Table.Model.Changed();
        }
    } = "";

    /// <summary>Whether field lists leave it out.</summary>
    public bool Hidden
    {
        get;
        set
        {
            field = value;
            Table.Model.Changed();
        }
    }

    /// <summary>What makes the measure a key figure with a goal and a state (a KPI); null for others.</summary>
    public ModelKpi? Kpi
    {
        get;
        set
        {
            field = value;
            Table.Model.Changed();
        }
    }

    /// <summary>
    /// Whether it was made for the values of a pivot table, as Excel makes "Sum of Amount" when a column is dragged there; lists of measures leave
    /// it out.
    /// </summary>
    public bool Implicit
    {
        get;
        set
        {
            field = value;
            Table.Model.Changed();
        }
    }

    public override string ToString() => $"[{Name}]";
}

/// <summary>
/// What a key figure adds to its measure: the goal, how good the value is compared with it, and the picture that shows this. To change something of
/// it a measure is given another one: <c>measure.Kpi = measure.Kpi with { Target = "[Budget]" }</c>.
/// </summary>
public sealed record ModelKpi
{
    /// <summary>The goal: a formula in DAX, or a number written as one.</summary>
    public string Target { get; init; } = "";

    /// <summary>The state: a formula in DAX giving -1 to 1 (as Excel writes it from the thresholds the user drags).</summary>
    public string Status { get; init; } = "";

    /// <summary>Whether the value rises or falls: a formula in DAX, or empty.</summary>
    public string Trend { get; init; } = "";

    /// <summary>The name of the set of pictures for the state ("Three Circles Colored").</summary>
    public string StatusPicture { get; init; } = "";

    /// <summary>The name of the set of pictures for the trend.</summary>
    public string TrendPicture { get; init; } = "";

    public string TargetFormat { get; init; } = "";
}

/// <summary>
/// A relationship: each row of the table of <see cref="From"/> belongs to the row of the table of <see cref="To"/> whose key it holds; a filter
/// on the latter filters the former.
/// </summary>
public sealed class ModelRelationship
{
    internal ModelRelationship(ModelColumn from, ModelColumn to) => (From, To) = (from, to);

    /// <summary>The column with the keys, in the table with many rows for one.</summary>
    public ModelColumn From { get; }

    /// <summary>The column whose values are unique.</summary>
    public ModelColumn To { get; }

    /// <summary>Whether filters follow it without a measure asking for it.</summary>
    public bool Active
    {
        get => active;
        set
        {
            active = value;
            From.Table.Model.Changed();
        }
    }

    bool active = true;

    public override string ToString() => $"{From} -> {To}";
}

/// <summary>A hierarchy of a table: columns a pivot table opens one after the other.</summary>
public sealed partial class ModelHierarchy
{
    internal ModelHierarchy(ModelTable table, string name) => (Table, Name, Levels) = (table, name, new ModelLevels(table.Model));

    public ModelTable Table { get; }
    public string Name { get; internal set; }

    public string Description
    {
        get;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            field = value;
            Table.Model.Changed();
        }
    } = "";

    /// <summary>Whether field lists leave it out.</summary>
    public bool Hidden
    {
        get;
        set
        {
            field = value;
            Table.Model.Changed();
        }
    }

    /// <summary>The levels, from the coarsest to the finest.</summary>
    public ModelLevels Levels { get; }

    public override string ToString() => $"{Table.Name}[{Name}]";
}

/// <summary>A level of a hierarchy: a column and what the level is called.</summary>
public sealed record ModelLevel(string Name, ModelColumn Column);

/// <summary>The levels of a hierarchy.</summary>
public sealed class ModelLevels : System.Collections.ObjectModel.Collection<ModelLevel>
{
    readonly DataModel model;

    internal ModelLevels(DataModel model) => this.model = model;

    public void AddRange(IEnumerable<ModelLevel> levels)
    {
        ArgumentNullException.ThrowIfNull(levels);
        foreach (var level in levels)
            Add(level);
    }

    protected override void InsertItem(int index, ModelLevel item)
    {
        ArgumentNullException.ThrowIfNull(item);
        base.InsertItem(index, item);
        model.Changed();
    }

    protected override void SetItem(int index, ModelLevel item)
    {
        ArgumentNullException.ThrowIfNull(item);
        base.SetItem(index, item);
        model.Changed();
    }

    protected override void RemoveItem(int index)
    {
        base.RemoveItem(index);
        model.Changed();
    }

    protected override void ClearItems()
    {
        base.ClearItems();
        model.Changed();
    }
}
