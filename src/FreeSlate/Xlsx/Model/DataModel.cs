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

    /// <summary>
    /// How long the name of a table, a column, a hierarchy or a level may be. Excel cuts the names of a sheet's tables and columns to this, and
    /// refuses a file with longer ones; names of measures may have 255 characters.
    /// </summary>
    internal const int LongestName = 100, LongestMeasure = 255;

    /// <summary>A name as Excel's engine takes it: it leaves out blanks at the ends of all but those of measures.</summary>
    /// <exception cref="InvalidOperationException">The name is too long.</exception>
    internal static string Named(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        name = name.Trim(' ', '\t', '\r', '\n');
        return name.Length <= LongestName ? name : throw new InvalidOperationException($"The name {name} has more than {LongestName} characters.");
    }

    /// <summary>The table of a name (case does not count); null where there is none.</summary>
    public ModelTable? this[string name] => tables.Find(t => Same(t.Name, name));

    /// <summary>The measure of a name (case does not count); null where there is none.</summary>
    public ModelMeasure? Measure(string name) => Measures.FirstOrDefault(m => Same(m.Name, name));

    /// <summary>Adds a table without columns. Blanks at the ends of its name are left out, here and with columns and hierarchies.</summary>
    /// <exception cref="InvalidOperationException">
    /// There is one of the name, it has more than 100 characters or a sign no table of a model has in its name, or it is "Measures", which all measures of a
    /// model stand under.
    /// </exception>
    public ModelTable AddTable(string name)
    {
        name = Named(name);
        if (this[name] != null)
            throw new InvalidOperationException($"The model has a table {name}.");
        // Excel refuses a file with such a table; the table Measures of a sheet it calls "A" in the model.
        if (Same(name, "Measures") || name.AsSpan().IndexOfAny(Signs) >= 0)
            throw new InvalidOperationException($"A table of a data model cannot be called {name}.");
        return Add(name);
    }

    /// <summary>Adds a table as a file has it.</summary>
    internal ModelTable Add(string name)
    {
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
        name = Named(name);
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
    /// <exception cref="InvalidOperationException">
    /// The columns are of one table, of different types, or related already; the second has a value twice, or blanks; relationships lead from the
    /// second table to the first; or active ones lead from the first to the second on another way.
    /// </exception>
    public ModelRelationship Relate(ModelColumn from, ModelColumn to, bool active = true)
    {
        ArgumentNullException.ThrowIfNull(from);
        ArgumentNullException.ThrowIfNull(to);
        if (from.Table == to.Table)
            throw new InvalidOperationException("A relationship joins two tables.");
        if (from.Type != to.Type)
            throw new InvalidOperationException($"The columns {from} and {to} are of different types.");
        if (relationships.Exists(r => r.From == from && r.To == to))
            throw new InvalidOperationException($"The columns {from} and {to} are related already.");
        if (to.KeyFault is { } fault)
            throw new InvalidOperationException(fault);
        // Excel refuses a file whose relationships go in a circle, active or not.
        if (Led(to.Table, _ => true).Contains(from.Table))
            throw new InvalidOperationException($"Relationships lead from the table {to.Table.Name} to {from.Table.Name} already.");
        if (active)
            CheckWays(from.Table, to.Table, null);
        return Add(from, to, active);
    }

    /// <summary>Adds a relationship as a file has it.</summary>
    internal ModelRelationship Add(ModelColumn from, ModelColumn to, bool active)
    {
        var relationship = new ModelRelationship(from, to, active);
        relationships.Add(relationship);
        Changed();
        return relationship;
    }

    /// <summary>
    /// Makes sure that an active relationship between two tables does not open a second way between any. Excel does not make such a relationship
    /// active, and a file that has it gives errors where a filter could take both ways (measured with one from A to C beside those from A to B and
    /// from B to C).
    /// </summary>
    internal void CheckWays(ModelTable from, ModelTable to, ModelRelationship? itself)
    {
        bool IsActive(ModelRelationship r) => r.Active && r != itself;
        var ends = Led(to, IsActive);
        foreach (var start in Led(from, IsActive, true))
        {
            if (Led(start, IsActive).FirstOrDefault(ends.Contains) is { } end)
                throw new InvalidOperationException($"Active relationships lead from the table {start.Name} to {end.Name} already; the one from {from.Name} to {to.Name} cannot be active too.");
        }
    }

    /// <summary>The tables relationships lead to from a table, that one among them; or, going back, those they come from.</summary>
    HashSet<ModelTable> Led(ModelTable table, Func<ModelRelationship, bool> which, bool back = false)
    {
        var found = new HashSet<ModelTable> { table };
        var open = new Queue<ModelTable>(found);
        while (open.TryDequeue(out var next))
        {
            foreach (var relationship in relationships.Where(which))
            {
                ModelTable from = relationship.From.Table, to = relationship.To.Table;
                if ((back ? to : from) == next && found.Add(back ? from : to))
                    open.Enqueue(back ? from : to);
            }
        }
        return found;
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

    /// <summary>
    /// What it is called where they come from: the workbook's table ("Sales") or range ("Data!$A$1:$C$4"), where it is now; the query, the table of
    /// the database, or the statement where one gives its rows.
    /// </summary>
    public string? Source
    {
        get => SourceKind == ModelSourceKind.Worksheet && Model.Book?.ModelPlace(this) is { } place ? place.EndsWith("[]", StringComparison.Ordinal) ? place[..^2] : place : SaidSource;
        set
        {
            SaidSource = value;
            Model.Changed();
        }
    }

    /// <summary>The source as it was given or read.</summary>
    internal string? SaidSource { get; set; }

    /// <summary>For a table from outside of the workbook what is asked of its source, as a rule in SQL ("SELECT [Goods].*   FROM [Goods]"); null for others.</summary>
    public string? Command
    {
        get;
        internal set
        {
            field = value;
            Model.Changed();
        }
    }

    /// <summary>How that source is reached, as its provider reads it, a password included; null where the model does not tell.</summary>
    internal string? Reached
    {
        get;
        set
        {
            field = value;
            Model.Changed();
        }
    }

    /// <summary>
    /// The column of dates that makes the table one of dates, over which functions of time reckon; null for others. A refresh may bring a day twice
    /// later, which Excel leaves as it is.
    /// </summary>
    /// <exception cref="InvalidOperationException">It is no column of dates of the table, has a day twice, or a row without one.</exception>
    public ModelColumn? DateColumn
    {
        get => dateColumn;
        set
        {
            if (value != null && (value.Table != this || value.Type != ModelType.Date))
                throw new InvalidOperationException($"The table {Name} cannot have its dates in {value}, which is no column of dates in it.");
            if (value?.Repeated is { } fault)
                throw new InvalidOperationException($"The table {Name} cannot have its dates in {value}, which has {fault}.");
            dateColumn = value;
            Model.Changed();
        }
    }

    /// <summary>The column of dates, whatever is in it: that of a file, or of a step taken back.</summary>
    internal ModelColumn? dateColumn;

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
    /// <exception cref="InvalidOperationException">
    /// The table has a column, measure or hierarchy of the name, or another number of rows; or the name has more than 100 characters.
    /// </exception>
    public ModelColumn AddColumn(string name, ModelData data) => AddColumn(name, data, null);

    ModelColumn AddColumn(string name, ModelData data, string? formula)
    {
        name = Free(name);
        ArgumentNullException.ThrowIfNull(data);
        if (columns.Count > 0 && data.Count != Rows)
            throw new InvalidOperationException($"The table {Name} has {Rows} rows, the column {data.Count}.");
        var column = new ModelColumn(this, name, data.Loaded(formula != null)) { Formula = formula };
        columns.Add(column);
        Model.Changed();
        return column;
    }

    /// <summary>A name for a column as the engine takes it, where nothing in the table is called so: Excel refuses a file with two things of a name.</summary>
    string Free(string name)
    {
        name = DataModel.Named(name);
        if (this[name] != null)
            throw new InvalidOperationException($"The table {Name} has a column {name}.");
        if (measures.Exists(m => DataModel.Same(m.Name, name)))
            throw new InvalidOperationException($"The table {Name} has a measure {name}.");
        if (hierarchies.Exists(h => DataModel.Same(h.Name, name)))
            throw new InvalidOperationException($"The table {Name} has a hierarchy {name}.");
        return name;
    }

    /// <summary>Adds a column of a file, whose values are read when they are asked for.</summary>
    internal ModelColumn AddColumn(string name, ModelType type, int rows, Func<ModelData> load)
    {
        var column = new ModelColumn(this, name, type, rows, load);
        columns.Add(column);
        return column;
    }

    /// <summary>Adds a measure: a formula in DAX, calculated for whatever cell of a pivot table asks for it.</summary>
    /// <exception cref="InvalidOperationException">
    /// The model has a measure of the name, or the table a column; or the name has more than 255 characters; or the formula cannot be read
    /// (<see cref="DaxException"/>), or needs the measure itself. Names in it that are not in the model are no reason, as in Excel.
    /// </exception>
    public ModelMeasure AddMeasure(string name, string formula)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(formula);
        if (Model.Measure(name) != null || this[name] != null)
            throw new InvalidOperationException($"There is a measure or column {name}.");
        if (name.Length > DataModel.LongestMeasure)
            throw new InvalidOperationException($"The name {name} has more than {DataModel.LongestMeasure} characters.");
        return AddRead(name, Model.Checked(name, formula));
    }

    /// <summary>Adds a measure as a file has it.</summary>
    internal ModelMeasure AddRead(string name, string formula)
    {
        var measure = new ModelMeasure(this, name, formula);
        measures.Add(measure);
        Model.Changed();
        return measure;
    }

    /// <summary>Adds a hierarchy: columns from the coarsest to the finest, which pivot tables open level by level.</summary>
    /// <exception cref="InvalidOperationException">The table has a hierarchy or a column of the name, or it has more than 100 characters.</exception>
    public ModelHierarchy AddHierarchy(string name, params ReadOnlySpan<ModelColumn> levels)
    {
        name = DataModel.Named(name);
        if (this[name] != null || hierarchies.Exists(h => DataModel.Same(h.Name, name)))
            throw new InvalidOperationException($"The table {Name} has a hierarchy or column {name}.");
        return AddRead(name, levels);
    }

    /// <summary>Adds a hierarchy as a file has it.</summary>
    internal ModelHierarchy AddRead(string name, params ReadOnlySpan<ModelColumn> levels)
    {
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
        name = Free(name);
        ArgumentNullException.ThrowIfNull(formula);
        return AddColumn(name, Dax.Recalculation.Column(this, formula, name, DaxOptions.Default), formula);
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
                columns.Insert(Math.Min(i, columns.Count), new ModelColumn(this, made[i].Name, made[i].Data.Loaded(true)));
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

    /// <summary>
    /// Takes a column out, with its relationships and its levels in hierarchies. Formulas that name it stay as they are. One that a sheet or a query
    /// fills is back after the next refresh.
    /// </summary>
    public void Remove(ModelColumn column)
    {
        if (!columns.Remove(column))
            return;
        Forget(column);
        Model.Changed();
    }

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
            (data, load, loaded) = (value.Loaded(Formula != null || Table.Formula != null), null, null);
            Table.Model.Changed();
        }
    }

    /// <summary>The values if somebody has asked for them or given them; null while they are only in the file.</summary>
    internal ModelData? LoadedData => data;

    /// <summary>For a calculated column its formula in DAX; null for one with data of its own.</summary>
    public string? Formula
    {
        get => formula;
        set
        {
            formula = value;
            Table.Model.Changed();
        }
    }

    string? formula;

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

    /// <summary>
    /// The column by which its values are sorted ("Month" by "Month number"); null where they are sorted by themselves. Where a refresh brings another
    /// value for one there already is, that of the first row counts, as in Excel (measured with members of a pivot table).
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// It is of another table, is calculated from this one, or has more than one value for one of this column's.
    /// </exception>
    public ModelColumn? SortBy
    {
        get => sortBy;
        set
        {
            if (value != null)
                CheckOrder(value);
            sortBy = value;
            Table.Model.Changed();
        }
    }

    /// <summary>The column it is sorted by, whatever is in it: that of a file, or of a step taken back.</summary>
    internal ModelColumn? sortBy;

    void CheckOrder(ModelColumn by)
    {
        if (by.Table != Table || by == this)
            throw new InvalidOperationException($"The column {this} can only be sorted by another one of its table.");
        if (Storage.ModelCircles.Needs(by, this))
            throw new InvalidOperationException($"The column {this} cannot be sorted by {by}, which is calculated from it.");
        ModelData own = Data, others = by.Data;
        var keys = new int[own.Distinct.Length];
        for (var row = 0; row < Math.Min(own.Count, others.Count); row++)
        {
            ref var key = ref keys[own.Codes[row]];
            if (key != 0 && key != others.Codes[row] + 1)
                throw new InvalidOperationException($"The column {this} cannot be sorted by {by}, which has more than one value for {own.Distinct[own.Codes[row]]}.");
            key = others.Codes[row] + 1;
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
    string name, formula;

    internal ModelMeasure(ModelTable table, string name, string formula) => (Table, this.name, this.formula) = (table, name, formula);

    /// <summary>The table that lists it; its formula may use any.</summary>
    public ModelTable Table { get; }

    /// <summary>What it is called. Formulas that name it keep the name they have, as in Excel, where such a measure has no value then.</summary>
    /// <exception cref="InvalidOperationException">The model has a measure of the name, or the table a column; or it has more than 255 characters.</exception>
    public string Name
    {
        get => name;
        set
        {
            ArgumentException.ThrowIfNullOrEmpty(value);
            if (Table.Model.Measure(value) is { } other && other != this || Table[value] != null)
                throw new InvalidOperationException($"There is a measure or column {value}.");
            if (value.Length > DataModel.LongestMeasure)
                throw new InvalidOperationException($"The name {value} has more than {DataModel.LongestMeasure} characters.");
            name = value;
            Table.Model.Changed();
        }
    }

    /// <summary>The formula, without an equals sign ("SUM(Sales[Amount])").</summary>
    /// <exception cref="InvalidOperationException">It cannot be read (<see cref="DaxException"/>), or needs the measure itself.</exception>
    public string Formula
    {
        get => formula;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            formula = Table.Model.Checked(name, value);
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
        get => kpi;
        set
        {
            kpi = value;
            if (value != null)
                value.Model = Table.Model;
            Table.Model.Changed();
        }
    }

    ModelKpi? kpi;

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
/// <remarks>
/// Those of files that Power Pivot wrote are kept as it wrote them. For one made here Excel finds measures in the workbook that no list shows, called
/// "_Revenue Goal", "_Revenue Status" and "_Revenue Trend"; that they belong to the measure Revenue only this engine reads from it.
/// </remarks>
public sealed record ModelKpi
{
    string target = "", status = "", trend = "", targetFormat = "";

    /// <summary>The model a measure has it in, which counts its changes.</summary>
    internal DataModel? Model;

    /// <summary>The goal: a formula in DAX, or a number written as one.</summary>
    public string Target { get => target; set => Set(ref target, value); }

    /// <summary>The state: a formula in DAX giving -1 to 1 (as Excel writes it from the thresholds the user drags).</summary>
    public string Status { get => status; set => Set(ref status, value); }

    /// <summary>Whether the value rises or falls: a formula in DAX, or empty.</summary>
    public string Trend { get => trend; set => Set(ref trend, value); }

    /// <summary>The name of the set of pictures for the state ("Three Circles Colored").</summary>
    public string StatusPicture { get; init; } = "";

    /// <summary>The name of the set of pictures for the trend.</summary>
    public string TrendPicture { get; init; } = "";

    public string TargetFormat { get => targetFormat; set => Set(ref targetFormat, value); }

    void Set(ref string text, string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        text = value;
        Model?.Changed();
    }
}

/// <summary>
/// A relationship: each row of the table of <see cref="From"/> belongs to the row of the table of <see cref="To"/> whose key it holds; a filter
/// on the latter filters the former.
/// </summary>
public sealed class ModelRelationship
{
    internal ModelRelationship(ModelColumn from, ModelColumn to, bool active) => (From, To, this.active) = (from, to, active);

    /// <summary>The column with the keys, in the table with many rows for one.</summary>
    public ModelColumn From { get; }

    /// <summary>The column whose values are unique.</summary>
    public ModelColumn To { get; }

    /// <summary>Whether filters follow it without a measure asking for it.</summary>
    /// <exception cref="InvalidOperationException">Active relationships lead from the one table to the other on another way.</exception>
    public bool Active
    {
        get => active;
        set
        {
            if (value && !active)
                From.Table.Model.CheckWays(From.Table, To.Table, this);
            active = value;
            From.Table.Model.Changed();
        }
    }

    bool active;

    /// <summary>Makes it again what it was, whatever ways the others open.</summary>
    internal void Restore(bool was) => active = was;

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
