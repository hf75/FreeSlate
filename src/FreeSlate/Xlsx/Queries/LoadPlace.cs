namespace FreeSlate.Xlsx.Queries;

/// <summary>Where the rows of a query or a connection go, as Excel's dialogs "Load To" and "Import Data" ask.</summary>
public sealed class LoadPlace
{
    internal enum Kinds { NewSheet, Table, Range, PivotTable, ConnectionOnly, Model }

    LoadPlace(Kinds kind, Worksheet? sheet = null, CellRef cell = default, string? name = null, Action<QueryTable>? settings = null) =>
        (Kind, Sheet, Cell, Name, Settings) = (kind, sheet, cell, name, settings);

    internal Kinds Kind { get; }

    /// <summary>The sheet; null for a new one.</summary>
    internal Worksheet? Sheet { get; }

    internal CellRef Cell { get; }

    internal string? Name { get; }

    internal Action<QueryTable>? Settings { get; }

    /// <summary>
    /// The same place with something set on its table or range before the rows come, as the button Properties of Excel's
    /// dialog "Import Data" does: <c>LoadPlace.Range(sheet, cell).With(t => t.Headers = false)</c>.
    /// </summary>
    public LoadPlace With(Action<QueryTable> settings) => new(Kind, Sheet, Cell, Name, settings) { IsRelated = IsRelated };

    /// <summary>A table on a sheet of its own, named like the query and put before the one in front, as Excel loads a query.</summary>
    public static LoadPlace NewSheet { get; } = new(Kinds.NewSheet);

    /// <summary>
    /// A table that begins in a cell. What stands there makes room: rows and columns are put in as Excel puts them in.
    /// </summary>
    /// <param name="cell">The cell of the first header ("B3").</param>
    /// <param name="name">The table's name; null for one after the query's or the connection's.</param>
    public static LoadPlace Table(Worksheet sheet, string cell, string? name = null) => Table(sheet, CellRef.Parse(cell), name);

    /// <inheritdoc cref="Table(Worksheet, string, string?)"/>
    public static LoadPlace Table(Worksheet sheet, CellRef cell, string? name = null) => new(Kinds.Table, Checked(sheet, cell), cell, name);

    /// <summary>A plain range that begins in a cell, as Excel had before there were tables; text files and pages can go nowhere else.</summary>
    public static LoadPlace Range(Worksheet sheet, string cell) => Range(sheet, CellRef.Parse(cell));

    /// <inheritdoc cref="Range(Worksheet, string)"/>
    public static LoadPlace Range(Worksheet sheet, CellRef cell) => new(Kinds.Range, Checked(sheet, cell), cell);

    /// <summary>A pivot table that begins in a cell and summarizes the rows, which no sheet shows.</summary>
    /// <param name="sheet">The sheet; null for a new one.</param>
    /// <param name="cell">The cell the report begins in ("A3").</param>
    /// <param name="name">The pivot table's name; null for the next one free.</param>
    public static LoadPlace PivotTable(Worksheet? sheet, string cell, string? name = null) => PivotTable(sheet, CellRef.Parse(cell), name);

    /// <inheritdoc cref="PivotTable(Worksheet?, string, string?)"/>
    public static LoadPlace PivotTable(Worksheet? sheet, CellRef cell, string? name = null) => new(Kinds.PivotTable, sheet == null ? null : Checked(sheet, cell), cell, name);

    /// <summary>Nowhere: other queries use it. The tables a query filled are taken away.</summary>
    public static LoadPlace ConnectionOnly { get; } = new(Kinds.ConnectionOnly);

    /// <summary>
    /// The workbook's data model. The command of a connection names the tables of its source ("Goods","Orders") or is a statement whose rows are a table.
    /// </summary>
    public static LoadPlace Model { get; } = new(Kinds.Model);

    /// <summary>
    /// The workbook's data model, where the tables of a connection are related to each other as the source says (<see cref="SourceTable.References"/>):
    /// "Import relationships between selected tables".
    /// </summary>
    public static LoadPlace RelatedModel { get; } = new(Kinds.Model) { IsRelated = true };

    /// <summary>Whether tables of the model are related as their source says.</summary>
    internal bool IsRelated { get; private init; }

    static Worksheet Checked(Worksheet sheet, CellRef cell)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        if (!cell.IsValid)
            throw new ArgumentOutOfRangeException(nameof(cell), cell, "The sheet has no such cell.");
        return sheet.HasCells ? sheet : throw new ArgumentException($"{sheet.Name} is no sheet of cells.", nameof(sheet));
    }
}
