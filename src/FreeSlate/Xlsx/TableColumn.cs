using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>What the row of totals says of a table's column.</summary>
public enum TotalsFunction
{
    None,
    Sum,
    Average,
    /// <summary>How many cells hold something.</summary>
    Count,
    /// <summary>How many cells hold a number.</summary>
    CountNumbers,
    Min,
    Max,
    StdDev,
    Var,
    /// <summary>A formula of one's own (<see cref="TableColumn.TotalsFormula"/>).</summary>
    Custom,
}

/// <summary>A column of a table: the name its header cell shows and formulas use, its formula, what the row of totals says of it.</summary>
public sealed class TableColumn
{
    string name = "";
    int index;
    string? formula, totalsFormula, label;
    TotalsFunction function;

    internal TableColumn(Table table, int id) => (Table, Id) = (table, id);

    public Table Table { get; }

    /// <summary>The number the table's part keeps for the column, which stays its own.</summary>
    internal int Id { get; }

    /// <summary>The name as it was read last, without asking whether the table changed since.</summary>
    internal string Known => name;

    /// <summary>The column's place in the table, counted from zero; -1 for a column the table has no more.</summary>
    public int Index => Fresh.index;

    /// <summary>
    /// The column's name, which its header cell shows. A new one takes the place of the old in all formulas of the
    /// workbook; a column that has the name already gets a number behind it (Price2).
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet is protected, or the column is gone.</exception>
    public string Name
    {
        get => Fresh.name;
        set => TableEditor.RenameColumn(Current, value);
    }

    /// <summary>The cells of the column: header, data and total.</summary>
    public RangeRef Range => Down(Table.Range);

    /// <summary>The cells of the column's data.</summary>
    public RangeRef DataRange => Down(Table.DataRange);

    /// <summary>
    /// The formula of a calculated column, without the equals sign, as files write it (Sales[[#This Row],[Qty]]*2), its
    /// relative references seen from the first row of data; null for a column without one. A new formula goes into all
    /// cells of the column's data; null leaves them as they are.
    /// </summary>
    /// <exception cref="FormatException">The text is no formula.</exception>
    /// <exception cref="InvalidOperationException">The sheet is protected, or the column is gone.</exception>
    public string? Formula
    {
        get => Fresh.formula;
        set => TableEditor.SetFormula(Current, value);
    }

    /// <summary>What the row of totals says of the column; it is kept while the row is not shown.</summary>
    /// <exception cref="ArgumentException">The function is <see cref="TotalsFunction.Custom"/>, which <see cref="TotalsFormula"/> sets.</exception>
    /// <exception cref="InvalidOperationException">The sheet is protected, or the column is gone.</exception>
    public TotalsFunction TotalsFunction
    {
        get => Fresh.function;
        set
        {
            if (value == TotalsFunction.Custom)
                throw new ArgumentException($"A formula of one's own is given by {nameof(TotalsFormula)}.", nameof(value));
            TableEditor.SetTotal(Current, value, null, null);
        }
    }

    /// <summary>The text the row of totals shows in the column in place of a total; null for none.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected, or the column is gone.</exception>
    public string? TotalsLabel
    {
        get => Fresh.label;
        set => TableEditor.SetTotal(Current, TotalsFunction.None, value, null);
    }

    /// <summary>The formula of the column's total, without the equals sign, as files write it: that of its function, or one of its own; null for none.</summary>
    /// <exception cref="FormatException">The text is no formula.</exception>
    /// <exception cref="InvalidOperationException">The sheet is protected, or the column is gone.</exception>
    public string? TotalsFormula
    {
        get => Fresh.function is var said && said == TotalsFunction.Custom ? totalsFormula : TableEditor.Total(this, said);
        set => TableEditor.SetTotal(Current, value == null ? TotalsFunction.None : TotalsFunction.Custom, null, value);
    }

    /// <summary>Takes the column out of the table with its cells; those right of the table move on. References to it become #REF!. A table loses with its only column itself.</summary>
    /// <exception cref="InvalidOperationException">Cells to the right cannot follow, the sheet is protected, or the column is gone.</exception>
    public void Delete() => TableEditor.DeleteColumn(Current);

    RangeRef Down(RangeRef range)
    {
        var column = range.Column + (Index is >= 0 and var at ? at : throw new InvalidOperationException($"The table has no column {name} any more."));
        return range with { Column = column, LastColumn = column };
    }

    /// <summary>Whether the cells of a calculated column hold their formula as dynamic array formulas, which fill one cell each in a table.</summary>
    internal bool Dynamic { get; private set; }

    TableColumn Fresh
    {
        get
        {
            Table.Sheet.Workbook.ReadTables();
            return this;
        }
    }

    TableColumn Current => Table.Current.Columns.Contains(this) ? this : throw new InvalidOperationException($"The table has no column {name} any more.");

    /// <summary>Takes what the table's part says of the column.</summary>
    internal void Load(XElement element, int index)
    {
        var main = element.Name.Namespace;
        this.index = index;
        name = XString.Decode((string?)element.Attribute("name") ?? "");
        formula = (string?)element.Element(main + "calculatedColumnFormula") is { Length: > 0 } calculated ? calculated : null;
        Dynamic = formula != null && (string?)element.Element(main + "calculatedColumnFormula")!.Attribute("array") is "1" or "true";
        totalsFormula = (string?)element.Element(main + "totalsRowFormula") is { Length: > 0 } total ? total : null;
        label = (string?)element.Attribute("totalsRowLabel") is { } text ? XString.Decode(text) : null;
        function = Array.IndexOf(TableEditor.FunctionWords, (string?)element.Attribute("totalsRowFunction") ?? "none") is >= 0 and var at ? (TotalsFunction)at : TotalsFunction.None;
    }

    /// <summary>The table has the column no more.</summary>
    internal void Gone() => index = -1;

    public override string ToString() => $"{Table.Name}[{Name}]";
}
