using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model;

/// <summary>A column of a table that a query gives.</summary>
/// <param name="Name">What it is called: "Sales[Amount]" for one of the model, "[Total]" for one the query makes.</param>
/// <param name="Type">The type of its values; null where they are of several types.</param>
/// <param name="Format">How its values are shown: the format of the column or measure they come from; empty for the general one.</param>
/// <param name="Source">The column of the model the values come from; null for what the query makes.</param>
public sealed record DaxColumn(string Name, ModelType? Type, string Format, ModelColumn? Source);

/// <summary>A table that a query gives: its columns and its rows of values.</summary>
public sealed class DaxTable
{
    readonly ModelValue[][] values;
    readonly Culture culture;

    internal DaxTable(IReadOnlyList<DaxColumn> columns, ModelValue[][] values, int rows, Culture culture) => (Columns, this.values, Rows, this.culture) = (columns, values, rows, culture);

    public IReadOnlyList<DaxColumn> Columns { get; }

    /// <summary>How many rows there are.</summary>
    public int Rows { get; }

    /// <summary>A value by its row and column, counted from 0.</summary>
    public ModelValue this[int row, int column] => values[column][row];

    /// <summary>All values of a column.</summary>
    public ReadOnlySpan<ModelValue> Values(int column) => values[column];

    /// <summary>A value as its column shows it: with the column's format, in the model's language.</summary>
    public string Text(int row, int column) => DaxFormat.Show(this[row, column], Columns[column].Format, culture);
}
