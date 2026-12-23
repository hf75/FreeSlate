namespace FreeSlate.Xlsx.Model;

/// <summary>
/// A filter that formulas of a data model are calculated under, as a cell of a pivot table has one for each field: values of a column, values of
/// several columns that stand together, or whatever CALCULATE takes. Of several filters all hold.
/// </summary>
public sealed class DaxFilter
{
    DaxFilter(ModelColumn[] columns, ModelValue[][] rows, string? argument) => (Columns, Rows, Argument) = (columns, rows, argument);

    /// <summary>The columns filtered; none for a filter written in DAX.</summary>
    internal ModelColumn[] Columns { get; }

    /// <summary>The values left to see, one for each column.</summary>
    internal ModelValue[][] Rows { get; }

    internal string? Argument { get; }

    /// <summary>Only rows with one of some values in a column; without a value no row at all. A value of another type is converted to the column's.</summary>
    public static DaxFilter Of(ModelColumn column, params IEnumerable<ModelValue> values)
    {
        ArgumentNullException.ThrowIfNull(column);
        ArgumentNullException.ThrowIfNull(values);
        return new DaxFilter([column], [.. values.Select(v => new[] { v })], null);
    }

    /// <summary>Only rows whose values in several columns stand together in the list: Red of 2022 and Blue of 2023, but not Red of 2023.</summary>
    /// <exception cref="ArgumentException">A row of the list has another number of values than there are columns.</exception>
    public static DaxFilter Of(IEnumerable<ModelColumn> columns, IEnumerable<IReadOnlyList<ModelValue>> rows)
    {
        ArgumentNullException.ThrowIfNull(columns);
        ArgumentNullException.ThrowIfNull(rows);
        ModelColumn[] all = [.. columns];
        ModelValue[][] list = [.. rows.Select(r => r.ToArray())];
        if (all.Length == 0 || Array.Exists(list, r => r.Length != all.Length))
            throw new ArgumentException("Each row of the filter has one value for each of its columns.", nameof(rows));
        return new DaxFilter(all, list, null);
    }

    /// <summary>What an argument of CALCULATE says: "Products[Price] > 10", "TREATAS({2023}, Dates[Year])", "USERELATIONSHIP(Sales[ShipDate], Dates[Date])".</summary>
    public static DaxFilter Of(string argument)
    {
        ArgumentException.ThrowIfNullOrEmpty(argument);
        return new DaxFilter([], [], argument);
    }

    public override string ToString() => Argument ?? $"{string.Join(", ", Columns.Select(c => c.ToString()))}: {Rows.Length}";
}
