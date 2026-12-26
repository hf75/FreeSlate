namespace FreeSlate.Xlsx.Queries;

/// <summary>What the values of a column from outside are, which says how its cells show them.</summary>
public enum SourceType : byte
{
    /// <summary>Anything: each value is written as what it is, without a format.</summary>
    Any,
    Text,
    Number,
    WholeNumber,
    /// <summary>A number kept with its decimal digits, percentages among them, which Excel's files do not tell apart.</summary>
    Decimal,
    Currency,
    Logical,
    Date,
    DateTime,
    /// <summary>A date and time with the distance of its zone; a cell shows its own clock's time.</summary>
    DateTimeZone,
    Time,
    Duration,
    /// <summary>Something no cell can show, as bytes, lists, records, tables, functions: the column is left out.</summary>
    Hidden,
}

/// <summary>A column of a table from outside.</summary>
/// <param name="Name">Its name, which the sheet's column gets.</param>
public sealed record SourceColumn(string Name, SourceType Type = SourceType.Any)
{
    /// <summary>The number Excel notes for the type of a query's column, where it tells more types apart than there are here; null for the usual one.</summary>
    internal byte? Code { get; init; }
}

/// <summary>A column of a table from outside that holds keys of another table there.</summary>
/// <param name="Column">The column with the keys.</param>
/// <param name="Table">The name of the other table, as the connection's command names it.</param>
/// <param name="Key">The column there whose values are unique.</param>
public sealed record SourceReference(string Column, string Table, string Key);

/// <summary>An error in place of a value of a table from outside: its cell stays empty, and the rows with errors are counted.</summary>
public sealed record SourceError(string Message);

/// <summary>
/// A table that comes from outside the workbook, a query's result or what a connection's source answers: the names and
/// types of its columns and its rows. Its values are plain ones: null (or DBNull), string, bool, numbers of any type,
/// DateTime, DateOnly, TimeOnly, DateTimeOffset, TimeSpan, <see cref="SourceError"/>.
/// </summary>
public sealed class SourceTable(IReadOnlyList<SourceColumn> columns, IEnumerable<object?[]> rows)
{
    /// <summary>The names and types of its columns, in their order.</summary>
    public IReadOnlyList<SourceColumn> Columns { get; } = columns;

    /// <summary>The rows, each with a value for every column; they are gone through once.</summary>
    public IEnumerable<object?[]> Rows { get; } = rows;

    /// <summary>What kind of value the table was made of, where a query gave no table but, say, a number.</summary>
    public QueryResult Result { get; init; } = QueryResult.Table;

    /// <summary>
    /// The columns by which its rows belong to those of other tables of the same source, as a database's foreign keys say. Tables that are loaded into the
    /// data model together are related by them, where that is wanted (<see cref="LoadPlace.RelatedModel"/>).
    /// </summary>
    public IReadOnlyList<SourceReference> References { get; init; } = [];
}

/// <summary>What calculates the queries of a workbook.</summary>
public interface IQueryEvaluator
{
    /// <summary>
    /// The table a query gives. A value that is no table is made one as Excel does it: a single value and a list one column
    /// named like the query, a record two columns Name and Value.
    /// </summary>
    /// <param name="workbook">The workbook, whose tables and names queries can read.</param>
    /// <param name="query">The query's name.</param>
    /// <exception cref="Exception">The query ends in an error: its message is what the user reads.</exception>
    ValueTask<SourceTable> Evaluate(Workbook workbook, string query, CancellationToken cancel);
}
