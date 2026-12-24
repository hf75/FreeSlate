using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// What a query or one of its steps gives, as Excel's query editor shows it: the first rows of a table with its columns, the
/// items of a list, the fields of a record, a single value, or the error it ends in. It shows the state of the moment
/// it was made and does not change with the query.
/// </summary>
public sealed class QueryPreview
{
    /// <summary>The query.</summary>
    public required Query Query { get; init; }

    /// <summary>The step that is shown; null for the result of a query without steps, and for what lies in a cell.</summary>
    public string? Step { get; init; }

    /// <summary>The expression over the query's steps that gives what is shown: #"Changed Type", or Source{0}[Content] for what lies in a cell.</summary>
    public required string Formula { get; init; }

    /// <summary>What is shown: a table, a list, a record, or a value of its own.</summary>
    public QueryResult Kind { get; init; }

    /// <summary>The error the step ends in; null where it ends in none. Errors in cells are there (<see cref="PreviewCell.Error"/>).</summary>
    public PreviewError? Error { get; init; }

    /// <summary>The value where it is no table, list or record; null for these and for an error.</summary>
    public PreviewCell? Value { get; init; }

    /// <summary>The columns of a table; a list has one of its items, a record its names and its values. None for a single value.</summary>
    public IReadOnlyList<PreviewColumn> Columns { get; init; } = [];

    /// <summary>The rows, each with a cell for every column.</summary>
    public IReadOnlyList<IReadOnlyList<PreviewCell>> Rows { get; init; } = [];

    /// <summary>Whether there are more rows than those shown.</summary>
    public bool HasMore { get; init; }

    /// <summary>How many rows there are, where the profiles of all rows were asked for or all are shown; null where nobody counted.</summary>
    public long? Count { get; init; }

    /// <summary>When it was made, by the clock of the workbook.</summary>
    public DateTime Time { get; init; }

    /// <summary>The names of the columns that tell the rows apart where the table says so: a workbook's list of sheets does.</summary>
    internal IReadOnlyList<int> Key { get; init; } = [];

    /// <summary>
    /// The expression that leads into a cell, as the editor writes it for a click on one that holds a table, a list, a record
    /// or the like: Source{[Name="Sales"]}[Content] where the table says what tells its rows apart, else by the place of the row,
    /// #"Added Custom"{0}[Custom]; an item of a list Source{0}, a field of a record Source[Name]. A new step with this expression
    /// (<see cref="QuerySteps.Add(string, string, QueryStep?)"/>) goes there.
    /// </summary>
    public string Link(int row, int column)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(row);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(row, Rows.Count);
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(column, Columns.Count);
        return Kind switch
        {
            QueryResult.List => $"{Formula}{{{row}}}",
            QueryResult.Record => $"{Formula}[{MashupNames.FieldText(Rows[row][0].Text)}]",
            _ => $"{Formula}{Place(row)}[{MashupNames.FieldText(Columns[column].Name)}]",
        };
    }

    /// <summary>What finds a row again: the values of the key where each is a plain one and no other row shown has the same, else its place.</summary>
    string Place(int row)
    {
        var cells = Rows[row];
        if (Key.Count > 0 && Key.All(k => cells[k].Literal != null) && Rows.Count(r => Key.All(k => r[k].Literal == cells[k].Literal)) == 1)
            return "{[" + string.Join(",", Key.Select(k => $"{MashupNames.FieldText(Columns[k].Name)}={cells[k].Literal}")) + "]}";
        return $"{{{row}}}";
    }

    /// <summary>A preview of what lies in a cell (<see cref="Link"/>).</summary>
    /// <param name="row">The cell's row among those shown, from 0.</param>
    /// <param name="column">Its column, from 0.</param>
    /// <param name="options">What the preview is to show; null for the usual.</param>
    /// <param name="cancel">Ends the evaluation.</param>
    public Task<QueryPreview> OpenAsync(int row, int column, PreviewOptions? options = null, CancellationToken cancel = default) => Previewing.Look(Query, null, Link(row, column), options, cancel);

    /// <summary>Does what <see cref="OpenAsync"/> does and waits for it (in a browser only the other one works with sources that take their time).</summary>
    public QueryPreview Open(int row, int column, PreviewOptions? options = null, CancellationToken cancel = default) => Refreshing.Wait(() => OpenAsync(row, column, options, cancel));
}

/// <summary>A column of a preview.</summary>
/// <param name="Name">Its name.</param>
/// <param name="Type">What its values are, for a sheet.</param>
/// <param name="TypeText">Its type as the language M writes it: text, nullable number, Int64.Type, table.</param>
public sealed record PreviewColumn(string Name, SourceType Type, string TypeText)
{
    /// <summary>What lies in it; null where nobody asked for that.</summary>
    public ColumnProfile? Profile { get; init; }

    /// <summary>The type itself.</summary>
    internal MType Base { get; init; } = MType.Any;
}

/// <summary>A cell of a preview.</summary>
public sealed class PreviewCell
{
    internal static PreviewCell Null { get; } = new() { Kind = QueryResult.Null, Text = "null", Literal = "null" };

    /// <summary>What lies in it.</summary>
    public required QueryResult Kind { get; init; }

    /// <summary>
    /// What the editor shows: "null" for nothing, "Error" for an error, "Table", "List", "Record" and the like for what a click
    /// leads into, else the value as the region of the queries writes it.
    /// </summary>
    public required string Text { get; init; }

    /// <summary>The value where it is a plain one: a text, a double, a bool, a DateTime, DateOnly, TimeOnly, DateTimeOffset or TimeSpan; null for all else.</summary>
    public object? Value { get; init; }

    /// <summary>The error in place of a value.</summary>
    public PreviewError? Error { get; init; }

    /// <summary>Whether something lies in it that a click leads into (<see cref="QueryPreview.Open"/>).</summary>
    public bool IsLink => Kind is QueryResult.Table or QueryResult.List or QueryResult.Record or QueryResult.Function or QueryResult.Binary or QueryResult.Type;

    /// <summary>The value as a formula writes it; null for what no short text stands for.</summary>
    internal string? Literal { get; init; }

    public override string ToString() => Text;
}

/// <summary>An error of a step or a cell, in the three parts the editor shows.</summary>
/// <param name="Reason">What sort of error it is: Expression.Error, DataFormat.Error, DataSource.Error.</param>
/// <param name="Message">What is wrong.</param>
/// <param name="Detail">The value it is about; empty where there is none.</param>
public sealed record PreviewError(string Reason, string Message, string Detail = "")
{
    public override string ToString() => $"{Reason}: {Message}";
}

/// <summary>
/// What lies in a column (Excel's "Column quality", "Column distribution" and "Column profile"): how many values are right, are
/// errors or empty, how many different ones there are, and what the function Table.Profile says of them.
/// </summary>
/// <remarks>Least, greatest, average and deviation go by the type of the column, as in Table.Profile: a column of any type has none, whatever lies in it.</remarks>
public sealed record ColumnProfile
{
    /// <summary>How many rows were looked at.</summary>
    public required long Count { get; init; }

    /// <summary>How many cells hold errors.</summary>
    public required long Errors { get; init; }

    /// <summary>How many cells are empty (null).</summary>
    public required long Empty { get; init; }

    /// <summary>How many cells hold a value.</summary>
    public long Valid => Count - Errors - Empty;

    /// <summary>The part of the rows with a value, from 0 to 1; 0 where there are no rows.</summary>
    public double ValidShare => Share(Valid);

    /// <summary>The part of the rows with an error.</summary>
    public double ErrorShare => Share(Errors);

    /// <summary>The part of the rows that are empty.</summary>
    public double EmptyShare => Share(Empty);

    double Share(long part) => Count == 0 ? 0 : (double)part / Count;

    /// <summary>How many different values there are, null being one of them; null in a column with tables, lists, records and the like, which are not told apart.</summary>
    public long? Distinct { get; init; }

    /// <summary>How many values are there exactly once; null as above.</summary>
    public long? Unique { get; init; }

    /// <summary>How many texts have no letter; null in a column that is not one of texts.</summary>
    public long? EmptyTexts { get; init; }

    /// <summary>How many numbers are zero; null in a column that is not one of numbers.</summary>
    public long? Zeros { get; init; }

    /// <summary>How many numbers are none (#nan); null in a column that is not one of numbers.</summary>
    public long? NotNumbers { get; init; }

    /// <summary>The least value; null where the type has none.</summary>
    public PreviewCell? Minimum { get; init; }

    /// <summary>The greatest value.</summary>
    public PreviewCell? Maximum { get; init; }

    /// <summary>The average, which numbers, dates and durations have.</summary>
    public PreviewCell? Average { get; init; }

    /// <summary>How far numbers lie from their average (the deviation of a sample).</summary>
    public PreviewCell? Deviation { get; init; }

    /// <summary>The most frequent values with how often each is there, the most frequent first, those that are as frequent in the order they came.</summary>
    public IReadOnlyList<(PreviewCell Value, long Count)> Frequent { get; init; } = [];
}
