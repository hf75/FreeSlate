namespace FreeSlate.Xlsx.Databases;

/// <summary>What becomes of the rows that name a row of another table when that is deleted or gets another key.</summary>
public enum DatabaseRule
{
    /// <summary>The database refuses it as long as there are such rows.</summary>
    Refuse,
    /// <summary>They are deleted, or changed, with it.</summary>
    Cascade,
    /// <summary>They name none any more.</summary>
    SetNull,
    /// <summary>They name the one the column's default says.</summary>
    SetDefault,
}

/// <summary>A relation of two tables: the rows of one name rows of the other.</summary>
/// <param name="Columns">The columns that name the other table's rows.</param>
/// <param name="Table">The other table.</param>
/// <param name="TableColumns">Its columns that are named, one for each of <paramref name="Columns"/>; none where the database only says that they are its key.</param>
/// <param name="OnUpdate">What becomes of the rows when a named one gets another key.</param>
/// <param name="OnDelete">What becomes of the rows when a named one is deleted.</param>
public sealed record DatabaseRelation(IReadOnlyList<string> Columns, string Table, IReadOnlyList<string> TableColumns, DatabaseRule OnUpdate = DatabaseRule.Refuse, DatabaseRule OnDelete = DatabaseRule.Refuse);

/// <summary>A table of a database as its file defines it; its rows stand on a sheet of the workbook (<see cref="Sheet"/>).</summary>
public sealed class DatabaseTable
{
    internal DatabaseTable(string name) => Name = name;

    /// <summary>The table's name.</summary>
    public string Name { get; internal set; }

    /// <summary>What its author remarked on it; null for nothing.</summary>
    public string? Description { get; internal set; }

    /// <summary>The columns.</summary>
    public IReadOnlyList<DatabaseColumn> Columns => Fields;

    internal List<DatabaseColumn> Fields { get; } = [];

    /// <summary>The tables whose rows its rows name.</summary>
    public IReadOnlyList<DatabaseRelation> Relations => Names;

    internal List<DatabaseRelation> Names { get; } = [];

    /// <summary>The statement whose result it shows, for a view, which has no rows of its own; null for a table.</summary>
    public string? Statement { get; internal set; }

    /// <summary>The sheet of the workbook its rows stand on; null for a view, and once the workbook has the sheet no more.</summary>
    public Worksheet? Sheet => Listed is { } table && table.Sheet.Workbook.Tables.Contains(table) ? table.Sheet : On is { } sheet && sheet.Workbook.Sheets.Contains(sheet) ? sheet : null;

    /// <summary>The sheet that was made for it.</summary>
    internal Worksheet? On { get; set; }

    /// <summary>The name that sheet got.</summary>
    internal string Called { get; set; } = "";

    /// <summary>The table on the sheet that holds its rows.</summary>
    internal Table? Listed { get; set; }

    /// <summary>The headers its columns got there: no two of them are alike, whatever the size of their letters.</summary>
    internal List<string> Headers { get; } = [];

    /// <summary>
    /// The rows as the file has them: texts, numbers (decimal or double), logical values, days and times, bytes, or null. Those of a table that is
    /// shown on a sheet are given up: they stand there.
    /// </summary>
    internal List<object?[]> Rows { get; set; } = [];

    /// <summary>For each column with values no cell holds to the last letter, digit or byte the values of the rows in their order; null for the others.</summary>
    internal object?[]?[] Kept { get; set; } = [];

    /// <summary>The rows a sheet has no room for.</summary>
    internal List<object?[]> Beyond { get; set; } = [];

    /// <summary>Whether it has rows with nothing in them at all.</summary>
    internal bool HasBare { get; set; }

    /// <summary>The columns beside its key of which no two rows may have the same values.</summary>
    internal List<IReadOnlyList<string>> Uniques { get; } = [];

    /// <summary>The number its next row gets in the column the database counts itself.</summary>
    internal long Next { get; set; }

    /// <summary>How its sheet showed it when the file was opened.</summary>
    internal DatabaseShape? Shape { get; set; }
}

/// <summary>A query a database keeps: a statement of the language SQL under a name.</summary>
public sealed record DatabaseQuery
{
    internal DatabaseQuery(string name, string statement, string? description = null) => (Name, Statement, Description) = (name, statement, description);

    /// <summary>The query's name, behind the names of the folders it lies in and a slash ("Sales/By month").</summary>
    public string Name { get; internal init; }

    /// <summary>The statement as its author wrote it.</summary>
    public string Statement { get; internal init; }

    /// <summary>What its author remarked on it; null for nothing.</summary>
    public string? Description { get; internal init; }

    /// <summary>What the file says of it (db:query).</summary>
    internal System.Xml.Linq.XElement? Element { get; init; }
}

/// <summary>What a table, a query or a statement gives: columns, and rows with a value for each of them.</summary>
public sealed class DatabaseRows
{
    internal DatabaseRows(IReadOnlyList<DatabaseColumn> columns, IReadOnlyList<object?[]> rows) => (Columns, Rows) = (columns, rows);

    /// <summary>The columns.</summary>
    public IReadOnlyList<DatabaseColumn> Columns { get; }

    /// <summary>
    /// The rows. A value is null or, by the type of its column, a <see cref="string"/>, a <see cref="decimal"/> (whole numbers and decimals), a
    /// <see cref="double"/>, a <see cref="bool"/>, a <see cref="DateTime"/> (days and moments), a <see cref="TimeSpan"/> or a byte array.
    /// </summary>
    public IReadOnlyList<IReadOnlyList<object?>> Rows { get; }

    /// <summary>Whether its statement puts them into an order.</summary>
    internal bool IsOrdered { get; set; }

    /// <summary>The place of a column by its name, whatever the case of its letters where none has it exactly; -1 for none.</summary>
    internal int Find(string name)
    {
        for (var pass = 0; pass < 2; pass++)
        {
            for (var i = 0; i < Columns.Count; i++)
            {
                if (string.Equals(Columns[i].Name, name, pass == 0 ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase))
                    return i;
            }
        }
        return -1;
    }
}
