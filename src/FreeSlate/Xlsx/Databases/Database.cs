using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Databases;

/// <summary>
/// The database a workbook was opened from (.odb, LibreOffice Base): what its file says of the tables whose rows stand on the sheets, its
/// queries, forms and reports, and a way to ask it. What is asked, shown and printed are the rows as the sheets have them now.
/// </summary>
public sealed class Database
{
    readonly Workbook book;
    readonly OdfDatabase said;

    internal Database(Workbook book, byte[] file, OdfDatabase said) => (this.book, File, this.said) = (book, file, said);

    /// <summary>The file as it was opened.</summary>
    internal byte[] File { get; }

    internal OdfDatabase Said => said;

    internal Workbook Book => book;

    /// <summary>
    /// Where the data lie, as the file says it: "sdbc:embedded:hsqldb" and "sdbc:embedded:firebird" in the file itself, else the address of a file, a
    /// folder or a server, from which nothing is fetched.
    /// </summary>
    public string Address => said.Address;

    /// <summary>Whether the data lie in the file. Where they do not, its tables have no rows, as far as the file tells of them at all.</summary>
    public bool IsEmbedded => said.IsEmbedded;

    /// <summary>The tables and views the file defines.</summary>
    public IReadOnlyList<DatabaseTable> Tables => said.Tables;

    /// <summary>The queries, as the workbook has them now (see <see cref="Workbook.Queries"/>), with those that have a name no query of a workbook may have.</summary>
    public IReadOnlyList<DatabaseQuery> Queries => [.. DatabaseSheets.Queries(book).Concat(Unshown).Where(q => said.Tables.TrueForAll(t => t.Statement == null || t.Name != q.Name))];

    /// <summary>The queries of the file that are none of the workbook's.</summary>
    internal IReadOnlyList<DatabaseQuery> Unshown { get; init; } = [];

    /// <summary>
    /// The values of the parameters statements name: for "... WHERE "Year" = :year" the one of "year". A text, a number, a logical value, a day, a
    /// time; without one here a parameter is nothing.
    /// </summary>
    public IDictionary<string, object?> Parameters { get; } = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// What a table, a query or a view gives, by its name, or a statement of the language SQL that asks them, as the file's own database
    /// (HSQLDB 1.8 or Firebird 3) answers it: SELECT with joins, conditions, groups, functions and statements within.
    /// </summary>
    /// <exception cref="FormatException">The statement can not be read or worked out: it asks a table there is not, divides by zero.</exception>
    public DatabaseRows Read(string source)
    {
        ArgumentNullException.ThrowIfNull(source);
        var asking = Asking(null);
        return asking.Named(source, true) ?? OdfStatement.Ask(source, asking);
    }

    /// <summary>What statements are asked of.</summary>
    /// <param name="parameter">The values of parameters that do not come from <see cref="Parameters"/>.</param>
    internal OdfAsking Asking(Func<string, object?>? parameter)
    {
        var known = new Dictionary<string, DatabaseRows>(StringComparer.Ordinal);
        List<GatheredTable>? tables = null;
        List<DatabaseQuery>? queries = null;
        OdfAsking? asking = null;
        DatabaseRows? Named(string name, bool quoted)
        {
            if (known.TryGetValue(name, out var rows))
                return rows;
            tables ??= DatabaseSheets.Tables(book, this);
            queries ??= [.. DatabaseSheets.Queries(book), .. Unshown];
            for (var pass = 0; pass < 3; pass++)
            {
                // As it stands; in capitals, which is what a name without quotation marks means; whatever the size of its letters.
                if (pass == 1 && quoted)
                    continue;
                var (wanted, comparison) = (pass == 1 ? name.ToUpperInvariant() : name, pass == 2 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
                if (tables.Find(t => t.Name.Equals(wanted, comparison)) is { } table)
                    rows = table.Read();
                else if ((said.Tables.Find(t => t.Statement != null && t.Name.Equals(wanted, comparison))?.Statement ?? queries.Find(q => q.Name.Equals(wanted, comparison))?.Statement) is { } statement)
                    rows = OdfStatement.Ask(statement, asking!);
                if (rows != null)
                    return known[name] = rows;
            }
            return null;
        }
        return asking = new OdfAsking(Named, said.IsFirebird ? OdfDialect.Firebird : said.IsCollated ? OdfDialect.Hsql : OdfDialect.HsqlPlain,
            name => Parameters.TryGetValue(name, out var value) ? value : parameter?.Invoke(name), book.Culture);
    }
}
