using System.Globalization;
using FreeSlate.Fonts;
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

    internal Database(Workbook book, byte[] file, OdfDatabase said)
    {
        (this.book, File, this.said) = (book, file, said);
        Forms = said.Forms.ConvertAll(f => new DatabaseForm(this, f));
        Reports = said.Reports.ConvertAll(r => new DatabaseReport(this, r));
    }

    /// <summary>The file as it was opened, without its password.</summary>
    internal byte[] File { get; }

    /// <summary>Reads something of the file.</summary>
    internal T Package<T>(Func<OdfPackage, T> read)
    {
        using var package = OdfPackage.Open(File);
        return read(package);
    }

    /// <summary>A form or a report as the text it is, in the language of the workbook.</summary>
    internal WordDocument Text(byte[] document, FontLocator? fonts) => Speaking(culture => WordDocument.Open(document, fonts: fonts, culture: culture));

    /// <summary>A form or a report as the workbook it is, in the language of this one.</summary>
    internal Workbook Sheet(byte[] document, FontLocator? fonts)
    {
        var made = Speaking(_ => Workbook.Open(document, fonts: fonts));
        made.Culture = book.Culture;
        return made;
    }

    /// <summary>
    /// Opens a document in the language of the workbook. What the fields of a form show is written while it is opened, with the signs the thread's
    /// language has for numbers and days: for so long that is the workbook's one.
    /// </summary>
    T Speaking<T>(Func<CultureInfo?, T> open)
    {
        CultureInfo? culture = null;
        try
        {
            culture = CultureInfo.GetCultureInfo(book.Culture.RegionName);
        }
        catch (CultureNotFoundException)
        {
            // A runtime without the data of languages has its own one only.
        }
        var before = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = culture ?? before;
            return open(culture);
        }
        finally
        {
            CultureInfo.CurrentCulture = before;
        }
    }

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

    /// <summary>
    /// Adds a query to the database, or has the one of its name, or a view, ask something else. It is one of the workbook's queries (<see cref="Workbook.Queries"/>),
    /// where it is also deleted or gets another name.
    /// </summary>
    /// <param name="name">Its name, behind those of the folders it is to lie in and a slash.</param>
    /// <param name="statement">What it asks, in the language SQL.</param>
    /// <param name="description">A remark on it; null for the one it has.</param>
    /// <exception cref="InvalidOperationException">The name is none a query may have.</exception>
    public void SetQuery(string name, string statement, string? description = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(statement);
        DatabaseSheets.Set(book, said.Tables, new(name, statement, description));
    }

    /// <summary>The queries of the file that are none of the workbook's.</summary>
    internal IReadOnlyList<DatabaseQuery> Unshown { get; init; } = [];

    /// <summary>The queries and views as the workbook had them when it was opened.</summary>
    internal IReadOnlyList<DatabaseQuery> Asked { get; init; } = [];

    /// <summary>The forms, in the order the file has them.</summary>
    public IReadOnlyList<DatabaseForm> Forms { get; }

    /// <summary>The reports, in the order the file has them.</summary>
    public IReadOnlyList<DatabaseReport> Reports { get; }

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

    /// <summary>
    /// The rows of a form, a report or a list: those of the table or query of a name, or of a statement, which a further condition lets through, in an order
    /// that goes before the one of the statement; null where there is no table or query of the name.
    /// </summary>
    /// <param name="ordering">The order, which may hang on the columns there are.</param>
    /// <exception cref="FormatException">The statement, the condition or the order can not be read or worked out.</exception>
    internal DatabaseRows? Rows(string source, bool isStatement, string? filter, Func<DatabaseRows, string?> ordering, OdfAsking asking)
    {
        if ((isStatement ? source : Statement(source)) is { } statement)
            return OdfStatement.Ask(statement, filter, ordering, asking);
        return asking.Named(source, true) is { } rows ? OdfStatement.Arranged(rows, filter, ordering(rows), asking) : null;
    }

    /// <summary>The statement of the query or the view of a name; null where a table has it, or nothing.</summary>
    string? Statement(string name)
    {
        foreach (var comparison in new[] { StringComparison.Ordinal, StringComparison.OrdinalIgnoreCase })
        {
            if (DatabaseSheets.Tables(book, this).Exists(t => t.Name.Equals(name, comparison)))
                return null;
            if (DatabaseSheets.Queries(book).Concat(Unshown).FirstOrDefault(q => q.Name.Equals(name, comparison))?.Statement is { } statement)
                return statement;
        }
        return null;
    }

    /// <summary>What statements are asked of.</summary>
    /// <param name="parameter">The values of the parameters they name; null for those <see cref="Parameters"/> has.</param>
    /// <param name="sources">What there is to ask; null for <see cref="Sources"/>.</param>
    /// <param name="work">What the work is counted with as well; null for nothing.</param>
    internal OdfAsking Asking(Func<string, object?>? parameter, Func<List<Source>>? sources = null, OdfAsking? work = null) => Asking(sources ?? Sources,
        said.IsFirebird ? OdfDialect.Firebird : said.IsCollated ? OdfDialect.Hsql : OdfDialect.HsqlPlain, parameter ?? (name => Parameters.TryGetValue(name, out var value) ? value : null), book.Culture, work);

    /// <summary>The tables, views and queries for several statements asked one after the other: each table is read when one asks for it, and no second time.</summary>
    internal Func<List<Source>> Kept()
    {
        List<Source>? kept = null;
        return () => kept ??= Sources().ConvertAll(s => s.Rows == null || new Lazy<DatabaseRows>(s.Rows) is not { } rows ? s : s with { Rows = () => rows.Value });
    }

    /// <summary>The tables, views and queries there are, those that go before others of the same name first.</summary>
    List<Source> Sources()
    {
        var tables = DatabaseSheets.Tables(book, this);
        // A table that has got another name still has the one the statements, forms and reports of the file know it by.
        return [.. tables.Select(t => new Source(t.Name, t.Read, null)), .. DatabaseSheets.Queries(book).Concat(Unshown).Select(q => new Source(q.Name, null, q.Statement)),
            .. tables.Where(t => t.Known != null && t.Known.Name != t.Name).Select(t => new Source(t.Known!.Name, t.Read, null))];
    }

    /// <summary>What gives rows by a name: a table, or a statement.</summary>
    internal sealed record Source(string Name, Func<DatabaseRows>? Rows, string? Statement);

    /// <summary>What statements are asked of.</summary>
    /// <param name="all">What there is, fetched when something is asked first; of several with one name the first counts.</param>
    /// <param name="work">What the work is counted with as well; null for nothing.</param>
    internal static OdfAsking Asking(Func<List<Source>> all, OdfDialect dialect, Func<string, object?> parameter, Culture culture, OdfAsking? work = null)
    {
        var known = new Dictionary<string, DatabaseRows>(StringComparer.Ordinal);
        List<Source>? sources = null;
        OdfAsking? asking = null;
        DatabaseRows? Named(string name, bool quoted)
        {
            if (known.TryGetValue(name, out var rows))
                return rows;
            sources ??= all();
            for (var pass = 0; pass < 3; pass++)
            {
                // As it stands; in capitals, which is what a name without quotation marks means; whatever the size of its letters.
                if (pass == 1 && quoted)
                    continue;
                var (wanted, comparison) = (pass == 1 ? name.ToUpperInvariant() : name, pass == 2 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
                if (sources.Find(s => s.Name.Equals(wanted, comparison)) is { } source)
                    return known[name] = source.Rows?.Invoke() ?? OdfStatement.Ask(source.Statement!, asking!);
            }
            return null;
        }
        return asking = new OdfAsking(Named, dialect, parameter, culture) { Within = work };
    }
}
