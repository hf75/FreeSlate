using System.Runtime.CompilerServices;
using System.Security;
using System.Text;
using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// What the queries of a workbook are given from outside when the engine evaluates them: the workbook they stand in, the
/// region they were written for, its clock, the time zone of the machine, and the files, addresses and databases for which
/// a source of the workbook's connections answers (<see cref="WorkbookConnections.Sources"/>). What no source knows is
/// refused. A program that has more to say, of folders, of the headers of an answer, of the tables of a database, derives
/// from this class, overrides what it gives, and puts it into <see cref="WorkbookQueries.Host"/>.
/// </summary>
/// <remarks>
/// A source may take its time. Where the workbook is refreshed or a query loaded asynchronously, the thread is the program's
/// meanwhile, so that a source can ask the user and works in a browser; the query is evaluated again with the answer at
/// hand. <see cref="Workbook.Refresh"/> and its like have the thread wait. What several formulas and queries of a refresh want
/// is asked for once.
/// </remarks>
public class QueryHost(Workbook workbook) : IMashupHost
{
    /// <summary>The databases formulas have named without a query, by the values that stand for them.</summary>
    readonly ConditionalWeakTable<MValue, DatabaseCall> databases = [];

    /// <summary>The workbook the queries belong to.</summary>
    public Workbook Workbook { get; } = workbook ?? throw new ArgumentNullException(nameof(workbook));

    /// <summary>The workbook whose tables and names the queries read (<c>Excel.CurrentWorkbook</c>).</summary>
    public virtual Workbook? CurrentWorkbook => Workbook;

    /// <summary>The region the workbook's queries say, as Excel's options of queries have it; the workbook's own where they say none.</summary>
    public virtual string Region => Workbook.Queries.Region;

    /// <summary>The moment the workbook's clock shows.</summary>
    public virtual DateTimeOffset Now
    {
        get
        {
            var now = Workbook.Clock?.Invoke() ?? DateTime.Now;
            return now.Kind == DateTimeKind.Utc ? TimeZoneInfo.ConvertTime(new DateTimeOffset(now), TimeZone) : new DateTimeOffset(DateTime.SpecifyKind(now, DateTimeKind.Unspecified), TimeZone.GetUtcOffset(now));
        }
    }

    /// <summary>The time zone of what formulas call local; the system's.</summary>
    public virtual TimeZoneInfo TimeZone => TimeZoneInfo.Local;

    /// <summary>The content of a file, which a source gives by its path (<see cref="IConnectionSource.Fetch"/>).</summary>
    public virtual async ValueTask<byte[]> ReadFile(string path, CancellationToken cancel) =>
        await Ask(s => s.Fetch(new(null, path, "", []) { Function = "File.Contents" }, cancel), cancel).ConfigureAwait(true) ?? throw IMashupHost.Refused("the file " + path, MText.Of(path));

    /// <summary>What lies in a folder: no source of connections can tell.</summary>
    public virtual ValueTask<IReadOnlyList<MashupFile>> ReadFolder(string path, CancellationToken cancel) => throw IMashupHost.Refused("the folder " + path, MText.Of(path));

    /// <summary>
    /// What the web answers: the bytes a source has for the address (<see cref="IConnectionSource.Fetch"/>), as an answer
    /// without headers. Formulas that ask for nothing but headers get none.
    /// </summary>
    public virtual async ValueTask<MashupResponse> Send(MashupRequest request, CancellationToken cancel)
    {
        ArgumentNullException.ThrowIfNull(request);
        var asked = new ConnectionRequest(null, request.Url, request.Content is { } sent ? Encoding.UTF8.GetString(sent) : "", [])
        {
            Function = request.IsBrowsed ? "Web.BrowserContents" : "Web.Contents", Web = request,
        };
        return request.Method != "HEAD" && await Ask(s => s.Fetch(asked, cancel), cancel).ConfigureAwait(true) is { } bytes ? new MashupResponse(bytes)
            : throw IMashupHost.Refused("the address " + request.Url, MText.Of(request.Url));
    }

    /// <summary>
    /// What a database gives for a query in its own language, be it an option of the function (<c>Sql.Database("server",
    /// "sales", [Query = "select …"])</c>) or its argument (<c>Odbc.Query("dsn=Sales", "select …")</c>): the table a source
    /// reads (<see cref="IConnectionSource.Read"/>). A source cannot list the tables of a database: a formula that looks for
    /// one there is refused, unless a program overrides this (<see cref="MashupTables.Database"/>).
    /// </summary>
    public virtual async ValueTask<MValue> Connect(string function, IReadOnlyList<MValue> arguments, CancellationToken cancel)
    {
        ArgumentNullException.ThrowIfNull(arguments);
        if (DatabaseCall.Of(function, arguments) is not { } database)
            throw IMashupHost.Refused(function);
        if (database.Command != null)
            return await Read(database, [], cancel).ConfigureAwait(true);
        var tables = MTable.Stream(MashupTables.Database([]).Layout, () => throw IMashupHost.Refused($"the tables of {function}"));
        databases.Add(tables, database);
        return tables;
    }

    /// <summary>
    /// What a database gives for a query put to what stands for it (<c>Value.NativeQuery(Sql.Database("server", "sales"),
    /// "select …", {1, "a"})</c>): the table a source reads. Values for parameters go by their places, as those of a connection
    /// do; ones with names are refused.
    /// </summary>
    public virtual async ValueTask<MValue?> NativeQuery(MValue target, string query, MValue parameters, MValue options, CancellationToken cancel)
    {
        if (!databases.TryGetValue(target, out var database))
            return null;
        return parameters switch
        {
            MNull => await Read(database with { Command = query }, [], cancel).ConfigureAwait(true),
            MList list => await Read(database with { Command = query }, [.. list.Values.Select(Parameter)], cancel).ConfigureAwait(true),
            _ => throw IMashupHost.Refused("a query whose parameters have names", parameters),
        };

        static CellValue Parameter(MValue value) => value switch
        {
            MNull => default,
            MNumber number => number.Double,
            MText text => text.Text,
            MLogical logical => logical.IsTrue,
            _ => throw IMashupHost.Refused("a query with a parameter that is neither number nor text nor logical", value),
        };
    }

    async ValueTask<MTable> Read(DatabaseCall database, IReadOnlyList<CellValue> parameters, CancellationToken cancel)
    {
        var asked = new ConnectionRequest(null, database.Source, database.Command!, parameters) { Function = database.Function };
        return Table(await Ask(s => s.Read(asked, cancel), cancel).ConfigureAwait(true) ?? throw IMashupHost.Refused($"{database.Function} ({database.Source})"));
    }

    /// <summary>
    /// Asks the sources in turn until one knows what is asked for; null where none does. What a source says of its failure is
    /// an error of the formula, which may go on from there (<c>try … otherwise</c>).
    /// </summary>
    async ValueTask<T?> Ask<T>(Func<IConnectionSource, ValueTask<T?>> ask, CancellationToken cancel) where T : class
    {
        foreach (var source in Workbook.Connections.Sources.ToList())
        {
            try
            {
                if (await ask(source).ConfigureAwait(true) is { } answer)
                    return answer;
            }
            catch (Exception error) when (error is not (MException or IOException or UnauthorizedAccessException or HttpRequestException or TimeoutException or SecurityException)
                && !cancel.IsCancellationRequested)
            {
                throw new MException("DataSource.Error", error.Message);
            }
        }
        return null;
    }

    /// <summary>A source's table as formulas have one.</summary>
    static MTable Table(SourceTable table)
    {
        var names = MashupTables.Once(table.Columns.Select(c => c.Name));
        return MashupTables.Of([.. table.Columns.Select((c, i) => new MashupColumn(names[i], TypeOf(c.Type)))],
            (List<object?[]>)[.. table.Rows.Select(row => row.Select((value, i) => i < table.Columns.Count ? Value(value, table.Columns[i].Type) : value).ToArray())]);

        static object? Value(object? value, SourceType type) => (value, type) switch
        {
            (SourceError error, _) => Failed(error.Message),
            (DateTime moment, SourceType.Date) => DateOnly.FromDateTime(moment),
            (DateTime moment, SourceType.Time) => TimeOnly.FromDateTime(moment),
            (TimeSpan { Days: 0, Ticks: >= 0 } time, SourceType.Time) => TimeOnly.FromTimeSpan(time),
            (DateOnly day, SourceType.DateTime) => day.ToDateTime(default),
            (not (null or DBNull or byte[] or MValue), SourceType.Hidden) => Failed("The value is nothing a formula could use."),
            _ => value,
        };

        static Func<MValue> Failed(string message) => () => throw new MException("DataSource.Error", message);

        static Type TypeOf(SourceType type) => type switch
        {
            SourceType.Text => typeof(string),
            SourceType.Number => typeof(double),
            SourceType.WholeNumber => typeof(long),
            SourceType.Decimal or SourceType.Currency => typeof(decimal),
            SourceType.Logical => typeof(bool),
            SourceType.Date => typeof(DateOnly),
            SourceType.DateTime => typeof(DateTime),
            SourceType.DateTimeZone => typeof(DateTimeOffset),
            SourceType.Time => typeof(TimeOnly),
            SourceType.Duration => typeof(TimeSpan),
            _ => typeof(object),
        };
    }
}
