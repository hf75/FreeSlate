using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Mashup;
using FreeSlate.Xlsx.XmlData;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What a connection answered: rows for cells, or why there are none.</summary>
sealed class Fetched
{
    public required Workbook Workbook { get; init; }

    /// <summary>The connection that was asked; null for a query that has none yet.</summary>
    public WorkbookConnection? Connection { get; init; }

    /// <summary>The query that was evaluated; null where another source answered.</summary>
    public Query? Query { get; init; }

    /// <summary>The table as its source gave it, for what the query keeps of its columns. Its rows were gone through where there are cells.</summary>
    public SourceTable? Table { get; init; }

    /// <summary>The table as cells hold it; null for a text file and a page, and for rows that go into no sheet.</summary>
    public SourceCells? Cells { get; init; }

    /// <summary>The lines of a text file or the cells of a page; null for a table.</summary>
    public RangeSource? Lines { get; init; }

    /// <summary>The document of an XML map; null for all else.</summary>
    public XElement? Document { get; init; }

    /// <summary>The types the query's columns had when it was refreshed last, by their names; none where nobody noted them.</summary>
    public IReadOnlyDictionary<string, SourceType> Before { get; init; } = new Dictionary<string, SourceType>();

    public string? Error { get; init; }

    public DateTime Time { get; init; }

    /// <summary>In how many rows an error stands in place of a value.</summary>
    public int Failing => Cells?.Errors ?? (Table?.Rows as IReadOnlyList<object?[]>)?.Count(r => Array.Exists(r, v => v is SourceError)) ?? 0;

    public int Rows => Cells?.Rows.Count ?? Lines?.Rows ?? (Table?.Rows as IReadOnlyList<object?[]>)?.Count ?? 0;
}

/// <summary>
/// Asks the source of a connection: the queries' evaluator for a query of the workbook, else what a program registered
/// (<see cref="WorkbookConnections.Sources"/>). Nothing of the workbook is changed here.
/// </summary>
static class Fetching
{
    /// <summary>
    /// Asks several connections. The queries among them wait for their sources side by side where the thread does not wait for them:
    /// one is evaluated while others have an answer on its way. An evaluator of a program's own has one after the other.
    /// </summary>
    /// <param name="answers">What sources answered in this refresh.</param>
    /// <param name="ask">Asks one of them.</param>
    public static async Task<List<TAnswer>> Fetch<T, TAnswer>(Workbook book, IReadOnlyList<T> connections, MashupAnswers answers, Func<T, bool> isQuery, Func<T, Task<TAnswer>> ask)
    {
        var isTogether = !answers.Waits && book.Queries.Evaluator is MashupEvaluator;
        var fetched = new TAnswer[connections.Count];
        for (var i = 0; i < fetched.Length; i++)
        {
            if (!isTogether || !isQuery(connections[i]))
                fetched[i] = await ask(connections[i]).ConfigureAwait(true);
        }
        if (isTogether)
        {
            var queries = Enumerable.Range(0, fetched.Length).Where(i => isQuery(connections[i])).ToList();
            var coming = await Task.WhenAll(queries.ConvertAll(i => ask(connections[i]))).ConfigureAwait(true);
            for (var i = 0; i < coming.Length; i++)
                fetched[queries[i]] = coming[i];
        }
        return [.. fetched];
    }

    public static async Task<Fetched> Fetch(WorkbookConnection connection, MashupAnswers answers, CancellationToken cancel)
    {
        var book = connection.Workbook;
        try
        {
            if (connection.QueryName is { } name)
                return await Fetch(book.Queries[name] ?? throw new InvalidOperationException($"The query '{name}' was not found."), connection, true, answers, cancel).ConfigureAwait(true);
            return await Ask(connection, cancel).ConfigureAwait(true);
        }
        catch (Exception e) when (!Cancelled(e, cancel))
        {
            return new Fetched { Workbook = book, Connection = connection, Error = e.Message, Time = Now(book) };
        }
    }

    /// <summary>Evaluates a query.</summary>
    /// <param name="cells">Whether its rows are made into cells of a sheet, as many as one has.</param>
    /// <param name="answers">What sources answered in this refresh.</param>
    public static async Task<Fetched> Fetch(Query query, WorkbookConnection? connection, bool cells, MashupAnswers answers, CancellationToken cancel)
    {
        var book = query.Workbook;
        SourceTable? table = null;
        SourceCells? rows = null;
        try
        {
            var before = new Dictionary<string, SourceType>(StringComparer.Ordinal);
            foreach (var column in query.LastColumns)
                before[column.Name] = column.Type;
            if (book.Queries.Evaluator is MashupEvaluator)
                await MashupEvaluator.Evaluate(book, query.Name, answers, Take, cancel).ConfigureAwait(true);
            else
                Take(await book.Queries.Evaluator.Evaluate(book, query.Name, cancel).ConfigureAwait(true));
            return new Fetched { Workbook = book, Connection = connection, Query = query, Table = table, Cells = rows, Before = before, Time = Now(book) };
        }
        catch (Exception e) when (!Cancelled(e, cancel))
        {
            return new Fetched { Workbook = book, Connection = connection, Query = query, Table = table, Error = e.Message, Time = Now(book) };
        }

        bool Take(SourceTable given)
        {
            table = cells ? given : new SourceTable(given.Columns, given.Rows.ToList()) { Result = given.Result };
            rows = cells ? SourceCells.Of(given, Grid.Rows, cancel) : null;
            return true;
        }
    }

    /// <summary>Asks for the rows of a table of the data model that comes from outside of the workbook.</summary>
    /// <param name="connection">The connection that fills it; null where the workbook has none of the name.</param>
    public static async Task<Fetched> Fetch(Model.ModelTable table, WorkbookConnection? connection, CancellationToken cancel)
    {
        var book = table.Model.Book!;
        try
        {
            var reached = table.Reached ?? throw new InvalidOperationException($"The data model does not tell how the source of the table {table.Name} is reached.");
            var name = table.InSource;
            var request = new ConnectionRequest(connection, reached, name?.Asked ?? table.Command ?? "", []) { CommandKind = name == null ? CommandKind.Sql : CommandKind.Table };
            foreach (var source in book.Connections.Sources)
            {
                if (await source.Read(request, cancel).ConfigureAwait(true) is { } given)
                    return new Fetched { Workbook = book, Connection = connection, Table = new SourceTable(given.Columns, given.Rows.ToList()) { References = given.References }, Time = Now(book) };
            }
            throw new InvalidOperationException($"No source of Workbook.Connections.Sources answers for the connection {connection?.Name ?? table.Connection}.");
        }
        catch (Exception e) when (!Cancelled(e, cancel))
        {
            return new Fetched { Workbook = book, Connection = connection, Error = e.Message, Time = Now(book) };
        }
    }

    static bool Cancelled(Exception e, CancellationToken cancel) => e is OperationCanceledException && cancel.IsCancellationRequested;

    internal static DateTime Now(Workbook book) => (book.Clock?.Invoke() ?? DateTime.Now).ToUniversalTime();

    static async ValueTask<Fetched> Ask(WorkbookConnection connection, CancellationToken cancel)
    {
        var book = connection.Workbook;
        var (text, web) = (connection.Text, connection.Web);
        var kind = connection.Kind;
        if (kind is ConnectionKind.None)
            throw new InvalidOperationException("The connection was deleted.");
        if (kind is ConnectionKind.Model or ConnectionKind.Worksheet)
            throw new InvalidOperationException($"The connection {connection.Name} gives no rows for a sheet.");
        var values = connection.Parameters.Select(p => (p.Name, Value: Value(connection, p))).ToList();
        var address = connection.FullConnectionString;
        if (web != null)
            address = Placed(address, values);
        var request = new ConnectionRequest(connection, address, web?.Post is { } post ? Placed(post, values) : connection.Command, [.. values.Select(v => v.Value)]) { CommandKind = connection.CommandKind };
        if (kind == ConnectionKind.XmlMap)
        {
            foreach (var source in book.Connections.Sources)
            {
                if (await source.Fetch(request, cancel).ConfigureAwait(true) is { } bytes)
                    return new Fetched { Workbook = book, Connection = connection, Document = XmlText.Read(bytes), Time = Now(book) };
            }
        }
        if (text != null || web != null)
        {
            foreach (var source in book.Connections.Sources)
            {
                if (await source.Fetch(request, cancel).ConfigureAwait(true) is not { } bytes)
                    continue;
                RangeSource lines = text != null ? TextImport.Read(bytes, text, cancel) : WebImport.Read(bytes, web!, book.Styles.DefaultFont.Size, cancel);
                return new Fetched { Workbook = book, Connection = connection, Lines = lines, Time = Now(book) };
            }
        }
        foreach (var source in book.Connections.Sources)
        {
            if (await source.Read(request, cancel).ConfigureAwait(true) is { } table)
                return new Fetched { Workbook = book, Connection = connection, Table = table, Cells = SourceCells.Of(table, Grid.Rows, cancel), Time = Now(book) };
        }
        throw new InvalidOperationException($"No source of Workbook.Connections.Sources answers for the connection {connection.Name}.");
    }

    /// <summary>The value of a parameter: the one that stays, a cell's, or what the user says.</summary>
    static CellValue Value(WorkbookConnection connection, ConnectionParameter parameter)
    {
        var book = connection.Workbook;
        switch (parameter.Source)
        {
            case ParameterSource.Value:
                return parameter.Value;
            case ParameterSource.Cell:
                if (parameter.Cell is not { } said || Places.Read(book, said, null) is not var (sheet, range))
                    throw new InvalidOperationException($"The cell of the parameter {parameter.Name} is gone.");
                sheet.Load();
                return sheet[range.Row, range.Column];
            default:
                return book.Connections.Ask?.Invoke(parameter) ?? throw new InvalidOperationException($"The parameter {parameter.Name} has no value: nobody answers for it (Workbook.Connections.Ask).");
        }
    }

    /// <summary>
    /// An address, or what is sent to it, with the values of its parameters in place of their names: ["symbol"] or
    /// ["symbol","Which symbol?"]. Signs that mean something in an address are written with their numbers, a blank as a plus.
    /// </summary>
    static string Placed(string text, List<(string Name, CellValue Value)> values)
    {
        var made = new StringBuilder();
        var at = 0;
        foreach (var (start, end, name, _) in WebImport.Parameters(text))
        {
            var value = values.Find(v => string.Equals(v.Name, name, StringComparison.OrdinalIgnoreCase)).Value;
            made.Append(text, at, start - at).Append(Uri.EscapeDataString(Said(value)).Replace("%20", "+", StringComparison.Ordinal));
            at = end;
        }
        return at == 0 ? text : made.Append(text, at, text.Length - at).ToString();
    }

    static string Said(in CellValue value) => value.Kind switch
    {
        ValueKind.Number => value.Number.ToString(CultureInfo.InvariantCulture),
        ValueKind.Text => value.Text,
        ValueKind.Logical => value.Logical ? "TRUE" : "FALSE",
        _ => "",
    };
}
