using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Queries;

/// <summary>Loads the rows of a query or a connection to a place where they have not been yet.</summary>
static class Loading
{
    /// <summary>The style Excel gives the tables of queries (measured; a table made by a user has another).</summary>
    internal const string TableStyle = "TableStyleMedium7";

    /// <summary>Loads a query (measured with what Excel's own list of queries writes into files, and with ListObjects.Add).</summary>
    /// <param name="through">The connection to load through; null for any that fills nothing yet.</param>
    public static async Task<RefreshResult> Load(Query query, LoadPlace place, RefreshOptions? options, CancellationToken cancel, WorkbookConnection? through = null)
    {
        var book = query.Workbook;
        if (place.Kind == LoadPlace.Kinds.ConnectionOnly)
        {
            if (options?.Step is { } step)
                book.History.Begin(step);
            var kept = Connection(query)!;
            book.AllOrNothing(() => TakeAway(query));
            return new RefreshResult(book.Connections.FirstOrDefault(c => c.QueryName == query.Name) ?? kept) { Time = Fetching.Now(book) };
        }
        var known = through ?? Connection(query);
        if (known != null)
            options?.Progress?.Report(known);
        book.Recalculate();
        var fetched = await Fetching.Fetch(query, known, place.Kind != LoadPlace.Kinds.Model, cancel).ConfigureAwait(true);
        cancel.ThrowIfCancellationRequested();
        if (options?.Step is { } begun)
            book.History.Begin(begun);
        if (fetched.Error is { } error)
        {
            query.Failed(fetched);
            throw new InvalidOperationException(error);
        }
        if (place.Kind == LoadPlace.Kinds.Model)
            return ModelLoading.Load(query, fetched);
        RefreshResult? result = null;
        // Each table has a connection of its own: two of them on one are refreshed as one (measured: only the first is filled).
        book.AllOrNothing(() =>
        {
            result = Put(book, () => (through ?? Connection(query)) is { Used: false } free ? free : book.Connections.AddFor(query), fetched, place, TableName(book, query.Name), pane: true);
            if (place is { Kind: LoadPlace.Kinds.Table, Name: not null })
                query.Named(result.Table!.Table!.Name);
        });
        return result!;
    }

    /// <summary>Loads what another connection gives.</summary>
    public static async Task<RefreshResult> Load(WorkbookConnection connection, LoadPlace place, RefreshOptions? options, CancellationToken cancel)
    {
        var book = connection.Workbook;
        if (place.Kind == LoadPlace.Kinds.Model)
            throw new NotSupportedException(ModelLoading.NotYet);
        if (place.Kind == LoadPlace.Kinds.ConnectionOnly)
            throw new InvalidOperationException("A connection is one already.");
        options?.Progress?.Report(connection);
        book.Recalculate();
        var fetched = await Fetching.Fetch(connection, cancel).ConfigureAwait(true);
        cancel.ThrowIfCancellationRequested();
        if (options?.Step is { } step)
            book.History.Begin(step);
        if (fetched.Error is { } error)
            throw new InvalidOperationException(error);
        RefreshResult? result = null;
        book.AllOrNothing(() => result = Put(book, () => connection.Used && place.Kind != LoadPlace.Kinds.PivotTable ? book.Connections.Copy(connection, null) : connection, fetched, place, TableName(book, connection.Name), pane: false));
        return result!;
    }

    /// <summary>The connection through which a query loads, one that fills nothing yet before the others; null where there is none.</summary>
    static WorkbookConnection? Connection(Query query)
    {
        var all = query.Workbook.Connections.Where(c => c.QueryName == query.Name).ToList();
        return all.Find(c => !c.Used) ?? all.FirstOrDefault();
    }

    static RefreshResult Put(Workbook book, Func<WorkbookConnection> through, Fetched fetched, LoadPlace place, string name, bool pane)
    {
        var connection = through();
        var sheet = place.Sheet ?? NewSheet(book, fetched.Query?.Name ?? connection.Name);
        RangeEditor.Ready(sheet);
        connection.Asked(fetched.Query);
        QueryTable? filled = null;
        PivotCache? records = null;
        var cut = false;
        switch (place.Kind)
        {
            case LoadPlace.Kinds.PivotTable:
                records = PivotCache.Of(connection, Rows(fetched));
                sheet.AddPivotTable(place.Cell.ToString(), records, place.Name);
                Refreshing.Told(fetched, records);
                break;
            case LoadPlace.Kinds.Range:
                filled = book.QueryTableParts.Add(sheet.Part!, QueryTables.FreeName(sheet), connection, headers: true, pane: false);
                place.Settings?.Invoke(filled);
                cut = Refreshing.Put(filled, fetched, place.Cell);
                Refreshing.Told(fetched, filled, cut);
                break;
            default:
                _ = Rows(fetched);
                var table = TableEditor.Placed(sheet, place.Kind == LoadPlace.Kinds.NewSheet ? new CellRef(0, 0) : place.Cell, place.Name ?? name);
                table.StyleName = TableStyle;
                filled = book.QueryTableParts.Add(table.Part, QueryTables.FreeName(sheet), connection, headers: true, pane);
                place.Settings?.Invoke(filled);
                cut = Refreshing.Put(filled, fetched, null, first: true);
                Refreshing.Told(fetched, filled, cut);
                break;
        }
        return new RefreshResult(connection) { Table = filled, Records = records, Rows = fetched.Rows, Errors = fetched.Cells?.Errors ?? 0, Cut = cut, Time = fetched.Time };
    }

    static SourceCells Rows(Fetched fetched) => fetched.Cells ?? throw new InvalidOperationException("A text file and a page fill a plain range, no table.");

    /// <summary>A new sheet before the one in front, named like what is loaded, with a number where there is one of the name.</summary>
    static Worksheet NewSheet(Workbook book, string name)
    {
        const int most = 31;
        var said = string.Concat(name.Select(c => c is ':' or '\\' or '/' or '?' or '*' or '[' or ']' || char.IsControl(c) ? '_' : c)).Trim('\'', ' ');
        if (said.Length == 0)
            return book.AddSheet(before: book.ActiveSheet);
        var free = said.Length > most ? said[..most] : said;
        for (var n = 2; book.Sheet(free) != null; n++)
        {
            var behind = $" ({n})";
            free = said[..Math.Min(said.Length, most - behind.Length)] + behind;
        }
        return book.AddSheet(free, before: book.ActiveSheet);
    }

    /// <summary>
    /// The name of a query's table: the query's own with a line below for every sign no name has, and with _1 behind it where
    /// it is taken (measured in files: Table1 beside a table of that name is Table1_1).
    /// </summary>
    static string TableName(Workbook book, string query)
    {
        var name = string.Concat(query.Select(c => char.IsLetterOrDigit(c) || c is '_' or '.' or '\\' ? c : '_'));
        if (name.Length > 200)
            name = name[..200];
        if (name.Length == 0 || !FormulaParser.IsName(name, book.Culture))
            name = "_" + name;
        var free = name;
        for (var n = 1; book.Tables[free] != null || book.Names[free] != null; n++)
            free = $"{name}_{n}";
        return free;
    }

    /// <summary>Has a query load nowhere any more: its tables go from their sheets, the connection stays.</summary>
    static void TakeAway(Query query)
    {
        var book = query.Workbook;
        var connections = book.Connections.Where(c => c.QueryName == query.Name).ToList();
        if (connections.Count == 0)
            book.Connections.AddFor(query);
        foreach (var place in book.QueryTableParts.All.Where(q => connections.Exists(c => c.Id == q.ConnectionId)).ToList())
        {
            var (sheet, range) = (place.Sheet, place.Range);
            if (place.Table is { } table)
                table.Delete();
            else
            {
                place.Delete();
                if (range is { } cells)
                    RangeEditor.Overwrite(sheet, cells, CellClear.All);
            }
            query.OnlyConnected(sheet.Name, range?.First);
        }
        query.OnlyConnected();
    }
}

/// <summary>
/// The place for loading into the workbook's data model: it belongs to the model (Xlsx/Model), whose tables are made of the
/// rows a connection answered (<see cref="Fetched.Table"/>).
/// </summary>
static class ModelLoading
{
    internal const string NotYet = "Loading into the data model is not there yet.";

    public static RefreshResult Load(Query query, Fetched fetched) => throw new NotSupportedException(NotYet);
}
