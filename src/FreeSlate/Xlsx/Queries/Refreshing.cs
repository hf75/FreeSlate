using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// Puts what connections answered into the tables, ranges and pivot tables they fill. Asking (<see cref="Fetching"/>) and
/// putting down are apart, as in Excel's "Refresh All": every source answers for the workbook as it was before the first place
/// was filled (measured with queries that read each other's tables).
/// </summary>
static class Refreshing
{
    static IEnumerable<QueryTable> Tables(WorkbookConnection connection) => connection.Workbook.QueryTableParts.All.Where(q => q.ConnectionId == connection.Id);

    /// <summary>The records of pivot tables it gives; those on the data model have none.</summary>
    static IEnumerable<PivotCache> Caches(WorkbookConnection connection) => connection.Kind == ConnectionKind.Model ? [] : connection.Workbook.PivotCaches.Where(c => c.ConnectionId == connection.Id);

    static IEnumerable<XmlMap> Maps(WorkbookConnection connection) => connection.Kind == ConnectionKind.XmlMap ? connection.Workbook.XmlMaps.Where(m => m.Connection?.Id == connection.Id) : [];

    /// <summary>Whether anything of the workbook is filled through a connection and may be refreshed.</summary>
    public static bool Fills(WorkbookConnection connection) => connection.Exists && (Tables(connection).Any(t => t.RefreshAllowed) || Caches(connection).Any() || Maps(connection).Any());

    /// <summary>
    /// Fills all places of a connection. One that cannot be filled stays as it was, and the others are filled all the same. A
    /// table that may not be refreshed is left out (measured: no error through its connection).
    /// </summary>
    public static List<RefreshResult> Apply(Fetched fetched)
    {
        var connection = fetched.Connection!;
        if (!connection.Exists)
            return [];
        if (fetched.Error is { } error)
            fetched.Query?.Failed(fetched);
        return [.. Tables(connection).Where(t => t.RefreshAllowed).ToList().Select(t => Fill(t, fetched)), .. Caches(connection).ToList().Select(c => Fill(c, fetched)),
            .. Maps(connection).ToList().Select(m => Fill(m, fetched))];
    }

    /// <summary>Fills one table or range.</summary>
    public static RefreshResult Fill(QueryTable place, Fetched fetched) => Do(fetched, place, null, () =>
    {
        var waiting = place.IsWaiting;
        var cut = Put(place, fetched, waiting && place.Table == null ? place.Range?.First : null, first: waiting);
        Told(fetched, place, cut);
        return cut;
    });

    /// <summary>Fills the records of pivot tables, and lays the tables out anew.</summary>
    static RefreshResult Fill(PivotCache cache, Fetched fetched) => Do(fetched, null, cache, () =>
    {
        cache.Refill(Rows(fetched));
        Told(fetched, cache);
        return false;
    });

    /// <summary>Imports the document of an XML map.</summary>
    static RefreshResult Fill(XmlMap map, Fetched fetched) => Do(fetched, null, null, () => map.Import(fetched.Document!, null) == XmlImportResult.ElementsTruncated, map);

    static RefreshResult Do(Fetched fetched, QueryTable? table, PivotCache? records, Func<bool> fill, XmlMap? map = null)
    {
        RefreshResult Result(string? error, bool cut) => new(fetched.Connection)
        {
            Table = table, Records = records, XmlMap = map, Rows = error != null ? 0 : map?.Bindings.Where(b => b.Table != null).Select(b => b.Range.Rows).DefaultIfEmpty(1).Max() ?? fetched.Rows, Errors = error == null ? fetched.Cells?.Errors ?? 0 : 0, Cut = cut, Error = error, Time = fetched.Time,
        };
        if (fetched.Error is { } failed)
            return Result(failed, false);
        try
        {
            var cut = false;
            fetched.Workbook.AllOrNothing(() => cut = fill());
            return Result(null, cut);
        }
        catch (InvalidOperationException refused)
        {
            return Result(refused.Message, false);
        }
    }

    static SourceCells Rows(Fetched fetched) => fetched.Cells ?? throw new InvalidOperationException("A text file and a page fill a plain range, no table.");

    /// <summary>Writes the rows into their cells.</summary>
    /// <param name="at">Where a range begins that is filled for the first time.</param>
    /// <param name="first">Whether a table is filled for the first time.</param>
    public static bool Put(QueryTable place, Fetched fetched, CellRef? at, bool first = false) => place.Workbook.QueryTableParts.Hold(place, () =>
        place.Table != null ? TableEditor.Refresh(place, Rows(fetched), fetched.Before, first) : RangeFill.Refresh(place, fetched.Lines ?? new RowSource(fetched.Cells!), at));

    /// <summary>Has the connection and the query know what became of the rows.</summary>
    public static void Told(Fetched fetched, QueryTable place, bool cut)
    {
        place.Connection!.Refreshed(place: true, place.SaveData);
        fetched.Query?.Loaded(fetched, place.Table?.Name, null, cut);
    }

    public static void Told(Fetched fetched, PivotCache cache)
    {
        fetched.Workbook.Connections.Find(cache.ConnectionId)!.Refreshed(place: false, saved: true);
        fetched.Query?.Loaded(fetched, null, Named(cache), false);
    }

    /// <summary>What a query's notes call the pivot table it loads into; empty where there is none.</summary>
    public static string Named(PivotCache cache) => cache.PivotTables is [var table, ..] ? $"{table.Sheet.Name}!{table.Name}" : "";

    /// <summary>
    /// Waits for what goes on by itself. What follows an answer is not left to the thread that waits, which would wait for
    /// itself then.
    /// </summary>
    public static T Wait<T>(Func<Task<T>> work)
    {
        var (context, before) = (SynchronizationContext.Current, waiting.Value);
        SynchronizationContext.SetSynchronizationContext(null);
        waiting.Value = true;
        try
        {
            return work().GetAwaiter().GetResult();
        }
        finally
        {
            waiting.Value = before;
            SynchronizationContext.SetSynchronizationContext(context);
        }
    }

    static readonly AsyncLocal<bool> waiting = new();

    /// <summary>
    /// Whether a thread waits for what is done here: then it may as well wait where a query asks a source, and the query is
    /// evaluated once, not again for each answer.
    /// </summary>
    public static bool IsWaiting => waiting.Value;
}
