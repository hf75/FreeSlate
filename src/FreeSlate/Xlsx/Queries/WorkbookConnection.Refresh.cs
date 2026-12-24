using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

// Asking connections for their rows.
public sealed partial class WorkbookConnection
{
    /// <summary>
    /// Asks the connection's source once and fills everything the workbook has from it: tables, ranges, pivot tables, a table
    /// of the data model; the connection of the model itself fills all of its tables. A connection that fills nothing is not
    /// asked, and a table that may not be refreshed is left as it is.
    /// </summary>
    /// <param name="options">What to do beside; null for nothing.</param>
    /// <param name="cancel">Ends the refresh while the source is asked: nothing is changed then.</param>
    /// <returns>What became of each place, an error of the source among it.</returns>
    /// <exception cref="OperationCanceledException">The refresh was cancelled.</exception>
    public async Task<IReadOnlyList<RefreshResult>> RefreshAsync(RefreshOptions? options = null, CancellationToken cancel = default)
    {
        _ = Now;
        if (!Refreshing.Fills(this) && ModelLoading.Tables(this) is { Count: > 0 } tables)
        {
            Workbook.Recalculate();
            var answers = await ModelLoading.Fetch(Workbook, tables, options, new MashupAnswers(Refreshing.IsWaiting), cancel).ConfigureAwait(true);
            cancel.ThrowIfCancellationRequested();
            if (options?.Step is { } begun)
                Workbook.History.Begin(begun);
            return ModelLoading.Apply(Workbook, tables, answers);
        }
        if (!Refreshing.Fills(this))
            return [];
        options?.Progress?.Report(this);
        Workbook.Recalculate();
        var fetched = await Fetching.Fetch(this, new MashupAnswers(Refreshing.IsWaiting), cancel).ConfigureAwait(true);
        cancel.ThrowIfCancellationRequested();
        if (options?.Step is { } step)
            Workbook.History.Begin(step);
        return Refreshing.Apply(fetched);
    }

    /// <summary>Does what <see cref="RefreshAsync"/> does and waits for it (in a browser only the other one works with sources that take their time).</summary>
    public IReadOnlyList<RefreshResult> Refresh(RefreshOptions? options = null, CancellationToken cancel = default) => Refreshing.Wait(() => RefreshAsync(options, cancel));

    /// <summary>
    /// Puts the connection's rows into a place, as Excel's "Import Data" does: a table, a range, a pivot table; what a text
    /// file or a page gives can only be a range. A table or range is filled through this connection where it fills nothing
    /// yet, else through one like it with a name of its own, as in Excel (measured with ListObjects.Add over a connection
    /// that has a table).
    /// </summary>
    /// <param name="place">Where the rows go.</param>
    /// <param name="options">What to do beside; null for nothing.</param>
    /// <param name="cancel">Ends the load while the source is asked: nothing is changed then.</param>
    /// <exception cref="InvalidOperationException">The source gave an error or nothing answers for it, or the place has no room; the message says it.</exception>
    public Task<RefreshResult> LoadAsync(LoadPlace place, RefreshOptions? options = null, CancellationToken cancel = default)
    {
        ArgumentNullException.ThrowIfNull(place);
        _ = Now;
        return Query is { } query ? Loading.Load(query, place, options, cancel, this) : Loading.Load(this, place, options, cancel);
    }

    /// <summary>Does what <see cref="LoadAsync"/> does and waits for it (in a browser only the other one works with sources that take their time).</summary>
    public RefreshResult Load(LoadPlace place, RefreshOptions? options = null, CancellationToken cancel = default) => Refreshing.Wait(() => LoadAsync(place, options, cancel));

    /// <summary>Notes what version of Excel refreshed the connection last, and that the workbook holds its rows.</summary>
    /// <param name="place">Whether cells were filled and not a pivot table's records alone, of which Excel says less (measured).</param>
    /// <param name="saved">Whether the file keeps the rows.</param>
    internal void Refreshed(bool place, bool saved) => Change(element =>
    {
        element.SetAttributeValue("refreshedVersion", "8");
        if (!place)
            return;
        element.SetAttributeValue("saveData", saved ? "1" : null);
        if (Number(element, "type", 0) == 5)
            element.SetAttributeValue("keepAlive", "1");
    });

    /// <summary>Has the connection ask for all rows of its query, as it does not where it filled nothing for a while.</summary>
    internal void Asked(Query? query)
    {
        if (query == null)
            return;
        ChangeCommand(command =>
        {
            command.SetAttributeValue("command", Strings.XString.Encode(ConnectionWords.CommandOf(query.Name)));
            command.SetAttributeValue("commandType", null);
        });
    }
}
