using FreeSlate.Mashup;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>
    /// Fetches everything anew that comes from outside the workbook, as Excel's "Refresh All" does: every connection that fills
    /// a table, a range or a pivot table is asked (<see cref="WorkbookConnection.RefreshWithAll"/>), all of them for the
    /// workbook as it is now; then their rows are put down; then the tables of the data model are filled anew, with the pivot
    /// tables on it, and the pivot tables over data of the workbook are refreshed, new rows among it.
    /// </summary>
    /// <remarks>
    /// While a source answers the thread is the program's: a query whose answer is on its way is evaluated again once it
    /// is there. The queries wait side by side, and what several of them ask for is asked for once.
    /// </remarks>
    /// <param name="options">What to do beside; null for nothing.</param>
    /// <param name="cancel">Ends the refresh while the sources are asked: nothing is changed then.</param>
    /// <returns>
    /// What became of each place, errors among it: one that cannot be fetched or has no room leaves the others to be filled.
    /// </returns>
    /// <exception cref="OperationCanceledException">The refresh was cancelled.</exception>
    public async Task<IReadOnlyList<RefreshResult>> RefreshAsync(RefreshOptions? options = null, CancellationToken cancel = default)
    {
        // Queries read what the workbook's formulas give, and what those read of files is read anew.
        if (options?.Which == null)
            Calculator.Answers.Again(k => k is Xlsx.Calc.FunctionKey { Name: var name } && Xlsx.Calc.Functions.Imports(name));
        await RecalculateAsync(cancel).ConfigureAwait(true);
        var said = new MashupAnswers(Refreshing.IsWaiting);
        var answers = await Fetching.Fetch(this, Connections.Where(options?.Which ?? (c => c.RefreshWithAll)).Where(Refreshing.Fills).ToList(), said, c => c.QueryName != null, connection =>
        {
            options?.Progress?.Report(connection);
            return Fetching.Fetch(connection, said, cancel);
        }).ConfigureAwait(true);
        // The tables of the data model: all, or those of the connections asked for.
        List<Xlsx.Model.ModelTable> modeled = [];
        if (HasModel)
            modeled = [.. (options?.Which is { } which ? Connections.Where(which).SelectMany(ModelLoading.Tables) : Model.Tables.Where(t => t.SourceKind is Xlsx.Model.ModelSourceKind.Worksheet or Xlsx.Model.ModelSourceKind.Query)).Distinct()];
        var rows = await ModelLoading.Fetch(this, modeled, options, said, cancel).ConfigureAwait(true);
        cancel.ThrowIfCancellationRequested();
        if (options?.Step is { } step)
            History.Begin(step);
        var results = answers.SelectMany(Refreshing.Apply).ToList();
        results.AddRange(ModelLoading.Apply(this, modeled, rows));
        if (options?.Which != null)
            return results;
        Recalculate();
        foreach (var cache in PivotCaches.Where(c => c.SourceKind is PivotSourceKind.Range or PivotSourceKind.Table or PivotSourceKind.Name).ToList())
        {
            string? error = null;
            try
            {
                cache.Refresh();
            }
            catch (InvalidOperationException refused)
            {
                error = refused.Message;
            }
            results.Add(new RefreshResult(null) { Records = cache, Rows = error == null ? cache.RecordCount : 0, Error = error, Time = Fetching.Now(this) });
        }
        return results;
    }

    /// <summary>
    /// Does what <see cref="RefreshAsync"/> does and waits for it. In a browser a source that takes its time cannot be waited
    /// for: there only the other one works.
    /// </summary>
    public IReadOnlyList<RefreshResult> Refresh(RefreshOptions? options = null, CancellationToken cancel = default) => Refreshing.Wait(() => RefreshAsync(options, cancel));
}
