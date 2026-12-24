using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

// Fetching the rows of one place anew.
public sealed partial class QueryTable
{
    /// <summary>
    /// Fetches the rows anew and puts them where the old ones were, as Excel's "Refresh" does for the cell a user stands in.
    /// Other places the connection fills stay as they are.
    /// </summary>
    /// <param name="options">What to do beside; null for nothing.</param>
    /// <param name="cancel">Ends the refresh while the source is asked: nothing is changed then.</param>
    /// <exception cref="InvalidOperationException">
    /// The source gave an error, nothing answers for the connection, there is no room for the rows, or refreshing is switched
    /// off: the message says it, and the cells are as they were.
    /// </exception>
    public async Task<RefreshResult> RefreshAsync(RefreshOptions? options = null, CancellationToken cancel = default)
    {
        if (!RefreshAllowed)
            throw new InvalidOperationException($"Refreshing {Name} is switched off.");
        var connection = Connection ?? throw new InvalidOperationException($"The workbook has the connection of {Name} no more.");
        options?.Progress?.Report(connection);
        Workbook.Recalculate();
        var fetched = await Fetching.Fetch(connection, new MashupAnswers(Refreshing.IsWaiting), cancel).ConfigureAwait(true);
        cancel.ThrowIfCancellationRequested();
        if (options?.Step is { } step)
            Workbook.History.Begin(step);
        if (fetched.Error is { } error)
            fetched.Query?.Failed(fetched);
        var result = Refreshing.Fill(this, fetched);
        return result.Error == null ? result : throw new InvalidOperationException(result.Error);
    }

    /// <summary>Does what <see cref="RefreshAsync"/> does and waits for it (in a browser only the other one works with sources that take their time).</summary>
    public RefreshResult Refresh(RefreshOptions? options = null, CancellationToken cancel = default) => Refreshing.Wait(() => RefreshAsync(options, cancel));
}
