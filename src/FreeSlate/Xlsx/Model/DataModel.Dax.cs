using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model;

// The language of the model: queries, and measures under filters.
public sealed partial class DataModel
{
    /// <summary>What calculation keeps of the model until it changes.</summary>
    internal ModelStore? Store;

    internal readonly Lock StoreLock = new();

    /// <summary>
    /// The table a query in DAX gives: EVALUATE with a table, before it DEFINE with measures and variables of its own, behind it ORDER BY. Of a query
    /// with several EVALUATE it is the first one's (see <see cref="EvaluateAll"/>).
    /// </summary>
    /// <exception cref="DaxException">The query is wrong or has no result; <see cref="DaxException.Error"/> says which, <see cref="DaxException.Position"/> where.</exception>
    /// <exception cref="OperationCanceledException">The run was ended by <see cref="DaxOptions.Cancellation"/>.</exception>
    public DaxTable Evaluate(string query, DaxOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(query);
        return Query.Run(this, query, options ?? DaxOptions.Default, true)[0];
    }

    /// <summary>The tables a query gives, one for each EVALUATE.</summary>
    /// <exception cref="DaxException">The query is wrong or has no result.</exception>
    public IReadOnlyList<DaxTable> EvaluateAll(string query, DaxOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(query);
        return Query.Run(this, query, options ?? DaxOptions.Default, false);
    }
}
