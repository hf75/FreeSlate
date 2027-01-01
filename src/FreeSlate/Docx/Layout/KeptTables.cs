namespace FreeSlate.Docx.Layout;

/// <summary>
/// What the tables within the cells of a table came to where they were laid out. Every cut of a page through a cell lays out its content again
/// (see CellPart.Cuts), which does the same with the tables in it: each of these is laid out once for what it stands in, or the work would
/// grow with a power of how deep tables lie in each other.
/// </summary>
sealed class KeptTables<TScope> where TScope : struct, IEquatable<TScope>
{
    readonly Dictionary<TableModel, List<(TScope Scope, double Available, PageFields? Fields, string? Before, TableBox Box)>> laid = new(ReferenceEqualityComparer.Instance);

    /// <summary>The table as it was laid out before under the very same conditions, or as it is laid out now.</summary>
    public TableBox Laid(TableModel table, TScope scope, double available, PageFields? fields, string? before, Func<TableBox> lay)
    {
        if (!laid.TryGetValue(table, out var known))
            laid[table] = known = [];
        foreach (var one in known)
        {
            if (one.Available == available && one.Before == before && Equals(one.Fields, fields) && one.Scope.Equals(scope))
                return one.Box;
        }
        var box = lay();
        known.Add((scope, available, fields, before, box));
        return box;
    }
}
