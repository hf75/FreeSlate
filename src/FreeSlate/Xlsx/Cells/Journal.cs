namespace FreeSlate.Xlsx.Cells;

/// <summary>
/// What the rows of the workbook's sheets held before they were changed, in the order of the changes: with it changes
/// are undone and done again (see History), and the calculation finds the cells that changed since the last one (see
/// Calculator.Recalculate). A row is kept once in a stretch, the first time it is changed; whoever wants to know what
/// was there at a moment begins a new stretch then.
/// </summary>
sealed class Journal
{
    /// <summary>The number of the stretch, counting up from 1.</summary>
    public int Stretch { get; private set; } = 1;

    /// <summary>What was kept in the stretch so far.</summary>
    public List<Change> Changes { get; private set; } = [];

    /// <summary>Ends the stretch and begins the next one; gives what was kept in the one that ended.</summary>
    public List<Change> Next()
    {
        Stretch++;
        var ended = Changes;
        if (ended.Count > 0)
            Changes = [];
        return ended;
    }

    /// <summary>Keeps what a row holds before it is changed, where the stretch has not kept it yet.</summary>
    public void Keep(CellStore store, int at, OwnRow row)
    {
        if (row.Kept == Stretch)
            return;
        row.Kept = Stretch;
        Changes.Add(new RowChange(store, at, row, row.Copy()));
    }

    /// <summary>Keeps which row stood at a place before another is put there or it is taken away.</summary>
    public void Place(CellStore store, int at, OwnRow? row)
    {
        if (tables != Stretch || !Changes.Any(c => c is TableChange && ReferenceEquals(c.Store, store)))
            Changes.Add(new PlaceChange(store, at, row, store.RowCount));
    }

    int tables;

    /// <summary>Keeps the whole table of a sheet's rows before rows move in it.</summary>
    public void Table(CellStore store, OwnRow?[] rows, int rowCount)
    {
        if (tables == Stretch && Changes.Any(c => c is TableChange && ReferenceEquals(c.Store, store)))
            return;
        tables = Stretch;
        Changes.Add(new TableChange(store, rows.AsSpan(0, rowCount).ToArray(), rowCount));
    }

    /// <summary>Puts back what was kept, from the last change to the first; what was there is kept in its place, so that <see cref="Repeat"/> brings it back.</summary>
    public static void Revert(List<Change> changes)
    {
        for (var i = changes.Count - 1; i >= 0; i--)
            changes[i].Exchange();
    }

    /// <summary>Makes changes again that were taken back.</summary>
    public static void Repeat(List<Change> changes)
    {
        foreach (var change in changes)
            change.Exchange();
    }
}

/// <summary>A change of a sheet's rows with what was there before it.</summary>
abstract class Change(CellStore store)
{
    public readonly CellStore Store = store;

    /// <summary>Puts back what was kept and keeps what was there.</summary>
    public abstract void Exchange();
}

/// <summary>A row was changed.</summary>
sealed class RowChange(CellStore store, int at, OwnRow row, OwnRow.Content content) : Change(store)
{
    public readonly int At = at;
    public readonly Row Row = row;
    public OwnRow.Content Content { get; private set; } = content;

    public override void Exchange()
    {
        // Its next change is one of another stretch: what is there now is kept here.
        row.Kept = 0;
        Content = row.Exchange(Content);
    }
}

/// <summary>A row was put at a place, or taken away from it.</summary>
sealed class PlaceChange(CellStore store, int at, OwnRow? row, int rowCount) : Change(store)
{
    OwnRow? row = row;
    int rowCount = rowCount;

    public readonly int At = at;
    public Row? Row => row;

    public override void Exchange()
    {
        (row, rowCount) = Store.Exchange(At, row, rowCount);
        row?.Kept = 0;
    }
}

/// <summary>Rows moved in a sheet's table.</summary>
sealed class TableChange(CellStore store, OwnRow?[] rows, int rowCount) : Change(store)
{
    OwnRow?[] rows = rows;
    int rowCount = rowCount;

    public override void Exchange() => (rows, rowCount) = Store.Exchange(rows, rowCount);
}
