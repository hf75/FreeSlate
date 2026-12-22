namespace FreeSlate.Xlsx.Cells;

/// <summary>
/// What the workbook held before it was changed, in the order of the changes: with it changes are undone and done again
/// (see History), and the calculation finds the cells that changed since the last one (see Calculator.Recalculate). A
/// row is kept once in a stretch, the first time it is changed; whoever wants to know what was there at a moment begins
/// a new stretch then.
/// </summary>
sealed class Journal
{
    /// <summary>The number of the stretch, counting up from 1.</summary>
    public int Stretch { get; private set; } = 1;

    /// <summary>Where the changes of the user's step go, null where none is under way.</summary>
    public List<Change>? Step;

    /// <summary>Where the changes since the last calculation go, null where the calculation does not follow them.</summary>
    public List<Change>? Pending;

    /// <summary>Whether something was changed that is no calculated result, since the step began.</summary>
    public bool Edited;

    /// <summary>Whether what changes now is the calculation's doing: the cells an array formula fills.</summary>
    public bool Calculating
    {
        get => calculating;
        set
        {
            if (calculating != value)
                (calculating, Stretch) = (value, Stretch + 1);
        }
    }

    bool calculating;

    /// <summary>Ends the stretch: what is changed from now on is kept as it is now.</summary>
    public void Next() => Stretch++;

    /// <summary>Whether so much changed since the last calculation that it was not kept for it.</summary>
    public bool Lost;

    public void Add(Change change)
    {
        Step?.Add(change);
        if (calculating)
            return;
        Follow(change);
        Edited = true;
    }

    void Follow(Change change)
    {
        if (Pending == null)
            return;
        if (Pending.Count >= 1 << 20)
        {
            Pending.Clear();
            Lost = true;
        }
        Pending.Add(change);
    }

    /// <summary>Keeps what a row holds before it is changed, where the stretch has not kept it yet.</summary>
    public void Keep(CellStore store, int at, OwnRow row)
    {
        if (row.Kept == Stretch)
            return;
        row.Kept = Stretch;
        Add(new RowChange(store, at, row, row.Copy()));
    }

    /// <summary>Keeps which row stood at a place before another is put there or it is taken away.</summary>
    public void Place(CellStore store, int at, OwnRow? row)
    {
        if (store.Kept != Stretch)
            Add(new PlaceChange(store, at, row, store.RowCount));
    }

    /// <summary>Keeps the whole table of a sheet's rows before rows move in it.</summary>
    public void Table(CellStore store, OwnRow?[] rows, int rowCount)
    {
        if (store.Kept == Stretch)
            return;
        store.Kept = Stretch;
        Add(new TableChange(store, rows.AsSpan(0, rowCount).ToArray(), rowCount));
    }

    /// <summary>Puts back what changes kept, from the last to the first; what was there is kept in its place, so that <see cref="Repeat"/> brings it back.</summary>
    public void Revert(List<Change> changes)
    {
        for (var i = changes.Count - 1; i >= 0; i--)
            Exchange(changes[i]);
        Next();
    }

    /// <summary>Makes changes again that were taken back.</summary>
    public void Repeat(List<Change> changes)
    {
        foreach (var change in changes)
            Exchange(change);
        Next();
    }

    void Exchange(Change change)
    {
        change.Exchange();
        // For the calculation it is a change like others: what it keeps now is what was there before.
        Follow(change);
    }
}

/// <summary>A change with what was there before it.</summary>
abstract class Change
{
    /// <summary>Puts back what was kept and keeps what was there.</summary>
    public abstract void Exchange();
}

/// <summary>A row was changed.</summary>
sealed class RowChange(CellStore store, int at, OwnRow row, OwnRow.Content content) : Change
{
    public readonly CellStore Store = store;
    public readonly int At = at;
    public OwnRow.Content Content { get; private set; } = content;

    public override void Exchange() => Content = row.Exchange(Content);
}

/// <summary>A row was put at a place, or taken away from it.</summary>
sealed class PlaceChange(CellStore store, int at, OwnRow? row, int rowCount) : Change
{
    OwnRow? row = row;
    int rowCount = rowCount;

    public readonly CellStore Store = store;
    public readonly int At = at;
    public Row? Row => row;

    public override void Exchange() => (row, rowCount) = Store.Exchange(At, row, rowCount);
}

/// <summary>Rows moved in a sheet's table.</summary>
sealed class TableChange(CellStore store, OwnRow?[] rows, int rowCount) : Change
{
    OwnRow?[] rows = rows;
    int rowCount = rowCount;

    public override void Exchange() => (rows, rowCount) = store.Exchange(rows, rowCount);
}
