using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Calc.Cubes;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// Calculating what changes reach: the journal tells which rows changed since the last calculation, their cells are
// compared with what they held, and the formulas that read those that differ are marked, those that read these, and so
// on; only they are calculated.
sealed partial class Calculator
{
    /// <summary>Whether the calculation follows what changes in the cells, so that it need not begin anew after each change.</summary>
    public bool Follows => Book.Journal?.Pending != null;

    Dependencies? dependencies;

    /// <summary>The formulas marked by the changes that are still to be calculated.</summary>
    readonly List<(Worksheet Sheet, int Row, int Column)> waiting = [];

    /// <summary>Whether nothing is to be calculated but what <see cref="waiting"/> lists and the changes since reach.</summary>
    bool settled;

    /// <summary>Whether the last calculation came upon formulas that lead back to themselves.</summary>
    bool circles;

    /// <summary>Rows were hidden or shown, or filters changed: formulas that leave out hidden rows are to be calculated.</summary>
    public bool Hid;

    /// <summary>The cells dynamic arrays filled before and fill now, where that changed in the calculation under way.</summary>
    readonly List<(Worksheet Sheet, RangeRef Range)> moved = [];

    readonly List<(Dependencies.Readers Sheet, RangeRef Range)> queue = [];
    readonly List<Dependencies.Area> found = [];
    int run;
    long work;

    /// <summary>
    /// Calculates what changed since the last calculation reaches, and the formulas calculated every time; the whole
    /// workbook where that is not known: the first time, after changes of names, sheets, tables and settings, after rows were put in or taken
    /// out, where something changed that a data table reads, and in workbooks with formulas that lead back to themselves.
    /// </summary>
    public void Recalculate()
    {
        Macros?.Look();
        Arrived();
        var journal = Book.Keep();
        // Data tables that are calculated only when asked to are values like others.
        var tables = Book.CalculationMode != CalculationMode.AutomaticExceptTables;
        if (journal.Pending == null || Stale || !settled || !marked || circles || Frozen || Book.CalculatesEverything || tables && TablesWait)
        {
            CalculateAll(tables);
            journal.Pending ??= [];
            return;
        }
        (Calculated, Changed, Kept, Faults, Circular, Iterated) = (0, 0, 0, 0, 0, null);
        Now = Book.Clock?.Invoke() ?? DateTime.Now;
        settled = false;
        journal.Calculating = true;
        try
        {
            (looped, touched, spillsMoved) = (null, false, false);
            moved.Clear();
            var followed = Reach(everyTime: true) && !(tables && TablesWait);
            for (var round = 0; followed; round++)
            {
                Gathers = true;
                for (var i = 0; i < waiting.Count; i++)
                    Settle(waiting[i].Sheet, waiting[i].Row, waiting[i].Column);
                waiting.Clear();
                Awaited();
                followed = looped is not { Count: > 0 };
                if (!followed || moved.Count == 0)
                    break;
                // What reads the cells dynamic arrays fill now and did not before, or the other way round.
                run++;
                work = 0;
                foreach (var (sheet, range) in moved)
                    queue.Add((dependencies!.Of(sheet), range));
                moved.Clear();
                Blocked();
                followed = round < 8 && Spread();
            }
            settled = followed && !(tables && TablesWait);
        }
        finally
        {
            journal.Calculating = false;
            (Gathers, awaiting) = (false, null);
        }
        if (!settled)
            CalculateAll(tables);
    }

    /// <summary>The index of what formulas read, up to date with the changes so far.</summary>
    internal Dependencies Index()
    {
        var journal = Book.Keep();
        if (!Follows)
        {
            // From now on changes are followed; what they reach is not known before the next calculation.
            journal.Pending = [];
            settled = false;
        }
        if (Stale || dependencies is { Outgrown: true })
            dependencies = null;
        // What the changes reach is marked along with them.
        if (journal.Pending!.Count > 0 && !(settled && Reach(everyTime: false)))
        {
            Learn();
            Stale = true;
        }
        return dependencies ??= new Dependencies(this);
    }

    /// <summary>The changes since the index was last brought up to date are known to it; nothing is marked.</summary>
    void Learn()
    {
        if (Book.Journal is not { Pending: { Count: > 0 } changes } journal)
            return;
        journal.Pending = [];
        journal.Next();
        if (dependencies == null)
            return;
        if (journal.Lost || changes.Any(c => c is TableChange))
        {
            (dependencies, journal.Lost) = (null, false);
            return;
        }
        Compare(changes, mark: false);
    }

    /// <summary>
    /// Marks the formulas that what changed since the last time reaches, and where asked for those calculated every
    /// time. False where that is not known, or is so much that it is quicker to calculate everything.
    /// </summary>
    bool Reach(bool everyTime)
    {
        var journal = Book.Journal!;
        var changes = journal.Pending!;
        if (changes.Count == 0 && !everyTime && !Hid && !Cubed && !Told)
            return true;
        if (dependencies is { Outgrown: true })
            dependencies = null;
        if (journal.Lost || changes.Any(c => c is TableChange))
        {
            Learn();
            return false;
        }
        var index = dependencies;
        if (index == null)
        {
            // Built from the cells as they are now, the index knows every formula that changed.
            index = dependencies = new Dependencies(this);
        }
        if (changes.Count > 0)
        {
            journal.Pending = [];
            journal.Next();
        }
        run++;
        work = 0;
        queue.Clear();
        Compare(changes, mark: true);
        if (Hid)
        {
            foreach (var reader in index.Hiding)
                MarkFormula(reader);
            Hid = false;
        }
        if (Cubed)
        {
            foreach (var reader in index.Cubes)
                MarkFormula(reader);
            cubes!.Renew();
        }
        if (Told)
        {
            foreach (var (sheet, key) in outside!.Outdated())
                MarkFormula(index.Of(sheet), (int)(key >> 14), (int)(key & (Grid.Columns - 1)));
        }
        if (everyTime)
        {
            foreach (var reader in index.Always)
                MarkFormula(reader);
            foreach (var (sheet, key) in Restless)
                MarkFormula(index.Of(sheet), (int)(key >> 14), (int)(key & (Grid.Columns - 1)));
        }
        Blocked();
        return Spread();
    }

    /// <summary>Dynamic arrays with no room for their results may have it now.</summary>
    void Blocked()
    {
        foreach (var sheet in Book.Sheets)
        {
            if (sheet.Arrays.Count == 0)
                continue;
            foreach (var (key, array) in sheet.Arrays)
            {
                if (!array.Dynamic || !array.Range.IsSingleCell)
                    continue;
                var (row, column) = ((int)(key >> 14), (int)(key & (Grid.Columns - 1)));
                if (sheet.Cells.TryGet(row, column, out var cell) && cell.Kind == ValueKind.Error && cell.Number == (double)CellError.Spill)
                    MarkFormula(dependencies!.Of(sheet), row, column);
            }
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // What changed

    /// <summary>Finds the cells that differ from what the changes kept: formulas the index does not know are added to it, and where asked for what differs begins the marking.</summary>
    void Compare(List<Change> changes, bool mark)
    {
        foreach (var change in changes)
        {
            switch (change)
            {
                case RowChange { Content: var had } row:
                    Compare(row.Store, row.At, had.Cells, had.Flags, mark);
                    break;
                case PlaceChange place:
                    Compare(place.Store, place.At, place.Row is { } gone ? gone.Cells : default, place.Row?.Flags ?? RowFlags.None, mark);
                    break;
            }
        }
    }

    void Compare(CellStore store, int r, ReadOnlySpan<Cell> had, RowFlags flags, bool mark)
    {
        var sheet = store.Sheet;
        if (sheet.Index < 0)
            return;
        var row = store.Row(r);
        var cells = row == null ? default : row.Cells;
        Hid |= ((flags ^ (row?.Flags ?? RowFlags.None)) & RowFlags.Hidden) != 0;
        var (i, j) = (0, 0);
        while (i < had.Length || j < cells.Length)
        {
            if (j == cells.Length || i < had.Length && had[i].Column < cells[j].Column)
            {
                if (Holds(in had[i]) && mark)
                    Mark(sheet, r, had[i].Column, false);
                i++;
            }
            else if (i == had.Length || cells[j].Column < had[i].Column)
            {
                ref readonly var cell = ref cells[j++];
                if (cell.HasFormula)
                    dependencies!.Add(sheet, r, cell.Column, cell.Formula!);
                else if ((cell.Flags & CellFlags.TableAnchor) != 0)
                    Placed(sheet, r, cell.Column);
                if (Holds(in cell) && mark)
                    Mark(sheet, r, cell.Column, cell.HasFormula);
            }
            else
            {
                ref readonly var before = ref had[i++];
                ref readonly var cell = ref cells[j++];
                var other = !ReferenceEquals(before.Formula, cell.Formula);
                if (other && cell.HasFormula)
                    dependencies!.Add(sheet, r, cell.Column, cell.Formula!);
                else if ((cell.Flags & ~before.Flags & CellFlags.TableAnchor) != 0)
                    Placed(sheet, r, cell.Column);
                const CellFlags Tied = CellFlags.ArrayAnchor | CellFlags.ArrayPart | CellFlags.TableAnchor;
                if (mark && (other || !SameValue(in before, in cell) || ((before.Flags ^ cell.Flags) & Tied) != 0 || ((before.Flags | cell.Flags) & CellFlags.Dirty) != 0))
                    Mark(sheet, r, cell.Column, cell.HasFormula);
            }
        }

        static bool Holds(in Cell cell) => cell.Kind != ValueKind.Empty || (cell.Flags & (CellFlags.Formula | CellFlags.ArrayPart)) != 0;
    }

    /// <summary>A data table came to a place it was not at.</summary>
    void Placed(Worksheet sheet, int row, int column)
    {
        if (sheet.DataTables.TryGetValue(Grid.Key(row, column), out var table))
            dependencies!.Add(sheet, table);
        Tabled(sheet, false);
    }

    static bool SameValue(in Cell a, in Cell b) => a.Kind == b.Kind && a.Number.Equals(b.Number) && ReferenceEquals(a.Rich, b.Rich) && Equals(a.Cube, b.Cube)
        && (a.Kind != ValueKind.Text || a.TextItem is var x && b.TextItem is var y && (ReferenceEquals(x, y) || x?.ToString() == y?.ToString()));

    /// <summary>A cell differs: its formula is to be calculated, and what reads it.</summary>
    void Mark(Worksheet sheet, int row, int column, bool formula)
    {
        var readers = dependencies!.Of(sheet);
        if (formula)
        {
            ref var cell = ref sheet.Cells.Result(row, column);
            cell.Flags &= ~CellFlags.Dirty;
            MarkFormula(readers, row, column);
        }
        else
            queue.Add((readers, new RangeRef(row, column, row, column)));
        // In the way of an array formula, or no longer.
        if (sheet.Arrays.Count == 0)
            return;
        foreach (var (key, array) in sheet.Arrays)
        {
            if (array.Range.Contains(row, column) && !array.Range.IsSingleCell)
                MarkFormula(readers, (int)(key >> 14), (int)(key & (Grid.Columns - 1)));
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // What the changes reach

    void MarkFormula(long reader)
    {
        var (sheet, row, column) = dependencies!.Place(reader);
        MarkFormula(sheet, row, column);
    }

    /// <summary>Marks a formula, with the cells it fills, and lets the marking go on from them; one that is marked already is passed over.</summary>
    void MarkFormula(Dependencies.Readers readers, int row, int column)
    {
        var sheet = readers.Sheet;
        ref var cell = ref sheet.Cells.Result(row, column);
        if (Unsafe.IsNullRef(in cell))
            return;
        // A data table reads its head and its input cells; what reads the table waits once that gives others results.
        if ((cell.Flags & CellFlags.TableAnchor) != 0)
            Tabled(sheet, false);
        if (!cell.HasFormula || (cell.Flags & CellFlags.Dirty) != 0)
            return;
        cell.Flags |= CellFlags.Dirty;
        waiting.Add((sheet, row, column));
        var range = new RangeRef(row, column, row, column);
        if ((cell.Flags & CellFlags.ArrayAnchor) != 0 && sheet.Arrays.TryGetValue(Grid.Key(row, column), out var array) && !array.Range.IsSingleCell)
        {
            range = array.Range;
            for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
            {
                if (sheet.Cells.Row(r) is not { } line)
                    continue;
                var i = line.Find(range.Column);
                for (i = i < 0 ? ~i : i; i < line.Count && line.Items[i].Column <= range.LastColumn; i++)
                {
                    if ((line.Items[i].Flags & CellFlags.ArrayPart) != 0)
                        line.Items[i].Flags |= CellFlags.Dirty;
                }
            }
        }
        queue.Add((readers, range));
    }

    /// <summary>Marks what reads the cells in the queue, and what reads that, to the end; false where it takes longer than calculating everything.</summary>
    bool Spread()
    {
        var index = dependencies!;
        var most = Math.Max(200_000, 4L * index.Links);
        for (var at = 0; at < queue.Count; at++)
        {
            var (sheet, range) = queue[at];
            found.Clear();
            if (range.IsSingleCell)
            {
                if (sheet.Cells.TryGetValue(Grid.Key(range.Row, range.Column), out var first))
                    Follow(first);
                work += 1 + index.Around(sheet, range.Row, range.Column, run, found);
            }
            else
            {
                if (range.Count <= sheet.Cells.Count)
                {
                    work += range.Count;
                    for (var r = range.Row; r <= range.LastRow; r++)
                    {
                        for (var c = range.Column; c <= range.LastColumn; c++)
                        {
                            if (sheet.Cells.TryGetValue(Grid.Key(r, c), out var first))
                                Follow(first);
                        }
                    }
                }
                else
                {
                    work += sheet.Cells.Count;
                    foreach (var (key, first) in sheet.Cells)
                    {
                        if (range.Contains((int)(key >> 14), (int)(key & (Grid.Columns - 1))))
                            Follow(first);
                    }
                }
                work += sheet.Areas.Count;
                foreach (var area in sheet.Areas.Values)
                {
                    if (area.Run == run || !area.Range.Intersects(range))
                        continue;
                    area.Run = run;
                    found.Add(area);
                }
            }
            foreach (var area in found)
                Follow(area.First);
            if (work > most)
            {
                queue.Clear();
                return false;
            }
        }
        queue.Clear();
        return true;

        void Follow(int link)
        {
            while (link != 0)
            {
                (var reader, link) = index.Link(link);
                work++;
                MarkFormula(reader);
            }
        }
    }
}
