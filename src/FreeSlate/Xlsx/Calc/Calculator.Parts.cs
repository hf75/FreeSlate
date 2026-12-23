using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Calc;

// Calculating a sheet or a range alone, and telling whether something waits to be calculated.
sealed partial class Calculator
{
    /// <summary>The cells a calculation of a part keeps to: every other cell keeps its value and waits on.</summary>
    sealed class Part(Worksheet sheet, RangeRef? range)
    {
        /// <summary>Array formulas that stand outside the range and fill cells of it.</summary>
        public readonly HashSet<long> Anchors = [];

        /// <summary>The formulas calculated so far, and whether one read a cell that waits still: it waits on itself then.</summary>
        public readonly Dictionary<long, bool> Done = [];

        /// <summary>Whether the formula being calculated read a cell that waits.</summary>
        public bool Stood;

        public bool Contains(Worksheet at, int row, int column) => ReferenceEquals(at, sheet) && (range is not { } cells || cells.Contains(row, column) || Anchors.Contains(Grid.Key(row, column)));
    }

    Part? part;

    /// <summary>A cell that is marked, asked for while a part is calculated: whether it is read as it stands.</summary>
    bool Stands(Worksheet sheet, int row, int column)
    {
        var only = part!;
        if (!only.Contains(sheet, row, column))
            return only.Stood = true;
        if (sweeping || !only.Done.TryGetValue(Grid.Key(row, column), out var waits))
            return false;
        only.Stood |= waits;
        return true;
    }

    /// <summary>Calculates a formula of the part.</summary>
    void Within(Worksheet sheet, int row, int column)
    {
        var only = part!;
        var outer = only.Stood;
        only.Stood = false;
        try
        {
            Calculate(sheet, row, column);
            only.Done[Grid.Key(row, column)] = only.Stood;
        }
        finally
        {
            only.Stood |= outer;
        }
    }

    /// <summary>
    /// Calculates the waiting formulas of a sheet, or every formula of a range, in the order they need among themselves;
    /// what they read elsewhere is read as it stands, waiting or not (measured with cells of two sheets that wait on each
    /// other). Data tables are not calculated. A formula that read a cell that waits is calculated again with that one.
    /// </summary>
    public void Calculate(Worksheet sheet, RangeRef? range)
    {
        Refresh();
        HasCalculated = true;
        (Calculated, Changed, Kept, Faults, Circular, Iterated) = (0, 0, 0, 0, 0, null);
        Now = Book.Clock?.Invoke() ?? DateTime.Now;
        var only = new Part(sheet, range);
        // The formulas, and what those that did not wait held.
        var cells = new List<(int Row, int Column, CellValue? Held)>();
        var last = Math.Min(range?.LastRow ?? int.MaxValue, sheet.Cells.RowCount - 1);
        for (var r = range?.Row ?? 0; r <= last; r++)
        {
            if (sheet.Cells.Row(r) is not { Count: > 0 } row)
                continue;
            var at = row.Find(range?.Column ?? 0);
            for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= (range?.LastColumn ?? Grid.Columns - 1); i++)
            {
                ref readonly var cell = ref row.Cells[i];
                if ((cell.Flags & (CellFlags.Formula | CellFlags.ArrayPart)) == 0 || range == null && (cell.Flags & (CellFlags.Dirty | CellFlags.Always)) == 0)
                    continue;
                var (first, column) = (r, (int)cell.Column);
                if (!cell.HasFormula)
                {
                    // A cell an array formula fills: the formula is calculated, wherever it stands.
                    if (sheet.Filling(r, column) is not (var place, { }, _) || !only.Anchors.Add(Grid.Key(place.Row, place.Column)))
                        continue;
                    (first, column) = (place.Row, place.Column);
                }
                ref var formula = ref sheet.Cells.Result(first, column);
                if (Unsafe.IsNullRef(in formula) || !formula.HasFormula)
                    continue;
                cells.Add((first, column, (formula.Flags & CellFlags.Dirty) == 0 ? (CellValue?)formula.Value : null));
                formula.Flags |= CellFlags.Dirty;
            }
        }
        var journal = Book.Journal;
        journal?.Calculating = true;
        (looped, touched, spillsMoved, part) = (null, false, false, only);
        try
        {
            foreach (var (row, column, _) in cells)
                Settle(sheet, row, column);
            Loops();
        }
        finally
        {
            (part, looped) = (null, null);
            journal?.Calculating = false;
        }
        foreach (var (key, waits) in only.Done)
        {
            if (waits)
                Wait(sheet, (int)(key >> 14), (int)(key & (Grid.Columns - 1)));
        }
        // What reads a result of a formula that did not wait and gives another one now (the time of day, a random
        // number) waits.
        var others = cells.Where(c => c.Held is { } held && !held.Equals(sheet[c.Row, c.Column])).ToList();
        if (others.Count == 0 && moved.Count == 0)
            return;
        if (!settled || !Follows || dependencies is not { Outgrown: false } index)
        {
            moved.Clear();
            Stale = true;
            return;
        }
        run++;
        work = 0;
        queue.Clear();
        foreach (var (row, column, _) in others)
            queue.Add((index.Of(sheet), sheet.Arrays.TryGetValue(Grid.Key(row, column), out var array) ? array.Range : new RangeRef(row, column, row, column)));
        foreach (var (target, area) in moved)
            queue.Add((index.Of(target), area));
        moved.Clear();
        if (!Spread())
            Stale = true;
        foreach (var (row, column, _) in cells)
        {
            ref var cell = ref sheet.Cells.Result(row, column);
            if (!Unsafe.IsNullRef(in cell) && !only.Done.GetValueOrDefault(Grid.Key(row, column)))
                cell.Flags &= ~CellFlags.Dirty;
        }
    }

    /// <summary>Leaves a formula, and the cells it fills, waiting.</summary>
    void Wait(Worksheet sheet, int row, int column)
    {
        ref var cell = ref sheet.Cells.Result(row, column);
        if (Unsafe.IsNullRef(in cell))
            return;
        cell.Flags |= CellFlags.Dirty;
        if (settled)
            waiting.Add((sheet, row, column));
        if ((cell.Flags & CellFlags.ArrayAnchor) == 0 || !sheet.Arrays.TryGetValue(Grid.Key(row, column), out var array))
            return;
        for (var r = array.Range.Row; r <= Math.Min(array.Range.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            for (var i = 0; sheet.Cells.Row(r) is { } line && i < line.Count; i++)
            {
                if ((line.Items[i].Flags & CellFlags.ArrayPart) != 0 && array.Range.Contains(r, line.Items[i].Column))
                    line.Items[i].Flags |= CellFlags.Dirty;
            }
        }
    }

    /// <summary>Gives a formula the value 0, as one has that was entered and not calculated; one for several cells keeps what it shows.</summary>
    public void Clear(Worksheet sheet, int row, int column)
    {
        ref var cell = ref sheet.Cells.Result(row, column);
        if (!Unsafe.IsNullRef(in cell) && (cell.Flags & (CellFlags.ArrayAnchor | CellFlags.ArrayPart)) == 0)
            Store(sheet, row, column, Value.Of(0));
    }

    /// <summary>Marks the formulas of a range, and what reads its cells, to be calculated.</summary>
    public void Demand(Worksheet sheet, RangeRef range)
    {
        Refresh();
        if (!Follows || !settled || dependencies is not { Outgrown: false } index)
        {
            Stale = true;
            return;
        }
        run++;
        work = 0;
        queue.Clear();
        for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { Count: > 0 } row)
                continue;
            for (var i = 0; i < row.Count; i++)
            {
                if (row.Cells[i].HasFormula && range.Contains(r, row.Cells[i].Column))
                    MarkFormula(index.Of(sheet), r, row.Cells[i].Column);
            }
        }
        queue.Add((index.Of(sheet), range));
        settled = Spread();
        if (!settled)
            Stale = true;
    }

    /// <summary>
    /// Whether formulas wait to be calculated for changes since the last calculation. Where the changes are followed
    /// (<see cref="Recalculate"/>) exactly what they reach; else every change counts that a formula might read.
    /// </summary>
    public bool Waits()
    {
        if (!Formulas())
            return false;
        if (Stale || !marked || TablesWait)
            return true;
        if (Follows && (Book.Journal!.Pending!.Count > 0 || Hid) && !(settled && Reach(everyTime: false)))
        {
            // More than is worth following: everything is calculated next.
            Learn();
            Stale = true;
            return true;
        }
        if (settled)
            return waiting.Exists(w => w.Sheet.Cells.TryGet(w.Row, w.Column, out var cell) && (cell.Flags & CellFlags.Dirty) != 0);
        return Any(CellFlags.Dirty);
    }

    bool Formulas() => Any(CellFlags.Formula);

    /// <summary>The state of the workbook its data tables were calculated for last.</summary>
    int tabled = -1;

    /// <summary>
    /// Whether data tables wait to be asked for: in the mode that leaves them out, after any change (measured: Excel says so
    /// whatever was changed, and whether a formula reads them or not; what reads them has the values they show).
    /// </summary>
    bool TablesWait => Book.CalculationMode == CalculationMode.AutomaticExceptTables && tabled != Book.Revision && Book.Sheets.Any(s => s.HasCells && s.IsLoaded && s.DataTables.Count > 0);

    /// <summary>Whether a cell of the workbook has one of some flags.</summary>
    bool Any(CellFlags flags)
    {
        foreach (var sheet in Book.Sheets)
        {
            if (!sheet.HasCells)
                continue;
            sheet.Load();
            for (var r = 0; r < sheet.Cells.RowCount; r++)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                for (var i = 0; i < row.Count; i++)
                {
                    if ((row.Cells[i].Flags & flags) != 0)
                        return true;
                }
            }
        }
        return false;
    }
}
