using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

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
    /// Calculates the waiting formulas of a sheet and its data tables, or every formula of a range, in the order they need
    /// among themselves; what they read elsewhere is read as it stands, waiting or not (measured with cells of two sheets
    /// that wait on each other). The data tables of a range are left alone (measured). A formula that read a cell that waits is
    /// calculated again with that one.
    /// </summary>
    public void Calculate(Worksheet sheet, RangeRef? range)
    {
        Refresh();
        HasCalculated = true;
        (Calculated, Changed, Kept, Faults, Circular, Iterated) = (0, 0, 0, 0, 0, null);
        Now = Book.Clock?.Invoke() ?? DateTime.Now;
        // What the parts calculated before waits no more.
        waiting.RemoveAll(w => !w.Sheet.Cells.TryGet(w.Row, w.Column, out var cell) || (cell.Flags & CellFlags.Dirty) == 0);
        var only = new Part(sheet, range);
        var tables = range == null && sheet.DataTables.Count > 0;
        // The formulas, and what those that did not wait held: all of the sheet where data tables put other values into its cells.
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
                if ((cell.Flags & (CellFlags.Formula | CellFlags.ArrayPart)) == 0 || range == null && !tables && (cell.Flags & (CellFlags.Dirty | CellFlags.Always)) == 0)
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
            if (tables)
            {
                Tables(sheet);
                foreach (var (row, column, _) in cells)
                    Settle(sheet, row, column);
                Loops();
                Rest(sheet);
            }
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
        if (Known() is not { } index)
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

    /// <summary>
    /// The data tables of the sheet that is calculated alone. The formulas of other sheets keep their values whatever the input
    /// cells hold: a table whose formula goes through another sheet has one value throughout, and waits on. One table reads
    /// another as it stood before, wherever the two lie and whichever was made first, and waits on where that changes (all
    /// of it measured). The formulas of the sheet wait then, those that read the results among them.
    /// </summary>
    void Tables(Worksheet sheet)
    {
        var done = true;
        var results = new List<(DataTable Table, Value[] Values)>();
        foreach (var table in sheet.DataTables.Values.ToList())
        {
            // What the input cells reach on other sheets is marked as long: so it is known whether the table reads any of it.
            var reached = waiting.Count;
            if (Known() is { } index)
            {
                run++;
                work = 0;
                queue.Clear();
                foreach (var input in (string?[])[table.Input1, table.Input2])
                {
                    if (input != null && CellRef.TryParse(input, out var at))
                        queue.Add((index.Of(sheet), new RangeRef(at.Row, at.Column, at.Row, at.Column)));
                }
                done &= Spread();
            }
            part!.Stood = false;
            results.Add((table, Results(sheet, table)));
            done &= !part.Stood;
            for (var i = reached; i < waiting.Count; i++)
                Flag(waiting[i].Sheet, waiting[i].Row, waiting[i].Column, dirty: false);
            waiting.RemoveRange(reached, waiting.Count - reached);
        }
        foreach (var (table, values) in results)
        {
            if (Fill(sheet, table, values) > 0)
                moved.Add((sheet, table.Range));
        }
        Tabled(sheet, done);
        Anew(sheet);
    }

    /// <summary>The index of what formulas read, where changes are followed and everything but what is listed as waiting is calculated; else null.</summary>
    Dependencies? Known() => !Follows || !settled ? null : dependencies is { Outgrown: false } index ? index : dependencies = new Dependencies(this);

    /// <summary>All formulas of the sheet calculated alone are to be calculated again, with what its cells hold now.</summary>
    void Anew(Worksheet sheet)
    {
        part!.Done.Clear();
        Mark(sheet);
        (looped, touched) = (null, false);
    }

    /// <summary>The results of a sheet's data tables wait for nothing.</summary>
    static void Rest(Worksheet sheet)
    {
        foreach (var table in sheet.DataTables.Values)
        {
            for (var r = table.Range.Row; r <= Math.Min(table.Range.LastRow, sheet.Cells.RowCount - 1); r++)
            {
                for (var i = 0; sheet.Cells.Row(r) is { } line && i < line.Count; i++)
                {
                    if (table.Range.Contains(r, line.Items[i].Column))
                        line.Items[i].Flags &= ~CellFlags.Dirty;
                }
            }
        }
    }

    /// <summary>Leaves a formula, and the cells it fills, waiting.</summary>
    void Wait(Worksheet sheet, int row, int column)
    {
        if (Flag(sheet, row, column, dirty: true) && settled)
            waiting.Add((sheet, row, column));
    }

    /// <summary>Marks a formula, with the cells it fills, or takes the mark away; false where there is no cell.</summary>
    static bool Flag(Worksheet sheet, int row, int column, bool dirty)
    {
        ref var cell = ref sheet.Cells.Result(row, column);
        if (Unsafe.IsNullRef(in cell))
            return false;
        Set(ref cell, dirty);
        if ((cell.Flags & CellFlags.ArrayAnchor) == 0 || !sheet.Arrays.TryGetValue(Grid.Key(row, column), out var array))
            return true;
        for (var r = array.Range.Row; r <= Math.Min(array.Range.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            for (var i = 0; sheet.Cells.Row(r) is { } line && i < line.Count; i++)
            {
                if ((line.Items[i].Flags & CellFlags.ArrayPart) != 0 && array.Range.Contains(r, line.Items[i].Column))
                    Set(ref line.Items[i], dirty);
            }
        }
        return true;

        static void Set(ref Cell cell, bool dirty) => cell.Flags = dirty ? cell.Flags | CellFlags.Dirty : cell.Flags & ~CellFlags.Dirty;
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
        if (Known() is not { } index)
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
        Arrived();
        if (Stale || !marked || TablesWait)
            return true;
        if (Follows && (Book.Journal!.Pending!.Count > 0 || Hid || Cubed || Told) && !(settled && Reach(everyTime: false)))
        {
            // More than is worth following: everything is calculated next.
            Learn();
            Stale = true;
            return true;
        }
        // The changes may have reached one.
        if (TablesWait)
            return true;
        if (settled)
            return waiting.Exists(w => w.Sheet.Cells.TryGet(w.Row, w.Column, out var cell) && (cell.Flags & CellFlags.Dirty) != 0);
        return Any(CellFlags.Dirty);
    }

    bool Formulas() => Any(CellFlags.Formula);

    /// <summary>The sheets whose data tables were calculated, and nothing they read changed since.</summary>
    readonly HashSet<Worksheet> tabled = [];

    void Tabled(Worksheet sheet, bool done)
    {
        if (done)
            tabled.Add(sheet);
        else
            tabled.Remove(sheet);
    }

    /// <summary>
    /// Whether data tables wait to be calculated: something they read changed, a value or a formula at their head, an input
    /// cell, or what the formulas read. A cell beside them is nothing to them, nor is the first one of a table with one input
    /// cell (measured with Excel's CalculationState).
    /// </summary>
    bool TablesWait => Book.Sheets.Any(s => HasTables(s) && !tabled.Contains(s));

    static bool HasTables(Worksheet sheet) => sheet is { HasCells: true, IsLoaded: true, DataTables.Count: > 0 };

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
