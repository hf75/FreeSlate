using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Calc.Cubes;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// A workbook's calculation: what formulas are calculated with (the culture, the date system, the clock), and the
/// calculation itself. Every cell with a formula that is to be calculated anew is marked; a cell is calculated when
/// it is asked for its value, which calculates the cells it reads first, so each is calculated once and in the order
/// the formulas need. Every read of a cell's value by a formula goes through <see cref="Read"/>.
/// </summary>
sealed partial class Calculator
{
    public Calculator(Workbook book)
    {
        Book = book;
        Now = DateTime.Now;
    }

    public readonly Workbook Book;

    public Culture Culture => Book.Culture;

    public bool Date1904 => Book.Date1904;

    /// <summary>The moment the calculation counts as now: NOW and TODAY give it, and a date written without a year is of its year.</summary>
    public DateTime Now;

    /// <summary>A text as the number it reads as ("1,5", "5 %", "1.5.2020", "12:30"), where it reads as one.</summary>
    public bool TryNumber(string text, out double number) => Culture.TryParseNumber(text, Date1904, Now.Year, out number);

    /// <summary>A text read as a date, a time or both; a plain number is none.</summary>
    public bool TryDateTime(string text, out double number) => Culture.TryParseDateTime(text, Date1904, Now.Year, out number);

    /// <summary>The numbers RAND and its like draw from; a host that wants the same numbers again gives its own.</summary>
    public Random Random = new();

    // ----------------------------------------------------------------------------------------------------------
    // Reading cells

    /// <summary>A stored cell's value as formulas see it.</summary>
    public static Value ValueOf(in Cell cell) => cell.Rich is { } rich ? Value.Of(rich) : cell.Kind switch
    {
        ValueKind.Number => cell.Item is null or Formula ? Value.Raw(cell.Number) : Value.Of(cell.Number, cell.Cube),
        ValueKind.Text => TextOf(cell.Held!),
        ValueKind.Logical => cell.Number != 0 ? Value.True : Value.False,
        ValueKind.Error => Value.Fail((CellError)(byte)cell.Number),
        _ => Value.Empty,
    };

    static Value TextOf(object text) => text is string plain ? Value.Of(plain) : text is CubeResult cube ? Value.Of(cube) : Value.Of(text.ToString()!);

    /// <summary>Whether cells are read for a function that has no use for rich values: an entity, a picture, a link is #VALUE! to it, a number with fields of its own the number.</summary>
    public bool Plainly;

    /// <summary>A stored cell's value as the function being calculated sees it.</summary>
    public Value Seen(in Cell cell) => Plainly ? ValueOf(in cell).Plain : ValueOf(in cell);

    /// <summary>A cell's value for a formula; a cell still to be calculated is calculated first. An empty value for a cell the sheet does not have.</summary>
    public Value Read(Worksheet sheet, int row, int column)
    {
        if (!sheet.IsLoaded)
            Load(sheet);
        ref var cell = ref sheet.Cells.Result(row, column);
        if (Unsafe.IsNullRef(in cell))
            return Value.Empty;
        if ((cell.Flags & (CellFlags.Dirty | CellFlags.Busy)) != 0)
        {
            Demand(sheet, row, column);
            cell = ref sheet.Cells.Result(row, column);
            if (Unsafe.IsNullRef(in cell))
                return Value.Empty;
        }
        return Seen(in cell);
    }

    /// <summary>Reads a sheet that was not needed before; where a calculation is under way, its formulas are part of it.</summary>
    void Load(Worksheet sheet)
    {
        sheet.Load();
        if (marked)
            Mark(sheet);
    }

    /// <summary>The sheets a reference names before its exclamation mark; false where the workbook has none of the name, or the sheet has no cells.</summary>
    public bool Sheets(SheetPrefix prefix, out Worksheet first, out Worksheet? last)
    {
        if (prefix.BoundVersion != Book.SheetsVersion)
        {
            var from = prefix.First == null ? null : Book.Sheet(prefix.First);
            var to = prefix.Last == null ? null : Book.Sheet(prefix.Last);
            prefix.Bound = from is { HasCells: true } && (prefix.Last == null || to is { HasCells: true })
                ? new SheetSpan(from, to == null || ReferenceEquals(to, from) ? null : to)
                : null;
            prefix.BoundVersion = Book.SheetsVersion;
        }
        if (prefix.Bound is SheetSpan span)
        {
            (first, last) = (span.First, span.Last);
            return true;
        }
        (first, last) = (null!, null);
        return false;
    }

    sealed class SheetSpan(Worksheet first, Worksheet? last)
    {
        public readonly Worksheet First = first;
        public readonly Worksheet? Last = last;
    }

    // ----------------------------------------------------------------------------------------------------------
    // What the engine does not calculate itself

    Dictionary<string, Call>? hosted;

    /// <summary>
    /// Gives the calculation a function of the host's by name: where a formula names a function Excel does not have
    /// (one written in a macro language, an add-in's), this is called. The seam through which an interpreter of
    /// macros would give its functions to formulas.
    /// </summary>
    public void Register(string name, Call function) =>
        (hosted ??= new Dictionary<string, Call>(StringComparer.OrdinalIgnoreCase))[name] = function;

    public void Unregister(string name) => hosted?.Remove(name);

    public Call? Host(string name) => hosted != null && hosted.TryGetValue(name, out var function) ? function : null;

    /// <summary>
    /// A range of another workbook ([1]Sheet1!A1:B2): among the values the file keeps of it. A link to this workbook
    /// itself ([0]) is an ordinary reference.
    /// </summary>
    public Value External(Evaluator evaluator, SheetPrefix prefix, RangeRef range)
    {
        if (prefix.Book == "0")
        {
            var first = prefix.First == null ? null : Book.Sheet(prefix.First);
            return first is { HasCells: true } ? Value.Of(new Reference(first, range)) : Value.BadReference;
        }
        return Book.Links.Refer(prefix, range);
    }

    /// <summary>A name of another workbook: where it stands for a range, the values the file keeps of that range.</summary>
    public Value External(Evaluator evaluator, SheetPrefix prefix, string name)
    {
        if (prefix.Book == "0")
            return Book.Names.Find(name, prefix.First == null ? null : Book.Sheet(prefix.First)) is { Parts: { } own }
                ? evaluator.Eval(own.Root, State.Arrays) : Value.BadName;
        if (Book.Links.Book(prefix.Book!) is not { } other)
            return Value.BadReference;
        return other.Kind switch
        {
            LinkSourceKind.Workbook => Book.Links.Named(other, prefix, name),
            // What another program gives while it runs, and what the file keeps of it.
            LinkSourceKind.Dde => Book.Live.Read(evaluator, LiveKind.Dde, other.Program, other.About, [name], other.Item(name)) ?? evaluator.NotAvailable("a value of another program"),
            _ => evaluator.NotAvailable("an object of another program"),
        };
    }

    /// <summary>Whether there is room on the stack for another level of functions calling functions.</summary>
    public bool EnoughStack() => RuntimeHelpers.TryEnsureSufficientExecutionStack();

    // ----------------------------------------------------------------------------------------------------------
    // Calculating

    /// <summary>The formulas are marked for calculation: cells are calculated as they are asked for.</summary>
    bool marked;

    /// <summary>Something changed since the cells were last marked: values, formulas, names.</summary>
    public bool Stale = true;

    /// <summary>
    /// The cells keep the values they have: a formula calculated on its own (see <see cref="Evaluate"/>) reads what
    /// the workbook holds and nothing else is calculated for it. For checks that hold one formula at a time against
    /// the values another program gave the cells.
    /// </summary>
    public bool Frozen;

    /// <summary>
    /// What comes out otherwise with every calculation without a cause in the workbook (the time of day, random
    /// numbers) is not calculated: such a formula keeps the value it has. For checks against another program's values.
    /// </summary>
    public bool Pinned;

    readonly List<Evaluator> evaluators = [];
    int level;

    /// <summary>How many cells' calculations may wait on each other before the calculation starts over from the deepest (the stack is not endless).</summary>
    const int Deepest = 180;

    /// <summary>What the last calculation did, for reports and checks.</summary>
    public int Calculated, Changed, Kept, Faults, Circular;

    /// <summary>The formulas the engine could not calculate and why, by what was missing; counted while <see cref="Missing"/> is set.</summary>
    public Dictionary<string, int>? Missing;

    /// <summary>The cells that threw while they were calculated (a fault of the engine's), while it is set.</summary>
    public List<string>? FaultList;

    /// <summary>A dynamic array filled other cells than before: cells calculated earlier may have read what was there.</summary>
    bool spillsMoved;

    /// <summary>Thrown where calculations wait on each other too deep: the calculation starts again with the cell it reached.</summary>
    sealed class TooDeepException(Worksheet sheet, int row, int column) : Exception
    {
        public readonly Worksheet Sheet = sheet;
        public readonly int Row = row, Column = column;
    }

    Evaluator Take()
    {
        if (level == evaluators.Count)
            evaluators.Add(new Evaluator(this));
        return evaluators[level++];
    }

    /// <summary>Marks every formula of a sheet for calculation, and every cell an array formula fills.</summary>
    void Mark(Worksheet sheet)
    {
        var cells = sheet.Cells;
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            for (var i = 0; i < row.Count; i++)
            {
                if ((row.Cells[i].Flags & (CellFlags.Formula | CellFlags.ArrayPart)) != 0)
                    row.Items[i].Flags = (row.Items[i].Flags | CellFlags.Dirty) & ~CellFlags.Busy;
            }
        }
    }

    /// <summary>Marks for calculation what changed since the formulas were last marked reaches: all formulas of the workbook where that is not known.</summary>
    public void Refresh()
    {
        if (Frozen)
            return;
        Macros?.Look();
        Arrived();
        if (Trusts)
            return;
        if (!Stale && marked)
        {
            if (!Cubed && !Told && (!Follows || Book.Journal!.Pending!.Count == 0 && !Hid) || Follows && settled && Reach(everyTime: false))
                return;
        }
        settled = false;
        MarkAll();
    }

    /// <summary>Marks all formulas of the workbook for calculation.</summary>
    void MarkAll()
    {
        if (Stale)
        {
            dependencies = null;
            // Nor is it known what the data tables read of the changes.
            tabled.Clear();
        }
        Learn();
        waiting.Clear();
        Restless.Clear();
        Hid = false;
        cubes?.Renew();
        outside?.Renew();
        foreach (var sheet in Book.Sheets)
        {
            if (!sheet.HasCells)
                continue;
            sheet.Load();
            Mark(sheet);
        }
        (marked, Stale, looped, awaiting) = (true, false, null, null);
    }

    /// <summary>Whether the workbook, or a part of it, was calculated since it was opened.</summary>
    public bool HasCalculated;

    /// <summary>Calculates every formula of the workbook anew, and then its data tables unless those are to stay as they are.</summary>
    public void CalculateAll(bool tables = true)
    {
        Macros?.Look();
        Arrived();
        HasCalculated = true;
        (Calculated, Changed, Kept, Faults, Circular, Iterated) = (0, 0, 0, 0, 0, null);
        Now = Book.Clock?.Invoke() ?? DateTime.Now;
        settled = false;
        var journal = Book.Journal;
        journal?.Calculating = true;
        try
        {
            if (!Frozen)
            {
                foreach (var sheet in Book.Sheets.Where(s => s.HasCells))
                    sheet.Load();
                Remember();
            }
            Pass();
            circles = looped is { Count: > 0 };
            Loops();
            bare = null;
            if (tables)
            {
                Tables();
                foreach (var sheet in Book.Sheets.Where(HasTables))
                    Tabled(sheet, true);
            }
            settled = true;
        }
        finally
        {
            moved.Clear();
            journal?.Calculating = false;
            (Gathers, awaiting, bare) = (false, null, null);
        }
    }

    /// <summary>Calculates every formula of the workbook anew.</summary>
    void Pass()
    {
        // A dynamic array that fills other cells than before may have been read too early by a cell calculated before it: once more then.
        for (var pass = 0; pass < 3; pass++)
        {
            if (!Frozen)
                MarkAll();
            (looped, touched, spillsMoved) = (null, false, false);
            Gathers = !Frozen;
            foreach (var sheet in Book.Sheets)
            {
                if (!sheet.HasCells)
                    continue;
                var cells = sheet.Cells;
                for (var r = 0; r < cells.RowCount; r++)
                {
                    // A row's cells may move while it is gone through (a formula that spills): by index, checked anew.
                    for (var i = 0; cells.Row(r) is { } row && i < row.Count; i++)
                    {
                        if ((row.Cells[i].Flags & CellFlags.Dirty) != 0)
                            Settle(sheet, r, row.Cells[i].Column);
                    }
                }
            }
            Awaited();
            if (!spillsMoved)
                break;
        }
    }

    /// <summary>
    /// The data tables of the workbook (what-if analysis), calculated after the rest as Excel does: each result is the
    /// value of its formula with the input cells holding the values at the head of its column and row, the workbook
    /// calculated anew for each; then all formulas once more, those that read the results among them. What the
    /// calculation reports counts the workbook's own formulas once.
    /// </summary>
    void Tables()
    {
        if (Frozen)
            return;
        List<(Worksheet Sheet, DataTable Table)>? tables = null;
        foreach (var sheet in Book.Sheets)
        {
            if (!sheet.HasCells || !sheet.IsLoaded)
                continue;
            foreach (var table in sheet.DataTables.Values)
                (tables ??= []).Add((sheet, table));
        }
        if (tables == null)
            return;
        var counts = (Calculated, Changed, Kept, Faults, Circular);
        var (missing, faults) = (Missing, FaultList);
        (Missing, FaultList) = (null, null);
        var changed = 0;
        try
        {
            // A table may work with what another gives: they are calculated until none changes any more.
            for (var round = 0; round < tables.Count; round++)
            {
                var had = changed;
                foreach (var (sheet, table) in tables)
                    changed += Fill(sheet, table, Results(sheet, table));
                Pass();
                if (changed == had)
                    break;
            }
        }
        finally
        {
            (Missing, FaultList) = (missing, faults);
            (Calculated, Changed, Kept, Faults, Circular) = counts;
            Changed += changed;
        }
    }

    /// <summary>
    /// The results of a data table, row by row, each with the workbook calculated anew from its input cells, or its sheet
    /// where that is calculated alone; #REF! throughout where an input cell was deleted (measured).
    /// </summary>
    Value[] Results(Worksheet sheet, DataTable table)
    {
        var range = table.Range;
        var results = new Value[range.Count];
        CellRef first = default, second = default;
        var usable = range.Row > 0 && range.Column > 0 && !table.Deleted1 && !(table.TwoDimensional && table.Deleted2)
                     && CellRef.TryParse(table.Input1, out first) && (!table.TwoDimensional || CellRef.TryParse(table.Input2, out second));
        if (!usable)
            Array.Fill(results, Value.Fail(CellError.Reference));
        else
        {
            // The values to try, as the workbook holds them before the table is calculated.
            var across = new Value[range.Columns];
            for (var c = 0; c < across.Length; c++)
                across[c] = Read(sheet, range.Row - 1, range.Column + c);
            var down = new Value[range.Rows];
            for (var r = 0; r < down.Length; r++)
                down[r] = Read(sheet, range.Row + r, range.Column - 1);
            Cell? kept1 = sheet.Cells.TryGet(first.Row, first.Column, out var held1) ? held1 : null;
            Cell? kept2 = table.TwoDimensional && sheet.Cells.TryGet(second.Row, second.Column, out var held2) ? held2 : null;
            try
            {
                for (var r = 0; r < range.Rows; r++)
                {
                    for (var c = 0; c < range.Columns; c++)
                    {
                        Put(sheet, first, table.TwoDimensional || table.RowInput ? across[c] : down[r]);
                        if (table.TwoDimensional)
                            Put(sheet, second, down[r]);
                        var (row, column) = table.TwoDimensional ? (range.Row - 1, range.Column - 1)
                            : table.RowInput ? (range.Row + r, range.Column - 1) : (range.Row - 1, range.Column + c);
                        if (part != null)
                            Anew(sheet);
                        else
                        {
                            Stale = true;
                            Refresh();
                        }
                        Settle(sheet, row, column);
                        results[r * range.Columns + c] = Read(sheet, row, column);
                    }
                }
            }
            finally
            {
                if (table.TwoDimensional)
                    Restore(sheet, second, kept2);
                Restore(sheet, first, kept1);
            }
        }
        return results;
    }

    /// <summary>Gives the cells of a data table its results; how many of them changed.</summary>
    int Fill(Worksheet sheet, DataTable table, Value[] results)
    {
        var range = table.Range;
        var before = Changed;
        for (var r = 0; r < range.Rows; r++)
        {
            for (var c = 0; c < range.Columns; c++)
            {
                Store(sheet, range.Row + r, range.Column + c, Evaluator.Finish(results[r * range.Columns + c]));
                ref var cell = ref sheet.Cells.Result(range.Row + r, range.Column + c);
                cell.Flags &= ~CellFlags.Dirty;
            }
        }
        return Changed - before;
    }

    /// <summary>An input cell of a data table holds a value to try, in place of what it holds.</summary>
    static void Put(Worksheet sheet, CellRef at, in Value value)
    {
        var journal = sheet.Cells.Journal;
        sheet.Cells.Journal = null;
        ref var cell = ref sheet.Cells.Ensure(at.Row, at.Column);
        cell.Flags &= ~(CellFlags.Formula | CellFlags.Always | CellFlags.Dirty | CellFlags.Busy);
        cell.Item = null;
        Give(ref cell, value);
        sheet.Cells.Journal = journal;
    }

    /// <summary>An input cell of a data table holds again what it held; one the sheet did not have goes.</summary>
    static void Restore(Worksheet sheet, CellRef at, Cell? kept)
    {
        var journal = sheet.Cells.Journal;
        sheet.Cells.Journal = null;
        if (kept is { } cell)
            sheet.Cells.Ensure(at.Row, at.Column) = cell;
        else
            sheet.Cells.Remove(at.Row, at.Column);
        sheet.Cells.Journal = journal;
    }

    /// <summary>Calculates a cell from the outside: where calculations wait on each other too deep, the deepest is calculated first and the rest again.</summary>
    public void Settle(Worksheet sheet, int row, int column)
    {
        List<(Worksheet Sheet, int Row, int Column)>? waiting = null;
        while (true)
        {
            try
            {
                if (waiting is { Count: > 0 })
                {
                    var (s, r, c) = waiting[^1];
                    Demand(s, r, c);
                    waiting.RemoveAt(waiting.Count - 1);
                    continue;
                }
                Demand(sheet, row, column);
                return;
            }
            catch (TooDeepException deep)
            {
                (level, depth, Awaits) = (0, 0, false);
                (waiting ??= []).Add((deep.Sheet, deep.Row, deep.Column));
            }
        }
    }

    int depth;

    /// <summary>Calculates a cell that is marked; a cell that is being calculated already (a formula that leads back to itself) keeps the value it has.</summary>
    public void Demand(Worksheet sheet, int row, int column)
    {
        ref var cell = ref sheet.Cells.Result(row, column);
        if (Unsafe.IsNullRef(in cell))
            return;
        if ((cell.Flags & CellFlags.Busy) != 0)
        {
            Circular++;
            if (keeping == null)
                touched = true;
            else if (closing.Add((sheet, Grid.Key(row, column))) && cell.Kind == ValueKind.Empty)
                Store(sheet, row, column, Value.Of(0));
            return;
        }
        if ((cell.Flags & CellFlags.Dirty) == 0 || part != null && Stands(sheet, row, column))
            return;
        if (Left(looped) || Left(keeping))
        {
            touched = true;
            return;
        }
        if (awaiting != null && Waits(sheet, row, column))
            return;
        // A formula of a macro sheet is a command: it is calculated once when it is entered, and then when the macro runs, but by
        // no calculation of the workbook (measured: A3 with =A1*2 stays 10 when A1 is changed from 5 to 7, after CalculateFull too).
        if (sheet.Kind == SheetKind.Macro && cell.Kind != ValueKind.Empty)
        {
            cell.Flags &= ~CellFlags.Dirty;
            return;
        }
        if (cell.HasFormula)
        {
            if (part != null)
                Within(sheet, row, column);
            else
                Calculate(sheet, row, column);
            return;
        }
        // A cell an array formula fills: that formula is calculated, which gives the cell its value.
        cell.Flags &= ~CellFlags.Dirty;
        if (sheet.Filling(row, column) is var (first, array, _) && array != null && (first.Row != row || first.Column != column))
        {
            Demand(sheet, first.Row, first.Column);
            // The formula is left for the circles: whoever reads the cell next has to know that too.
            (row, column) = (first.Row, first.Column);
            if (Left(looped) || Left(keeping))
                Flag(sheet, row, column, dirty: true);
        }

        bool Left(HashSet<(Worksheet, long)>? circles) => circles != null && circles.Contains((sheet, Grid.Key(row, column)));
    }

    void Calculate(Worksheet sheet, int row, int column)
    {
        ref var cell = ref sheet.Cells.Result(row, column);
        var formula = cell.Formula!;
        var array = (cell.Flags & CellFlags.ArrayAnchor) != 0 ? sheet.Arrays.GetValueOrDefault(Grid.Key(row, column)) : null;
        if (depth >= Deepest || !EnoughStack())
            throw new TooDeepException(sheet, row, column);
        cell.Flags = (cell.Flags | CellFlags.Busy) & ~CellFlags.Dirty;
        depth++;
        var mine = level;
        var (done, loop, outer, awaited, gathers, plainly) = (false, false, touched, Awaits, Gathers, Plainly);
        (touched, Awaits, Plainly) = (false, false, false);
        // What fills several cells asks cubes itself.
        Gathers &= array == null;
        // The cells an array formula fills come and go by the calculation, not by the user.
        var journal = array != null ? Book.Journal : null;
        var calculating = journal is { Calculating: true };
        journal?.Calculating = true;
        try
        {
            if (FormulaText.Parts(formula) is { } parts)
            {
                var evaluator = Take();
                if (array == null)
                {
                    evaluator.Begin(sheet, row, column, FormulaKind.Plain);
                    var value = evaluator.Run(parts.Root);
                    if (Awaits)
                    {
                        (awaiting ??= []).Add((sheet, Grid.Key(row, column)));
                        loop = true;
                    }
                    else if (touched && !sweeping)
                    {
                        // The formula leads back to itself or reads one that does: it keeps its value until the
                        // loops are calculated, and reads of it are such reads too.
                        (looped ??= []).Add((sheet, Grid.Key(row, column)));
                        loop = true;
                    }
                    else if (keeping != null && (touched || closing.Contains((sheet, Grid.Key(row, column)))))
                        loop = Stays(sheet, row, column);
                    else if (Available(evaluator, sheet, row, column))
                        Store(sheet, row, column, evaluator.Unknown ? Nameless(sheet, value) : value);
                }
                else if (array.Dynamic)
                    loop = Spill(evaluator, sheet, row, column, array, parts.Root);
                else
                    loop = Fill(evaluator, sheet, row, column, array, parts.Root);
                if (outside != null && !evaluator.AsksOutside)
                    outside.Forget((sheet, Grid.Key(row, column)));
                Calculated++;
                sheet.WasCalculated = true;
            }
            else
            {
                Kept++;
                Count("a formula that cannot be read");
            }
            done = true;
        }
        // What goes on to whoever began is not caught here: thrown again at every level it would take the stack it is there to spare.
        catch (Exception fault) when (fault is not (OutOfMemoryException or OperationCanceledException or TooDeepException))
        {
            // A fault of the engine's own: the cell keeps its value, the calculation goes on.
            Faults++;
            FaultList?.Add($"{sheet.Name}!{new CellRef(row, column)}: {fault.GetType().Name}: {fault.Message}");
            done = true;
        }
        finally
        {
            journal?.Calculating = calculating;
            Plainly = plainly;
            level = mine;
            depth--;
            touched |= outer;
            Awaits |= awaited;
            Gathers = gathers;
            ref var after = ref sheet.Cells.Result(row, column);
            if (!Unsafe.IsNullRef(in after))
                after.Flags = done && !loop ? after.Flags & ~CellFlags.Busy : (after.Flags & ~CellFlags.Busy) | CellFlags.Dirty;
        }
    }

    /// <summary>The formulas that lead back to themselves and those that read them, found by the calculation under way.</summary>
    HashSet<(Worksheet Sheet, long Key)>? looped;

    /// <summary>
    /// The formulas the last calculation calculated over and over (iterative calculation on), for checks: their values
    /// depend on the calculations before as much as on the workbook.
    /// </summary>
    internal HashSet<(Worksheet Sheet, long Key)>? Iterated;

    /// <summary>Whether the formula being calculated ran into one that leads back to itself (or one that reads such).</summary>
    bool touched;

    /// <summary>Whether the loops are being calculated: their formulas are stored as they come.</summary>
    bool sweeping;

    /// <summary>
    /// The formulas that lead back to themselves, and those that read them, after the rest: with iterative calculation
    /// on they are calculated over and over as Excel does it (measured), at most <see cref="Workbook.MaxIterations"/>
    /// times until no number among them changes by <see cref="Workbook.MaxChange"/> or more, each from the values the
    /// others have just then, the sheets from the last to the first and the cells of a sheet row by row; for what they
    /// hold with it off see <see cref="Once"/>.
    /// </summary>
    void Loops()
    {
        if (looped is not { Count: > 0 } found || Frozen)
            return;
        looped = null;
        if (!Book.Iterate)
        {
            Once(found);
            return;
        }
        var order = new List<(Worksheet Sheet, int Row, int Column)>(found.Count);
        foreach (var (sheet, key) in found)
            order.Add((sheet, (int)(key >> 14), (int)(key & 0x3FFF)));
        order.Sort(static (a, b) => a.Sheet != b.Sheet ? b.Sheet.Index.CompareTo(a.Sheet.Index) : a.Row != b.Row ? a.Row.CompareTo(b.Row) : a.Column.CompareTo(b.Column));
        foreach (var (sheet, row, column) in order)
        {
            ref var cell = ref sheet.Cells.Result(row, column);
            if (!Unsafe.IsNullRef(in cell))
                cell.Flags &= ~CellFlags.Dirty;
        }
        var (most, least) = (Book.MaxIterations, Book.MaxChange);
        Iterated = found;
        sweeping = true;
        try
        {
            for (var sweep = 0; sweep < most; sweep++)
            {
                var change = 0.0;
                foreach (var (sheet, row, column) in order)
                {
                    ref var cell = ref sheet.Cells.Result(row, column);
                    if (Unsafe.IsNullRef(in cell) || !cell.HasFormula)
                        continue;
                    var before = cell.Kind switch { ValueKind.Number => cell.Number, ValueKind.Empty => 0, _ => double.NaN };
                    cell.Flags |= CellFlags.Dirty;
                    touched = false;
                    Settle(sheet, row, column);
                    ref var after = ref sheet.Cells.Result(row, column);
                    if (!Unsafe.IsNullRef(in after) && after.Kind == ValueKind.Number && !double.IsNaN(before))
                        change = Math.Max(change, Math.Abs(after.Number - before));
                }
                if (change < least)
                    break;
            }
        }
        finally
        {
            (sweeping, touched) = (false, false);
        }
    }

    /// <summary>What a formula that calls a function nobody knows leaves in a cell: what came out; FALSE on a macro sheet, where most are commands (measured with ECHO(FALSE) and RETURN(A1)).</summary>
    static Value Nameless(Worksheet sheet, in Value value) => sheet.Kind == SheetKind.Macro ? Value.Of(false) : value;

    /// <summary>
    /// Whether a cell takes what its formula came to: not where the engine cannot calculate it, and where the formula calls
    /// a function nobody knows only if the cell has no value from the file to keep.
    /// </summary>
    bool Available(Evaluator evaluator, Worksheet sheet, int row, int column)
    {
        if (!evaluator.Unavailable && !evaluator.Unknown)
            return true;
        Kept++;
        Count(evaluator.Missing ?? "?");
        return !evaluator.Unavailable && IsVacant(sheet, row, column);
    }

    static bool IsVacant(Worksheet sheet, int row, int column) => !sheet.Cells.TryGet(row, column, out var held) || held.Kind == ValueKind.Empty;

    void Count(string what)
    {
        if (Missing != null)
            Missing[what] = Missing.GetValueOrDefault(what) + 1;
    }

    /// <summary>Gives a cell its formula's result, where that is another value than the cell holds.</summary>
    void Store(Worksheet sheet, int row, int column, in Value value)
    {
        if (Book.PrecisionAsDisplayed && value.Kind == Kind.Number && !value.Number.Equals(sheet.Rounded(value.Number, sheet.FormatIndex(row, column))))
        {
            Store(sheet, row, column, Value.Of(sheet.Rounded(value.Number, sheet.FormatIndex(row, column)), value.Cube));
            return;
        }
        ref var cell = ref sheet.Cells.Result(row, column);
        if (Unsafe.IsNullRef(in cell))
            cell = ref sheet.Cells.Ensure(row, column);
        else if (Same(in cell, value))
            return;
        Give(ref cell, value);
        Changed++;
        sheet.Touch();
    }

    /// <summary>Gives a cell a value, with what stands behind one of a cube.</summary>
    static void Give(ref Cell cell, in Value value)
    {
        if (value.Item is CubeResult cube)
            cell.SetCube((ValueKind)value.Kind, value.Number, cube);
        else
            cell.SetValue(value.ToCell());
    }

    static bool Same(in Cell cell, in Value value) => (value.Rich ?? cell.Rich) != null ? SameRich(cell, value) : value.Kind switch
    {
        Kind.Number => cell.Kind == ValueKind.Number && cell.Number.Equals(value.Number) && Equals(value.Item, cell.Cube),
        Kind.Text => cell.Kind == ValueKind.Text && Equals(value.Item, cell.Held),
        Kind.Logical => cell.Kind == ValueKind.Logical && cell.Number == value.Number,
        Kind.Error => cell.Kind == ValueKind.Error && cell.Number == value.Number,
        _ => cell.Kind == ValueKind.Empty,
    };

    /// <summary>Whether a cell holds a rich value a formula gives; an error keeps what the file says about it as long as it is the same error.</summary>
    static bool SameRich(in Cell cell, in Value value) => value.Rich is { } rich ? cell.Rich is { } held && held.Shows(rich)
        : cell.Kind == ValueKind.Error && value.Kind == Kind.Error && cell.Number == value.Number;

    /// <summary>
    /// An array formula entered for a range: its result is spread over the range (one value fills it, a single row or
    /// column repeats, cells the result does not reach show #N/A). Where the formula took values by the cell's place
    /// in the range, every cell is calculated on its own. True where it leads back to itself, or reads what does, and is
    /// kept for the circles; one a circle comes back to is stored all the same (as in files with such formulas).
    /// </summary>
    bool Fill(Evaluator evaluator, Worksheet sheet, int row, int column, ArrayFormula array, Node root)
    {
        var range = array.Range;
        evaluator.Begin(sheet, row, column, FormulaKind.Array, range);
        var value = evaluator.Run(root);
        if (touched && !Book.Iterate)
        {
            if (keeping != null)
                return Stays(sheet, row, column);
            (looped ??= []).Add((sheet, Grid.Key(row, column)));
            return true;
        }
        var (known, vacant) = (!evaluator.Unknown, Available(evaluator, sheet, row, column));
        if (evaluator.Unavailable || known && !vacant)
        {
            Unmark(sheet, range);
            return false;
        }
        var placed = evaluator.Placed;
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                var (dr, dc) = (r - range.Row, c - range.Column);
                if (placed && (dr | dc) != 0)
                {
                    evaluator.Begin(sheet, row, column, FormulaKind.Array, range);
                    (evaluator.PlaceRow, evaluator.PlaceColumn) = (dr, dc);
                    value = evaluator.Run(root);
                }
                ref var cell = ref sheet.Cells.Result(r, c);
                if ((dr | dc) != 0 && !Unsafe.IsNullRef(in cell) && cell.HasFormula)
                    continue;
                var item = value.IsArray ? value.Array.Spread(dr, dc) : value;
                if ((dr | dc) != 0)
                    Join(sheet, r, c);
                if (known)
                    Store(sheet, r, c, Evaluator.Finish(item));
                else if (IsVacant(sheet, r, c))
                    Store(sheet, r, c, Nameless(sheet, Evaluator.Finish(item)));
                sheet.Cells.Result(r, c).Flags &= ~CellFlags.Dirty;
            }
        }
        return false;
    }

    /// <summary>Makes a cell one of those an array formula fills, before it is given its first result.</summary>
    static void Join(Worksheet sheet, int row, int column)
    {
        ref var cell = ref sheet.Cells.Result(row, column);
        if (Unsafe.IsNullRef(in cell) || (cell.Flags & CellFlags.ArrayPart) == 0)
            sheet.Cells.Ensure(row, column).Flags |= CellFlags.ArrayPart;
    }

    void Unmark(Worksheet sheet, RangeRef range)
    {
        var cells = sheet.Cells;
        for (var r = range.Row; r <= Math.Min(range.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            var i = row.Find(range.Column);
            for (i = i < 0 ? ~i : i; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
                row.Items[i].Flags &= ~CellFlags.Dirty;
        }
    }

    /// <summary>The most cells a dynamic array may fill here: beyond that the formula shows #SPILL!.</summary>
    const long LargestSpill = 1L << 23;

    /// <summary>
    /// A dynamic array formula: its result fills as many cells as it has values, from the formula's cell down and to
    /// the right; where a cell in the way holds something, the formula shows #SPILL! and fills nothing.
    /// </summary>
    bool Spill(Evaluator evaluator, Worksheet sheet, int row, int column, ArrayFormula array, Node root)
    {
        evaluator.Begin(sheet, row, column, FormulaKind.Dynamic);
        var value = evaluator.Run(root);
        var before = array.Range;
        if (touched && !sweeping && (!Book.Iterate || !value.IsArray && before.IsSingleCell))
        {
            // A formula that leads back to itself, or reads one that does: kept for the loops, with iterative calculation on where it has one value.
            (looped ??= []).Add((sheet, Grid.Key(row, column)));
            return true;
        }
        if (keeping != null && (touched || closing.Contains((sheet, Grid.Key(row, column)))))
        {
            Flag(sheet, row, column, dirty: false);
            return Stays(sheet, row, column);
        }
        if (!Available(evaluator, sheet, row, column))
        {
            Unmark(sheet, before);
            return false;
        }
        if (evaluator.Unknown)
            value = Nameless(sheet, value);
        var here = new RangeRef(row, column, row, column);
        var target = here;
        if (value.IsArray)
        {
            var result = value.Array;
            target = new RangeRef(row, column, row + result.Rows - 1, column + result.Columns - 1);
            if (target.LastRow >= Grid.Rows || target.LastColumn >= Grid.Columns || result.Count > LargestSpill || Blocked(sheet, target, before, row, column))
                (value, target) = (Value.Fail(CellError.Spill), here);
        }
        // The cells filled before and not now are empty again.
        if (before != target)
        {
            spillsMoved = true;
            moved.Add((sheet, before.Union(target)));
            Move(sheet, row, column, array, target);
        }
        if (!value.IsArray)
        {
            Store(sheet, row, column, value);
            return false;
        }
        var items = value.Array;
        for (var r = 0; r < items.Rows; r++)
        {
            for (var c = 0; c < items.Columns; c++)
            {
                if ((r | c) != 0)
                    Join(sheet, row + r, column + c);
                Store(sheet, row + r, column + c, Evaluator.Finish(items[r, c]));
                sheet.Cells.Result(row + r, column + c).Flags &= ~CellFlags.Dirty;
            }
        }
        return false;
    }

    /// <summary>A dynamic array fills other cells than before: those it leaves are empty again.</summary>
    static void Move(Worksheet sheet, int row, int column, ArrayFormula array, RangeRef target)
    {
        var (cells, before) = (sheet.Cells, array.Range);
        for (var r = before.Row; r <= Math.Min(before.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Edit(r) is not { } old)
                continue;
            var i = old.Find(before.Column);
            for (i = i < 0 ? ~i : i; i < old.Count && old.Cells[i].Column <= before.LastColumn; i++)
            {
                ref var cell = ref old.Cells[i];
                if (target.Contains(r, cell.Column) || (cell.Flags & CellFlags.ArrayPart) == 0)
                    continue;
                cell.Flags &= ~(CellFlags.ArrayPart | CellFlags.Dirty);
                if (cell.Kind != ValueKind.Empty)
                {
                    (cell.Kind, cell.Number, cell.Item) = (ValueKind.Empty, 0, null);
                    sheet.Touch();
                }
            }
        }
        sheet.Arrays[Grid.Key(row, column)] = array with { Range = target };
        sheet.Touch();
    }

    /// <summary>Whether a cell in the way of a dynamic array holds something of its own.</summary>
    internal static bool Blocked(Worksheet sheet, RangeRef target, RangeRef before, int row, int column)
    {
        // Several values fill no cell of a table and no merged ones.
        if (!target.IsSingleCell && (sheet.Workbook.Tables.Any(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Intersects(target)) || sheet.MergedRanges.Any(target.Intersects)))
            return true;
        var cells = sheet.Cells;
        for (var r = target.Row; r <= Math.Min(target.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Row(r) is not { } found)
                continue;
            var i = found.Find(target.Column);
            for (i = i < 0 ? ~i : i; i < found.Count && found.Cells[i].Column <= target.LastColumn; i++)
            {
                ref readonly var cell = ref found.Cells[i];
                if (r == row && cell.Column == column)
                    continue;
                if (cell.HasFormula || (cell.Flags & (CellFlags.ArrayAnchor | CellFlags.TableAnchor)) != 0)
                    return true;
                if (cell.Kind != ValueKind.Empty && !((cell.Flags & CellFlags.ArrayPart) != 0 && before.Contains(r, cell.Column)))
                    return true;
            }
        }
        return false;
    }

    // ----------------------------------------------------------------------------------------------------------
    // One formula on its own

    /// <summary>
    /// Calculates a formula as if it stood in a cell, without putting it there: the value, or an array of values for a
    /// result that would fill several cells. Null where the engine cannot calculate it (a function it does not have).
    /// </summary>
    /// <summary>
    /// The parts of a cell's plain formula before which Excel shows an at sign: where a formula of the older kind
    /// takes one value out of what may be several.
    /// </summary>
    internal HashSet<Node> Cuts(ParsedFormula formula, Worksheet sheet, int row, int column) => Cuts(formula, sheet, row, column, out _);

    /// <summary>Where a formula of the older kind takes one value of several, and whether it works on several values anywhere (see Evaluator.Cuts).</summary>
    internal HashSet<Node> Cuts(ParsedFormula formula, Worksheet sheet, int row, int column, out bool several)
    {
        var mine = level;
        var evaluator = Take();
        try
        {
            evaluator.Begin(sheet, row, column, FormulaKind.Plain);
            return evaluator.Cuts(formula.Root, out several);
        }
        finally
        {
            level = mine;
        }
    }

    /// <summary>Whether a part of a cell's plain formula may give several values as it is written: what an at sign before it cuts to one (see Evaluator.Cuts).</summary>
    internal bool MayBeSeveral(Node part, Worksheet sheet, int row, int column)
    {
        var mine = level;
        var evaluator = Take();
        try
        {
            evaluator.Begin(sheet, row, column, FormulaKind.Plain);
            return evaluator.MayBeSeveral(part);
        }
        finally
        {
            level = mine;
        }
    }

    /// <summary>The cells a formula gives where its result is a reference to one range; null for one of values.</summary>
    public Reference? Refer(ParsedFormula formula, Worksheet sheet, int row, int column)
    {
        Refresh();
        var mine = level;
        var evaluator = Take();
        try
        {
            evaluator.Begin(sheet, row, column, FormulaKind.Dynamic, null);
            evaluator.ResultCells = null;
            evaluator.Run(formula.Root);
            return !evaluator.Unavailable && evaluator.ResultCells is { IsSimple: true } cells ? cells : null;
        }
        catch (TooDeepException)
        {
            return null;
        }
        finally
        {
            level = mine;
        }
    }

    /// <param name="trace">Is given the parts of the formula as they are worked out, for the first cell of an array formula's range; null where nobody asks.</param>
    public Value? Evaluate(ParsedFormula formula, Worksheet sheet, int row, int column, FormulaKind kind, RangeRef? range, out string? missing, List<Evaluator.Worked>? trace = null)
    {
        Refresh();
        var mine = level;
        var evaluator = Take();
        evaluator.Trace = trace;
        try
        {
            while (true)
            {
                // Calculated once the fault is over: while it is being caught the stack is as deep as where it was thrown.
                (Worksheet Sheet, int Row, int Column) first;
                try
                {
                    evaluator.Begin(sheet, row, column, kind, range);
                    var value = evaluator.Run(formula.Root);
                    missing = evaluator.Missing;
                    if (evaluator.Unavailable)
                        return null;
                    evaluator.Trace = null;
                    if (kind != FormulaKind.Array || range is not { IsSingleCell: false } whole)
                        return value;
                    // The result laid over the range; where every cell takes its own values, each is calculated on its own.
                    var placed = evaluator.Placed;
                    var result = new ArrayValue(whole.Rows, whole.Columns);
                    for (var r = 0; r < whole.Rows; r++)
                    {
                        for (var c = 0; c < whole.Columns; c++)
                        {
                            if (placed && (r | c) != 0)
                            {
                                evaluator.Begin(sheet, row, column, kind, range);
                                (evaluator.PlaceRow, evaluator.PlaceColumn) = (r, c);
                                value = evaluator.Run(formula.Root);
                            }
                            result[r, c] = Evaluator.Finish(value.IsArray ? value.Array.Spread(r, c) : value);
                        }
                    }
                    return Value.Of(result);
                }
                catch (TooDeepException deep)
                {
                    first = (deep.Sheet, deep.Row, deep.Column);
                }
                (level, depth) = (mine + 1, 0);
                Settle(first.Sheet, first.Row, first.Column);
            }
        }
        finally
        {
            evaluator.Trace = null;
            level = mine;
        }
    }
}
