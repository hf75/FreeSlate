using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What follows a change: formulas are calculated, and procedures of events are called, in the order Excel does both (measured by procedures that wrote down
// when they were called). Every member of an object that changes something calls one of four methods afterwards, once for the whole of what it did, and
// gives back what this gives, for procedures of events are waited for:
//
//   Changed   cells were given values or formulas (Range.Value, Formula): Calculate of each sheet that calculated something, AfterCalculate, then Change
//   Altered   cells were cleared, taken out or filled (Clear, ClearContents, ClearFormats, Delete, FillDown, AutoFill, FormulaArray): Calculate, Change, AfterCalculate
//   Placed    cells came in or were replaced (Insert, Copy and Cut with a destination, Replace, RemoveDuplicates): Change, Calculate, AfterCalculate
//   Affected  no cell was changed by it, but formulas may be worth something else (names, sheets, sorting, merging, hiding, filtering): the calculation and its events only
public sealed partial class ExcelApplication
{
    /// <summary>Cells of a sheet were given values or formulas.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="target">What Target is for the procedures: all that was changed.</param>
    internal ValueTask Changed(Worksheet sheet, params ReadOnlySpan<RangeRef> target)
    {
        Unclip();
        Pend(sheet, target);
        return Watched() is (false, false) && !HasBoundControls ? default : ChangedAsync(sheet, target.ToArray(), Order.CalculationFirst);
    }

    /// <summary>Cells of a sheet were cleared, taken out or filled by a command.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="target">What Target is for the procedures.</param>
    internal ValueTask Altered(Worksheet sheet, params ReadOnlySpan<RangeRef> target)
    {
        Unclip();
        Pend(sheet, target);
        return Watched() is (false, false) && !HasBoundControls ? default : ChangedAsync(sheet, target.ToArray(), Order.ChangeWithin);
    }

    /// <summary>Cells of a sheet were inserted, copied to, moved or replaced by a command.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="target">What Target is for the procedures.</param>
    internal ValueTask Placed(Worksheet sheet, params ReadOnlySpan<RangeRef> target)
    {
        Unclip();
        Pend(sheet, target);
        return Watched() is (false, false) && !HasBoundControls ? default : ChangedAsync(sheet, target.ToArray(), Order.ChangeFirst);
    }

    /// <summary>The same for a command that did so in several places, each an event of its own, or that seems to select cells after it.</summary>
    /// <param name="places">The sheets and what Target is for each, in the order they are told of.</param>
    /// <param name="selected">The cells of the last sheet that procedures are told were selected (<see cref="SeemsSelectedAsync"/>); null for none.</param>
    internal async ValueTask PlacedAsync((Worksheet Sheet, RangeRef[] Target)[] places, RangeRef[]? selected = null)
    {
        Unclip();
        if (places.Length == 0)
            return;
        foreach (var (sheet, target) in places)
            Pend(sheet, target);
        if (HasBoundControls)
            await ReadBoundAsync();
        if (Watched().Changes)
        {
            foreach (var (sheet, target) in places)
                await ChangeAsync(sheet, target);
        }
        if (selected != null)
            await SeemsSelectedAsync(places[^1].Sheet, selected);
        if (Watched().Calculations)
            await CalculatedAsync(places[^1].Sheet.Workbook);
    }

    /// <summary>Cells were filled on from others: Calculate, SelectionChange for all of them, though nothing is selected, Change, AfterCalculate.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="target">What Target is for the procedures of Change.</param>
    /// <param name="selected">What it is for those of SelectionChange.</param>
    internal async ValueTask FilledAsync(Worksheet sheet, RangeRef target, RangeRef selected)
    {
        Unclip();
        Pend(sheet, [target]);
        if (HasBoundControls)
            await ReadBoundAsync();
        if (CalculatesItself && Watched().Calculations)
            await CalculateAsync(ReadBy(sheet.Workbook), false, Tell);
        else
            await Tell();

        async ValueTask Tell()
        {
            await SeemsSelectedAsync(sheet, selected);
            await ChangeAsync(sheet, target);
        }
    }

    /// <summary>When Change is raised: after the calculation, between its events for the sheets and AfterCalculate, or before it.</summary>
    enum Order
    {
        CalculationFirst,
        ChangeWithin,
        ChangeFirst,
    }

    /// <summary>Something formulas read was changed that is no cell's content: a name, a sheet, the order of rows.</summary>
    internal ValueTask Affected(Workbook book)
    {
        Pend(book);
        return HasBoundControls ? AffectedBoundAsync(book) : Watched().Calculations ? CalculatedAsync(book) : default;
    }

    async ValueTask ChangedAsync(Worksheet sheet, RangeRef[] target, Order order)
    {
        // The controls of dialogs that are bound to cells have the new values before anybody hears of the change.
        if (HasBoundControls)
            await ReadBoundAsync();
        if (order == Order.CalculationFirst)
            await CalculatedAsync(sheet.Workbook);
        else if (order == Order.ChangeWithin && CalculatesItself)
        {
            await CalculateAsync(ReadBy(sheet.Workbook), false, () => ChangeAsync(sheet, target));
            return;
        }
        await ChangeAsync(sheet, target);
        if (order == Order.ChangeFirst)
            await CalculatedAsync(sheet.Workbook);
    }

    /// <summary>Raises Change alone.</summary>
    internal ValueTask ChangeAsync(Worksheet sheet, params RangeRef[] target) => RaiseAsync(sheet, "Change", "SheetChange", new RangeObject(sheet, target));

    // ---- Calculation
    //
    // Excel calculates after each statement that changes cells. Where nobody can tell, the engine puts it off until a value is read or the macro ends: a
    // macro that writes a hundred thousand cells calculates once. Procedures of events can tell, and functions of modules in formulas.

    /// <summary>The formulas of a workbook are to be calculated before the next value is read.</summary>
    internal void Pend(Workbook book)
    {
        foreach (var known in opened)
        {
            // Those that read of others may read of this one.
            if (known.Book == book || known.Book.Links.Books.Count > 0)
                known.IsPending = true;
        }
    }

    /// <summary>The same after some cells were given something, functions of modules in their formulas perhaps.</summary>
    void Pend(Worksheet sheet, ReadOnlySpan<RangeRef> target)
    {
        Pend(sheet.Workbook);
        // Where formulas go round, the one entered last tells which cell is named (ExcelApplication.CircularCell).
        if (target.Length > 0 && target[^1].Last is var last && sheet.HasFormula(last.Row, last.Column))
            entered = (sheet, last);
        if (!opened.Exists(static o => o.AllowsMacros && o.Machine != null))
            return;
        foreach (var range in target)
        {
            if (CallsFunctions)
                sheet.Workbook.Calculator.Touch(sheet, range);
            else
                sheet.Workbook.Calculator.LookFor(sheet, range);
        }
    }

    /// <summary>Whether formulas call functions of modules.</summary>
    bool CallsFunctions => opened.Exists(static o => o.Functions!.AreCalled);

    /// <summary>Calculates what was put off: whoever reads values of a workbook, or what cells show, calls it first.</summary>
    internal void Settle(Workbook book)
    {
        if (opened.Find(o => o.Book == book) is not { IsPending: true } known || !CalculatesItself || book.Calculator.IsWorking)
            return;
        known.IsPending = false;
        Follow(known);
        book.Recalculate();
        if (EnableEvents)
            Told([known]);
    }

    /// <summary>
    /// The sheets of workbooks that calculated something since they were asked for the last time, by the alphabet of their names: Calculate is raised for them in that order (measured). While events are
    /// switched off nobody asks: with the first calculation afterwards it is raised for those that calculated meanwhile, too (measured).
    /// </summary>
    static Worksheet[] Told(IEnumerable<Opened> books)
    {
        var sheets = books.SelectMany(b => b.Book.Sheets.Where(s => s.WasCalculated).OrderBy(s => s.Name, StringComparer.OrdinalIgnoreCase)).ToArray();
        foreach (var sheet in sheets)
            sheet.WasCalculated = false;
        return sheets;
    }

    /// <summary>The same for reading some cells: values nobody calculates need no calculation.</summary>
    internal void Settle(Worksheet sheet, RangeRef range)
    {
        // A function of a formula reads them while the workbook is calculated.
        if (calling != null && sheet.Workbook.Calculator.IsWorking)
        {
            sheet.Workbook.Calculator.Bring(sheet, range);
            return;
        }
        if (opened.Find(o => o.Book == sheet.Workbook) is not { IsPending: true })
            return;
        // An array may spill into the cell once it is calculated.
        if (range.IsSingleCell && !sheet.HasFormula(range.Row, range.Column) && sheet.Arrays.Count == 0)
            return;
        Settle(sheet.Workbook);
    }

    void SettleAll()
    {
        foreach (var known in opened.ToArray())
            Settle(known.Book);
    }

    /// <summary>The calculation that follows a change, of the workbook and of those that read of it, and its events; nothing where the user calculates (Calculation is xlCalculationManual).</summary>
    ValueTask CalculatedAsync(Workbook book) => CalculatesItself ? CalculateAsync(ReadBy(book), false) : default;

    /// <summary>A workbook and those that may read of it.</summary>
    Opened[] ReadBy(Workbook book) => [.. opened.Where(o => o.Book == book || o.Book.Links.Books.Count > 0)];

    /// <summary>Application.Calculate and CalculateFull: all workbooks that are open.</summary>
    /// <param name="all">Whether every formula is calculated, not only what changed.</param>
    internal ValueTask CalculateAsync(bool all = false) => CalculateAsync([.. opened], all);

    /// <summary>
    /// Calculates workbooks and raises Calculate for each sheet that had something to calculate, then AfterCalculate, once, which comes also where there was nothing.
    /// </summary>
    /// <param name="books">The workbooks.</param>
    /// <param name="all">Whether every formula is calculated, not only what waits.</param>
    /// <param name="within">What is to be told between the two.</param>
    async ValueTask CalculateAsync(Opened[] books, bool all, Func<ValueTask>? within = null)
    {
        foreach (var known in books)
        {
            known.IsPending = false;
            Follow(known);
            if (all)
                known.Book.Calculate();
            else
                known.Book.Recalculate();
        }
        if (EnableEvents)
        {
            foreach (var sheet in Told(books))
            {
                if (sheet.Workbook.Application == this)
                    await RaiseAsync(sheet, "Calculate", "SheetCalculate");
            }
        }
        if (within != null)
            await within();
        if (Watched().Calculations)
            await RaiseAsync(Object, "AfterCalculate");
    }

    // ---- Events

    /// <summary>Whether procedures wait for changes of cells, and whether for calculations, or functions of modules calculate: where none does, nobody can tell when Excel calculates.</summary>
    (bool Changes, bool Calculations) Watched()
    {
        var (changes, calculations) = (false, CallsFunctions);
        if (!EnableEvents)
            return (changes, calculations);
        foreach (var known in opened)
        {
            if (known is not { AllowsMacros: true, Machine: { } machine })
                continue;
            changes |= machine.Handles("Change") || machine.Handles("SheetChange");
            calculations |= machine.Handles("Calculate") || machine.Handles("SheetCalculate") || machine.Handles("AfterCalculate");
        }
        return (changes, calculations);
    }

    /// <summary>Whether a procedure of any macro waits for an event of one of the names, whatever its object.</summary>
    internal bool Listens(string name, string? shared = null)
    {
        if (!EnableEvents)
            return false;
        foreach (var known in opened)
        {
            if (known is { AllowsMacros: true, Machine: { } machine } && (machine.Handles(name) || shared != null && machine.Handles(shared)))
                return true;
        }
        return false;
    }

    /// <summary>Raises an event of a sheet: for the sheet itself, for its workbook, whose event has the sheet before the arguments, and for the application.</summary>
    internal async ValueTask RaiseAsync(Worksheet sheet, string name, string shared, params VbaValue[] arguments)
    {
        // Nobody hears of what happens on macro sheets but that they are made (measured).
        if (!Listens(name, shared) || sheet.Kind == SheetKind.Macro)
            return;
        var target = ObjectOf(sheet);
        await RaiseAsync(target, name, arguments);
        VbaValue[] more = [target, .. arguments];
        await RaiseAsync(new WorkbookObject(sheet.Workbook), shared, more);
        await RaiseAsync(Object, shared, more);
    }

    /// <summary>Raises an event of a workbook: for the workbook itself, and for the application, whose event has another name and the workbook before the arguments.</summary>
    internal async ValueTask RaiseAsync(Workbook book, string name, string shared, params VbaValue[] arguments)
    {
        if (!Listens(name, shared))
            return;
        var target = new WorkbookObject(book);
        await RaiseAsync(target, name, arguments);
        await RaiseAsync(Object, shared, [target, .. arguments]);
    }

    /// <summary>Raises an event the workbook and the application have alike: those of sheets, where the sheet itself has none.</summary>
    internal async ValueTask RaiseSharedAsync(Workbook book, string name, params VbaValue[] arguments)
    {
        if (!Listens(name))
            return;
        await RaiseAsync(new WorkbookObject(book), name, arguments);
        await RaiseAsync(Object, name, arguments);
    }

    /// <summary>
    /// Raises an event whose procedures may refuse what is about to happen: by setting the last argument, Cancel, to True. All procedures are asked (measured), each is told what those before it said.
    /// </summary>
    /// <returns>Whether it was refused.</returns>
    internal async ValueTask<bool> RefusedAsync(Workbook book, string name, string shared, params VbaValue[] arguments)
    {
        if (!Listens(name, shared))
            return false;
        VbaValue[] own = [.. arguments, false];
        await RaiseAsync(new WorkbookObject(book), name, own);
        VbaValue[] more = [new WorkbookObject(book), .. arguments, own[^1]];
        await RaiseAsync(Object, shared, more);
        return more[^1].ToBoolean();
    }

    /// <summary>The same for an event of a sheet.</summary>
    internal async ValueTask<bool> RefusedAsync(Worksheet sheet, string name, string shared, params VbaValue[] arguments)
    {
        if (!Listens(name, shared))
            return false;
        var target = ObjectOf(sheet);
        VbaValue[] own = [.. arguments, false];
        await RaiseAsync(target, name, own);
        VbaValue[] more = [target, .. arguments, own[^1]];
        await RaiseAsync(new WorkbookObject(sheet.Workbook), shared, more);
        await RaiseAsync(Object, shared, more);
        return more[^1].ToBoolean();
    }

    /// <summary>
    /// How deep events stand in each other at most: a procedure of Change that changes its own cell is called by that again, and Excel ends the row there without a word (measured: 44 calls).
    /// </summary>
    const int MostNested = 44;

    int nested;

    /// <summary>Raises an event of an object in the macros of all workbooks that may run them.</summary>
    internal async ValueTask RaiseAsync(VbaObject source, string name, params VbaValue[] arguments)
    {
        if (nested >= MostNested)
            return;
        foreach (var known in opened.ToArray())
        {
            if (!EnableEvents || known is not { AllowsMacros: true, Machine: { } machine } || !machine.Handles(name) || !machine.Handles(source, name))
                continue;
            if (running++ == 0 && calling == null)
                KeepSettings();
            nested++;
            try
            {
                await machine.RaiseAsync(source, name, arguments);
            }
            catch (VbaException e) when (running > 1)
            {
                throw new RunFailed(e);
            }
            finally
            {
                nested--;
                Ended();
            }
            if (IsQuitting && running == 0)
                await LeaveAsync();
        }
    }

    /// <summary>
    /// An error of a procedure of an event, or of a macro called by Application.Run, that nobody handled there. Excel shows it and ends all macros; the one whose statement led to it cannot catch it by
    /// On Error (both measured), which knows only a <see cref="VbaException"/>. The first run gives it back as that.
    /// </summary>
    sealed class RunFailed(VbaException error) : Exception(error.Message, error);
}
