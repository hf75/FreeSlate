using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What follows a change: formulas are calculated, and procedures of events are called, in the order Excel does both (measured by procedures that wrote down
// when they were called). Every member of an object that changes something calls one of three methods afterwards, once for the whole of what it did, and
// gives back what this gives, for procedures of events are waited for:
//
//   Changed   cells were given values or formulas (Range.Value, Formula): Calculate of each sheet that calculated something, AfterCalculate, then Change
//   Altered   another command changed cells (clearing, inserting, filling, copying): Change first, the calculation and its events after it
//   Affected  no cell was changed by it, but formulas may be worth something else (names, sheets, sorting, merging): the calculation and its events only
public sealed partial class ExcelApplication
{
    /// <summary>Cells of a sheet were given values or formulas.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="target">What Target is for the procedures: all that was changed.</param>
    internal ValueTask Changed(Worksheet sheet, params ReadOnlySpan<RangeRef> target)
    {
        Pend(sheet.Workbook);
        return Watched() is (false, false) && !HasBoundControls ? default : ChangedAsync(sheet, target.ToArray(), calculatesFirst: true);
    }

    /// <summary>Cells of a sheet were changed by a command: cleared, moved, filled, copied to.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="target">What Target is for the procedures.</param>
    internal ValueTask Altered(Worksheet sheet, params ReadOnlySpan<RangeRef> target)
    {
        Pend(sheet.Workbook);
        return Watched() is (false, false) && !HasBoundControls ? default : ChangedAsync(sheet, target.ToArray(), calculatesFirst: false);
    }

    /// <summary>Something formulas read was changed that is no cell's content: a name, a sheet, the order of rows.</summary>
    internal ValueTask Affected(Workbook book)
    {
        Pend(book);
        return HasBoundControls ? AffectedBoundAsync(book) : Watched().Calculations ? CalculatedAsync(book) : default;
    }

    async ValueTask ChangedAsync(Worksheet sheet, RangeRef[] target, bool calculatesFirst)
    {
        // The controls of dialogs that are bound to cells have the new values before anybody hears of the change.
        if (HasBoundControls)
            await ReadBoundAsync();
        if (calculatesFirst)
            await CalculatedAsync(sheet.Workbook);
        await RaiseAsync(sheet, "Change", "SheetChange", new RangeObject(sheet, target));
        if (!calculatesFirst)
            await CalculatedAsync(sheet.Workbook);
    }

    // ---- Calculation
    //
    // Excel calculates after each statement that changes cells. Where nobody can tell, the engine puts it off until a value is read or the macro ends: a
    // macro that writes a hundred thousand cells calculates once.

    /// <summary>The formulas of a workbook are to be calculated before the next value is read.</summary>
    internal void Pend(Workbook book)
    {
        if (opened.Find(o => o.Book == book) is { } known)
            known.IsPending = true;
    }

    /// <summary>Calculates what was put off: whoever reads values of a workbook, or what cells show, calls it first.</summary>
    internal void Settle(Workbook book)
    {
        if (opened.Find(o => o.Book == book) is not { IsPending: true } known || !CalculatesItself)
            return;
        known.IsPending = false;
        book.Recalculate();
    }

    /// <summary>The same for reading some cells: values nobody calculates need no calculation.</summary>
    internal void Settle(Worksheet sheet, RangeRef range)
    {
        if (opened.Find(o => o.Book == sheet.Workbook) is not { IsPending: true })
            return;
        if (range.IsSingleCell && !sheet.HasFormula(range.Row, range.Column) && sheet.ArrayRange(range.Row, range.Column) == null)
            return;
        Settle(sheet.Workbook);
    }

    void SettleAll()
    {
        foreach (var known in opened.ToArray())
            Settle(known.Book);
    }

    /// <summary>The calculation that follows a change, and its events; nothing where the user calculates (Calculation is xlCalculationManual).</summary>
    ValueTask CalculatedAsync(Workbook book) => CalculatesItself ? CalculateAsync(book, false) : default;

    /// <summary>
    /// Calculates a workbook and raises Calculate for each sheet that had something to calculate, in the order of the tabs, then AfterCalculate, which comes also where there was nothing.
    /// </summary>
    async ValueTask CalculateAsync(Workbook book, bool all)
    {
        if (opened.Find(o => o.Book == book) is { } known)
            known.IsPending = false;
        foreach (var sheet in book.Sheets)
            sheet.WasCalculated = false;
        if (all)
            book.Calculate();
        else
            book.Recalculate();
        if (!Watched().Calculations)
            return;
        foreach (var sheet in book.Sheets.Where(s => s.WasCalculated).ToArray())
            await RaiseAsync(sheet, "Calculate", "SheetCalculate");
        await RaiseAsync(Object, "AfterCalculate");
    }

    /// <summary>Application.Calculate and CalculateFull: all workbooks that are open.</summary>
    /// <param name="all">Whether every formula is calculated, not only what changed.</param>
    internal async ValueTask CalculateAsync(bool all = false)
    {
        foreach (var known in opened.ToArray())
            await CalculateAsync(known.Book, all);
    }

    // ---- Events

    /// <summary>Whether procedures wait for changes of cells, and whether for calculations: where none does, nobody can tell when Excel calculates.</summary>
    (bool Changes, bool Calculations) Watched()
    {
        var (changes, calculations) = (false, false);
        if (!EnableEvents)
            return default;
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
        if (!Listens(name, shared))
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

    /// <summary>Raises an event of an object in the macros of all workbooks that may run them.</summary>
    internal async ValueTask RaiseAsync(VbaObject source, string name, params VbaValue[] arguments)
    {
        foreach (var known in opened.ToArray())
        {
            if (!EnableEvents || known is not { AllowsMacros: true, Machine: { } machine } || !machine.Handles(name) || !machine.Handles(source, name))
                continue;
            running++;
            try
            {
                await machine.RaiseAsync(source, name, arguments);
            }
            catch (VbaException e) when (running > 1)
            {
                throw new EventFailed(e);
            }
            finally
            {
                Ended();
            }
        }
    }

    /// <summary>
    /// An error of a procedure of an event that nobody handled there. Excel shows it and ends all macros; the one whose statement led to the event cannot catch it by On Error
    /// (measured), which knows only a <see cref="VbaException"/>. The first run gives it back as that.
    /// </summary>
    sealed class EventFailed(VbaException error) : Exception(error.Message, error);
}
