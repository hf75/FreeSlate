using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What follows a change of cells: formulas are calculated, and procedures of events are called.
public sealed partial class ExcelApplication
{
    /// <summary>
    /// Cells of a sheet were given another content, by a macro or the user: every member that does so calls this afterwards, once for the whole of
    /// what it changed, and gives back what this gives. The formulas are calculated, at once where somebody could tell, else before the next value is read
    /// (<see cref="Settle(Workbook)"/>); then the procedures for Change are called, which are waited for.
    /// </summary>
    internal ValueTask Changed(Worksheet sheet, params ReadOnlySpan<RangeRef> target)
    {
        Pend(sheet.Workbook);
        if (HasBoundControls)
            return ChangedBoundAsync(sheet, target.ToArray());
        return EnableEvents && Listens(sheet, "Change", "SheetChange") ? RaiseAsync(sheet, "Change", "SheetChange", new RangeObject(sheet, target.ToArray())) : default;
    }

    async ValueTask ChangedBoundAsync(Worksheet sheet, RangeRef[] target)
    {
        await ReadBoundAsync();
        if (EnableEvents && Listens(sheet, "Change", "SheetChange"))
            await RaiseAsync(sheet, "Change", "SheetChange", new RangeObject(sheet, target));
    }

    /// <summary>Something formulas read was changed that is no cell's content: a name, a sheet, a table. They are calculated before the next value is read.</summary>
    internal void Pend(Workbook book)
    {
        if (opened.Find(o => o.Book == book) is { } known)
            known.IsPending = true;
    }

    /// <summary>Calculates what was put off: whoever reads values of a workbook, or what cells show, calls it first.</summary>
    internal void Settle(Workbook book)
    {
        if (opened.Find(o => o.Book == book) is not { IsPending: true } known)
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

    /// <summary>Whether any procedure waits for an event of a sheet, in its own module, the workbook's, or where the application is listened to.</summary>
    internal bool Listens(Worksheet sheet, string name, string shared)
    {
        foreach (var known in opened)
        {
            if (known is { AllowsMacros: true, Machine: { } machine }
                && (machine.Handles(ObjectOf(sheet), name) || machine.Handles(new WorkbookObject(sheet.Workbook), shared) || machine.Handles(Object, shared)))
                return true;
        }
        return false;
    }

    /// <summary>Raises an event of a sheet: for the sheet itself, for its workbook, whose event has the sheet before the arguments, and for the application.</summary>
    internal async ValueTask RaiseAsync(Worksheet sheet, string name, string shared, params VbaValue[] arguments)
    {
        var target = ObjectOf(sheet);
        await RaiseAsync(target, name, arguments);
        VbaValue[] more = [target, .. arguments];
        await RaiseAsync(new WorkbookObject(sheet.Workbook), shared, more);
        await RaiseAsync(Object, shared, more);
    }

    /// <summary>Raises an event of an object in the macros of all workbooks that may run them.</summary>
    internal async ValueTask RaiseAsync(VbaObject source, string name, params VbaValue[] arguments)
    {
        foreach (var known in opened.ToArray())
        {
            if (EnableEvents && known is { AllowsMacros: true, Machine: { } machine })
                await machine.RaiseAsync(source, name, arguments);
        }
    }
}
