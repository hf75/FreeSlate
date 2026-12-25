using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What macros copy and cut without saying where it goes. The application keeps it for itself: nothing of it reaches the clipboard of the computer, nor comes from there. That Excel forgets it
// with the next change of cells, and how it pastes, is written from its documentation: the clipboard is the user's, so no measurement may use it.
public sealed partial class ExcelApplication
{
    Clipping? clipping;

    /// <summary>What Copy or Cut left ready to be put in elsewhere; null where there is nothing, or nothing any more.</summary>
    internal Clipping? Clipping => clipping is { Stands: true } ? clipping : clipping = null;

    /// <summary>Leaves something ready to be put in elsewhere, or, with null, nothing.</summary>
    internal void Clip(Clipping? what)
    {
        if (clipping != what)
            clipping?.Leave();
        clipping = what;
    }

    /// <summary>Objects that were pasted are selected, where their sheet is in front.</summary>
    internal async ValueTask SelectPastedAsync(Worksheet sheet, IReadOnlyList<SheetDrawing> made)
    {
        if (sheet.Ground == ActiveSheet)
            await SelectDrawingsAsync(sheet, made, true);
    }

    /// <summary>Cells were changed: cells that were copied are forgotten, objects are not.</summary>
    void Unclip()
    {
        if (clipping is { IsOfCells: true })
            clipping = null;
    }

    /// <summary>Cells were changed by putting in what was copied: it can be put in again, unless it was cut.</summary>
    /// <param name="what">What was put in.</param>
    /// <param name="sheet">Where.</param>
    /// <param name="target">The cells.</param>
    /// <param name="seemsSelected">Whether procedures are told that the cells were selected: where they are others than the macro named (measured).</param>
    internal ValueTask Pasted(Clipping what, Worksheet sheet, RangeRef[] target, bool seemsSelected = false)
    {
        var kept = ReferenceEquals(clipping, what) && !what.IsCut;
        var told = seemsSelected ? PlacedAsync([(sheet, target)], target) : Placed(sheet, target);
        if (kept)
            clipping = what;
        return told;
    }

    /// <summary>Tells procedures that cells were selected which are not: some commands that fill or copy do so (measured).</summary>
    internal ValueTask SeemsSelectedAsync(Worksheet sheet, params RangeRef[] ranges) =>
        Listens("SelectionChange", "SheetSelectionChange") ? RaiseAsync(sheet, "SelectionChange", "SheetSelectionChange", new RangeObject(sheet, ranges)) : default;
}
