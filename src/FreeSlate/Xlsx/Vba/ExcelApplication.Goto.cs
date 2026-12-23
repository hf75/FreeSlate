using FreeSlate.Vba;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// Application.Goto: cells a macro or the user goes to, and back from.
public sealed partial class ExcelApplication
{
    readonly List<RangeObject> left = [];

    /// <summary>The cells that were selected before the last four times somebody went to others, the last first.</summary>
    internal VbaValue PreviousSelections(VbaValue index)
    {
        left.RemoveAll(l => !l.Exists);
        if (!index.IsMissing)
            return ArgumentReading.Place(index, left.Count, _ => null) is >= 0 and var place ? left[place] : throw ExcelErrors.OutOfRange();
        // Without an index they are an array (measured: UBound is their number).
        return CellValues.List(left.ConvertAll(l => (VbaValue)l));
    }

    /// <summary>
    /// Selects cells wherever they are, and brings their sheet to the front: SelectionChange comes there first, Deactivate and Activate after it (measured).
    /// </summary>
    /// <param name="place">A range; a text, by numbers ("R3C2", "Data!R1C1:R2C2") or a name, never "B7" (measured); missing for the cells that were selected before the last time.</param>
    /// <param name="scrolls">Whether the first cell goes to the upper left corner of the window.</param>
    internal async ValueTask GotoAsync(VbaValue place, bool scrolls)
    {
        var target = place.IsMissing ? left.Find(l => l.Exists) : place.AsObject as RangeObject ?? CellsByNumbers(place.ToText());
        if (target is not { Sheet.Visibility: SheetVisibility.Visible })
            throw ExcelErrors.MethodFailed("Goto", "Application");
        if (Selection is RangeObject now)
        {
            left.Insert(0, now);
            if (left.Count > 4)
                left.RemoveAt(4);
        }
        var sheet = target.Sheet;
        await SelectAsync(sheet, target.Areas, target.Area.First);
        if (sheet != ActiveSheet)
            await ActivateAsync(sheet);
        if (scrolls)
            sheet.ScrollTo(target.Area.First);
    }

    /// <summary>The cells a text means that names them by numbers, or a name.</summary>
    RangeObject? CellsByNumbers(string text)
    {
        if (ActiveWorkbook?.Sheets.FirstOrDefault(s => s == ActiveSheet && s.HasCells) is not { } sheet)
            return null;
        try
        {
            return CellsOf(sheet, sheet.ConvertFormula("=" + text.TrimStart('='), ReferenceStyle.R1C1, ReferenceStyle.A1));
        }
        catch (Exception e) when (e is FormatException or InvalidOperationException or ArgumentException)
        {
            return null;
        }
    }
}
