using FreeSlate.Vba;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// Application.Goto: cells a macro or the user goes to, and back from; and Application.ConvertFormula.
public sealed partial class ExcelApplication
{
    readonly List<RangeObject> left = [];

    /// <summary>The cells that were selected before the last four times somebody went to others, the last first.</summary>
    internal VbaValue PreviousSelections(VbaValue index)
    {
        left.RemoveAll(l => !l.Exists);
        if (!index.IsMissing)
            return ArgumentReading.Place(index, left.Count, _ => null) is >= 0 and var place ? left[place] : throw ExcelErrors.Failed();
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

    /// <summary>
    /// ConvertFormula: a formula with its cells named the other way, or with rows and columns that stay or move. One that cannot be read is Error 2015; sheets are named with their workbook then ("=Sheet1!A1*2" is
    /// "=[Book.xlsm]Sheet1!RC*2"; both measured). Relative references count from the active cell where no other is given.
    /// </summary>
    internal VbaValue Converted(VbaArguments a)
    {
        var from = Style(a[1]);
        // Without the notation wanted it is that by numbers (measured).
        var to = a.Has(2) ? Style(a[2]) : ReferenceStyle.R1C1;
        // Another kind of notation than the two is A1, one of references than the four Error 2015 (measured).
        if (a.Has(3) && a[3].ToInt32() is < 1 or > 4)
            return VbaValue.Error(2015);
        (bool, bool)? absolute = !a.Has(3) ? null : a[3].ToInt32() switch { 1 => (true, true), 2 => (true, false), 3 => (false, true), 4 => (false, false), _ => null };
        var cell = a.Has(4) ? a.Range(4) : Selection as RangeObject;
        var sheet = cell?.Sheet ?? active?.Sheets.FirstOrDefault(s => s.HasCells) ?? throw Refused();
        try
        {
            return sheet.ConvertFormula(a[0].ToText(), from, to, a.Has(4) ? cell!.Area.First : sheet.ActiveCell, absolute, NameOf(sheet.Workbook));
        }
        catch (FormatException)
        {
            return VbaValue.Error(2015);
        }

        static ReferenceStyle Style(VbaValue style) => style.ToInt32() == -4150 ? ReferenceStyle.R1C1 : ReferenceStyle.A1;

        static VbaException Refused() => ExcelErrors.MethodFailed("ConvertFormula", "Application");
    }
}
