using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What the application knows of cells beside what the workbook holds: how numbers count that macros read, what is selected, which sheets macros may change.
public sealed partial class ExcelApplication
{
    readonly Dictionary<string, NumberLook> looks = [];

    /// <summary>What the number of a cell with a format is to a macro that reads Value.</summary>
    internal NumberLook LookOf(Workbook book, int style)
    {
        var code = book.Styles.CellFormat(style).NumberFormatCode;
        if (code == "General")
            return NumberLook.Number;
        if (!looks.TryGetValue(code, out var look))
            looks[code] = look = LookOf(code, book.Culture);
        return look;
    }

    /// <summary>
    /// A date where the first section shows a day, a month or a year; an amount of money where it has the dollar sign, by which macros know the user's
    /// currency, bare or in quotes (measured: not one behind a backslash, nor one that names a country).
    /// </summary>
    static NumberLook LookOf(string code, Culture culture)
    {
        if (NumberFormat.Parse(code) is { NumberSections: [{ ShowsDate: true }, ..] })
            return NumberLook.Date;
        var american = NumberFormat.AmericanOf(code, culture);
        var quoted = false;
        for (var i = 0; i < american.Length; i++)
        {
            switch (american[i])
            {
                case '"':
                    quoted = !quoted;
                    break;
                case '\\' or '_' or '*' when !quoted:
                    i++;
                    break;
                case '[' when !quoted:
                    if (american.IndexOf(']', i) is var end and > 0)
                        i = end;
                    break;
                case ';' when !quoted:
                    return NumberLook.Number;
                case '$':
                    return NumberLook.Money;
            }
        }
        return NumberLook.Number;
    }

    /// <summary>Whether macros may change the locked cells of a protected sheet: it is protected against the user alone (Protect with UserInterfaceOnly).</summary>
    internal bool MayChange(Worksheet sheet) => sheet.OpenToMacros;

    /// <summary>Whether the protection a sheet is given holds for the user alone.</summary>
    internal void OpenToMacros(Worksheet sheet, bool may) => sheet.OpenToMacros = may;

    readonly System.Runtime.CompilerServices.ConditionalWeakTable<Workbook, HashSet<int>> stylesTaken = [];

    /// <summary>Excel's own styles, by their numbers, that macros took from a workbook. Files say nothing of that: such a style is there again when a workbook is opened.</summary>
    internal HashSet<int> StylesTaken(Workbook book) => stylesTaken.GetOrCreateValue(book);

    /// <summary>Calculates the formulas of some cells: at once and no others, those that read them when the workbook is calculated next.</summary>
    internal void Calculate(RangeObject cells)
    {
        cells.Sheet.Calculate([.. cells.Areas]);
        Pend(cells.Book);
    }

    /// <summary>The formulas of some cells are calculated with the workbook's next calculation, whether anything they read changed or not.</summary>
    internal void Dirty(RangeObject cells)
    {
        cells.Sheet.Renew([.. cells.Areas]);
        Pend(cells.Book);
    }

    /// <summary>Cells were selected: the procedures that wait for it are called.</summary>
    internal ValueTask SelectedAsync(Worksheet sheet, IReadOnlyList<RangeRef> areas) =>
        EnableEvents && Listens(sheet, "SelectionChange", "SheetSelectionChange") ? RaiseAsync(sheet, "SelectionChange", "SheetSelectionChange", new RangeObject(sheet, areas)) : default;
}
