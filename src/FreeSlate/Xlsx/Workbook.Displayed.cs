using FreeSlate.Xlsx;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>
    /// Whether the workbook calculates with the numbers as its cells show them, not as they were typed or came out
    /// (Excel's "Set precision as displayed"). A number is rounded to the decimals, the digits before an exponent or the
    /// fraction its cell's number format shows, one in a cell of General, a date or a text to its fifteen digits; a
    /// conditional format's number format does not count. Switching it on rounds what the cells hold, for good:
    /// switching it off gives the constants nothing back, only the formulas are calculated exactly again.
    /// </summary>
    public bool PrecisionAsDisplayed
    {
        get => displayed;
        set
        {
            if (displayed == value)
                return;
            SetCalculationSetting("fullPrecision", value ? "0" : null);
            displayed = value;
            RoundAll(results: true);
        }
    }

    bool displayed;

    /// <summary>Rounds every number to what its cell shows, where the workbook calculates with that: it was switched on, or a style many cells have changed.</summary>
    internal void RoundAll(bool results = false)
    {
        if (!displayed)
            return;
        foreach (var sheet in sheets.Where(s => s.HasCells))
            sheet.Round(new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1), results);
        Edited();
    }
}
