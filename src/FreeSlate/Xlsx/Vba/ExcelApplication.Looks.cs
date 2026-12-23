using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What the application knows of cells beside what the workbook holds: how numbers count that macros read, which styles are gone.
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
    /// A date where the first section shows a day, a month or a year (measured: a time alone is a number); an amount of money where it has the dollar sign, by
    /// which macros know the user's currency, bare or in quotes (measured: not one behind a backslash, nor one that names a country).
    /// </summary>
    static NumberLook LookOf(string code, Culture culture)
    {
        if (NumberFormat.Parse(code) is { NumberSections: [{ ShowsDay: true }, ..] })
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
                case '$' when !quoted:
                    return NumberLook.Money;
            }
        }
        return NumberLook.Number;
    }

    readonly System.Runtime.CompilerServices.ConditionalWeakTable<Workbook, HashSet<int>> stylesTaken = [];

    /// <summary>Excel's own styles, by their numbers, that macros took from a workbook. Files say nothing of that: such a style is there again when a workbook is opened.</summary>
    internal HashSet<int> StylesTaken(Workbook book) => stylesTaken.GetOrCreateValue(book);

    /// <summary>
    /// Calculates the formulas of some cells: at once and no others, those that read them when the workbook is calculated next. Calculate is not raised for it, AfterCalculate is (measured).
    /// </summary>
    internal ValueTask CalculateAsync(RangeObject cells)
    {
        foreach (var area in cells.Areas)
            cells.Sheet.Calculate(area);
        Pend(cells.Book);
        return Watched().Calculations ? RaiseAsync(Object, "AfterCalculate") : default;
    }

    /// <summary>The formulas of some cells are calculated with the workbook's next calculation, whether anything they read changed or not.</summary>
    internal void Dirty(RangeObject cells)
    {
        foreach (var area in cells.Areas)
            cells.Sheet.MarkForCalculation(area);
        Pend(cells.Book);
    }
}
