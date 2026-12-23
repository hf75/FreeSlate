using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Objects;

/// <summary>The cells a control or a picture names: a reference or a name, worked out as a formula of its sheet would be.</summary>
static class ControlCells
{
    /// <summary>The cells a reference names, as seen from a sheet; null for one that names none.</summary>
    public static (Worksheet Sheet, RangeRef Range)? Find(Worksheet home, string? reference)
    {
        if (string.IsNullOrWhiteSpace(reference) || !home.HasCells)
            return null;
        var text = reference.Trim().TrimStart('=');
        // Most are plain references, which need no formula.
        var (prefix, address) = Painting.ChartValues.SheetOf(text);
        if (RangeRef.TryParse(address, out var range) && (prefix == null ? home : home.Workbook.Sheet(prefix)) is { HasCells: true } sheet)
            return (sheet, range);
        if (FormulaParser.TryParse(text, 0, 0) is not { } parts)
            return null;
        try
        {
            return home.Workbook.Calculator.Refer(parts, home, 0, 0) is { } cells && cells.Sheet.HasCells ? (cells.Sheet, cells.Range) : null;
        }
        catch (Exception exception) when (exception is FormulaException or InvalidOperationException or NotSupportedException or ArgumentException)
        {
            return null;
        }
    }

    /// <summary>The most entries a list takes from cells: as many as its numbers reach.</summary>
    const int Most = 30000;

    /// <summary>
    /// What the first cells of a range's rows show, whatever the column's width: the entries of a list, those beyond the
    /// last cell filled empty. A number without a format has eleven characters at most (measured: 123456789012 is
    /// 1.23457E+11 in a list, however wide its column is).
    /// </summary>
    public static List<string> Texts(Worksheet sheet, RangeRef range)
    {
        var texts = new List<string>();
        var last = sheet.UsedRange is { } used ? used.LastRow : -1;
        for (var row = range.Row; row <= range.LastRow && texts.Count < Most; row++)
            texts.Add(row <= last ? sheet.Whole(sheet[row, range.Column], row, range.Column).Text : "");
        return texts;
    }
}
