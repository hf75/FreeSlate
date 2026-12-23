using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Queries;

/// <summary>Ranges as names and connections write them: with their sheet and dollar signs.</summary>
static class Places
{
    /// <summary>A range of a sheet: Sheet1!$B$3:$D$6.</summary>
    public static string Of(Worksheet sheet, RangeRef range)
    {
        var first = Absolute(range.First);
        return $"{Culture.EnUS.SheetName(sheet.Name)}!{(range.IsSingleCell ? first : $"{first}:{Absolute(range.Last)}")}";
    }

    static string Absolute(CellRef cell) => $"${CellRef.ColumnName(cell.Column)}${cell.Row + 1}";

    /// <summary>The range a formula names, where it names one and nothing else; the sheet it lies on where it names none itself.</summary>
    public static (Worksheet Sheet, RangeRef Range)? Read(Workbook book, string formula, Worksheet? own)
    {
        var text = formula.StartsWith('=') ? formula[1..] : formula;
        var mark = text.LastIndexOf('!');
        if (!RangeRef.TryParse(text.AsSpan(mark + 1), out var range))
            return null;
        if (mark < 0)
            return own == null ? null : (own, range);
        var name = text[..mark];
        if (name.Length > 1 && name[0] == '\'' && name[^1] == '\'')
            name = name[1..^1].Replace("''", "'", StringComparison.Ordinal);
        return book.Sheet(name) is { } sheet ? (sheet, range) : null;
    }
}
