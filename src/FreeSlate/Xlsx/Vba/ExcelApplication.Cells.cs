using FreeSlate.Vba;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What the application does with cells and formulas on behalf of macros.
public sealed partial class ExcelApplication
{
    /// <summary>
    /// The cells a text means for a macro, always in A1 notation and in English: "B2", "A1:C3,E5", "A1:C5 B2:D9", "Data!B2", a name, a table's column
    /// ("Sales[Amount]"). Null where it means none.
    /// </summary>
    /// <param name="sheet">The sheet cells are on that the text names without one.</param>
    /// <param name="text">The text.</param>
    internal RangeObject? CellsOf(Worksheet sheet, string text)
    {
        text = text.Trim();
        // Excel takes no longer text (measured).
        if (text.Length > 255)
            return null;
        if (RangeRef.TryParse(text, out var plain))
            return new RangeObject(sheet, plain);
        if (Calculated(sheet, text) is { IsReference: true } value)
            return CellsOf(value.Reference);
        // "A01" is A1, where no name is written so (measured).
        return Unpadded(text) is var plainer && plainer != text ? CellsOf(sheet, plainer) : null;
    }

    /// <summary>A text without the zeros that stand before the numbers of rows.</summary>
    static string Unpadded(string text)
    {
        var plain = new System.Text.StringBuilder(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] != '0' || i + 1 == text.Length || !char.IsAsciiDigit(text[i + 1]) || plain.Length == 0 || !(char.IsAsciiLetter(plain[^1]) || plain[^1] == '$'))
                plain.Append(text[i]);
        }
        return plain.ToString();
    }

    /// <summary>A reference of the calculation as cells of a sheet; null for one of several sheets.</summary>
    internal static RangeObject? CellsOf(Reference reference)
    {
        var areas = new List<RangeRef>();
        for (var area = reference; area != null; area = area.Next)
        {
            if (area.LastSheet != null || area.Sheet != reference.Sheet)
                return null;
            areas.Add(area.Range);
        }
        return new RangeObject(reference.Sheet, areas);
    }

    /// <summary>
    /// What a formula gives as if it stood in the first cell of a sheet, from where names are meant that move with the cell (measured, whatever cell is active),
    /// cells as a reference to them; null for a text that is no formula or none the engine calculates.
    /// </summary>
    Value? Calculated(Worksheet sheet, string text)
    {
        if (text.StartsWith('='))
            text = text[1..];
        if (FormulaParser.TryParse(text, 0, 0) is not { } parts)
            return null;
        Settle(sheet.Workbook);
        return sheet.Workbook.Calculator.Refer(parts, default, sheet);
    }

    /// <summary>
    /// What Evaluate and names in brackets give: the cells a text names, else what it is worth as a formula, several values as an array that counts from 1. A
    /// text that is no formula is Error 2015 (#VALUE!), as in Excel.
    /// </summary>
    internal VbaValue Evaluate(Worksheet? sheet, VbaValue name)
    {
        if (name.AsObject is RangeObject cells)
            return cells;
        sheet ??= ActiveWorkbook?.Sheets.FirstOrDefault(s => s.HasCells) ?? throw ExcelErrors.ObjectFailed("Evaluate", "Application");
        if (Calculated(sheet, name.ToText()) is not { } value)
            return VbaValue.Error(2015);
        if (value.IsReference)
            return CellsOf(value.Reference) is { } found ? found : VbaValue.Error(2023);
        if (!value.IsArray)
            return CellValues.Of(value.ToCell());
        var array = value.Array;
        var values = new CellValue[array.Rows, array.Columns];
        for (var r = 0; r < array.Rows; r++)
        {
            for (var c = 0; c < array.Columns; c++)
                values[r, c] = array[r, c].ToCell();
        }
        return CellValues.Of(values);
    }

    /// <summary>The cells all of some ranges have in common; Nothing where there are none.</summary>
    internal VbaValue Intersect(VbaArguments a)
    {
        var first = a.Range(0);
        IReadOnlyList<RangeRef> common = first.Areas;
        for (var i = 1; i < a.Count; i++)
        {
            if (!a.Has(i))
                continue;
            var other = a.Range(i);
            if (other.Sheet != first.Sheet)
                throw ExcelErrors.ObjectFailed("Intersect", "Global");
            common = AreaLists.Common(common, other.Areas);
        }
        return common.Count == 0 ? VbaValue.Nothing : new RangeObject(first.Sheet, common, first.Kind);
    }

    /// <summary>The cells of some ranges of one sheet as one range.</summary>
    internal VbaValue Union(VbaArguments a)
    {
        var first = a.RangeOrNull(0) ?? throw ExcelErrors.Invalid();
        var areas = new List<RangeRef>();
        for (var i = 0; i < a.Count; i++)
        {
            if (!a.Has(i))
                continue;
            var other = a.RangeOrNull(i) ?? throw ExcelErrors.Invalid();
            if (other.Sheet != first.Sheet)
                throw ExcelErrors.ObjectFailed("Union", "Global");
            foreach (var area in other.Areas)
                AreaLists.Add(areas, area);
        }
        return new RangeObject(first.Sheet, areas);
    }

    /// <summary>Calculates the workbooks that are open, what changed in them.</summary>
    internal void Calculate()
    {
        foreach (var known in opened.ToArray())
        {
            known.IsPending = true;
            Settle(known.Book);
        }
    }

    /// <summary>Calculates a sheet. The engine calculates a workbook as a whole: what the sheet reads elsewhere is calculated with it.</summary>
    internal void Calculate(Worksheet sheet)
    {
        Pend(sheet.Workbook);
        Settle(sheet.Workbook);
    }

    /// <summary>Application.Run: runs a macro by its name with arguments, and gives what it gives.</summary>
    internal ValueTask<VbaValue> RunAsync(VbaArguments a)
    {
        var (book, procedure) = MacroOf(a.Text(0) ?? throw ExcelErrors.Failed(), BookOf(a.Caller));
        // The arguments up to the last that was given.
        var given = a.From(1);
        var count = given.Length;
        while (count > 0 && given[count - 1].IsMissing)
            count--;
        return RunAsync(book, procedure, given[..count], default);
    }
}
