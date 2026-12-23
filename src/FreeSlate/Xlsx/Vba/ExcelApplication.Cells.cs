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
        if (RangeRef.TryParse(text, out var plain))
            return new RangeObject(sheet, plain);
        return Calculated(sheet, text) is { IsReference: true } value ? CellsOf(value.Reference) : null;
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

    /// <summary>What a formula gives as if it stood in the first cell of a sheet, cells as a reference to them; null for a text that is no formula or none the engine calculates.</summary>
    Value? Calculated(Worksheet sheet, string text)
    {
        if (text.StartsWith('='))
            text = text[1..];
        // Several areas are one operand only in parentheses.
        if (FormulaParser.TryParse(text.Contains(',') ? $"({text})" : text, 0, 0) is not { } parts)
            return null;
        Settle(sheet.Workbook);
        var (before, failed) = (evaluating, failures);
        evaluating = true;
        Value? value;
        try
        {
            value = sheet.Workbook.Calculator.Evaluate(parts, sheet, 0, 0, FormulaKind.Dynamic, null, out _);
        }
        finally
        {
            evaluating = before;
        }
        // A function that fails here ends all macros, whatever they say On Error (measured), as a macro does that is run by Application.Run. In a cell it does not.
        return failures > failed && running > 0 && calling == null ? throw new RunFailed(new VbaException(FunctionFailed)) : value;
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
            common = [.. common.SelectMany(x => other.Areas.Select(y => x.Intersect(y))).OfType<RangeRef>()];
        }
        return common.Count == 0 ? VbaValue.Nothing : new RangeObject(first.Sheet, common);
    }

    /// <summary>The cells of some ranges of one sheet as one range.</summary>
    internal VbaValue Union(VbaArguments a)
    {
        var first = a.Range(0);
        var areas = new List<RangeRef>(first.Areas);
        for (var i = 1; i < a.Count; i++)
        {
            if (!a.Has(i))
                continue;
            var other = a.Range(i);
            if (other.Sheet != first.Sheet)
                throw ExcelErrors.ObjectFailed("Union", "Global");
            areas.AddRange(other.Areas);
        }
        return new RangeObject(first.Sheet, areas);
    }

    /// <summary>
    /// Application.Run: runs a macro by its name with arguments, and gives what it gives; nothing where it belongs to a sheet or the workbook (measured). An error in it ends all macros, whatever the
    /// caller says On Error; that there is none, or that the arguments do not fit, is the caller's to handle (both measured).
    /// </summary>
    internal async ValueTask<VbaValue> RunAsync(VbaArguments a)
    {
        if (!a.Has(0))
            throw ExcelErrors.Failed();
        // A number is a registered function of a library, which there is none of here (measured: Error 2015).
        if (!a[0].IsText)
            return VbaValue.Error(2015);
        var (book, procedure, own) = CallOf(a[0].ToText(), BookOf(a.Caller));
        // The arguments up to the last that was given.
        var given = a.From(1);
        var count = given.Length;
        while (count > 0 && given[count - 1].IsMissing)
            count--;
        try
        {
            var result = await RunAsync(book, procedure, count == 0 ? own : given[..count], default);
            return procedure.IndexOf('.') is > 0 and var dot && book.Macros?[procedure[..dot]] is { Kind: VbaModuleKind.Document } ? VbaValue.Empty : result;
        }
        catch (VbaException e) when (running > 0 && e.Places.Count > 0)
        {
            throw new RunFailed(e);
        }
    }
}
