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
        // The names Excel makes itself (Print_Area) are written otherwise in files.
        var (at, name) = NamesObject.Split(sheet.Workbook, text);
        if (NameObject.Written(name) is var written && written != name && sheet.Workbook.Names.Find(written, at ?? sheet) is { } own)
            return CellsOf(own, at ?? sheet);
        // "A01" is A1, where no name is written so (measured).
        return Unpadded(text) is var plainer && plainer != text ? CellsOf(sheet, plainer) : null;
    }

    /// <summary>The cells a name stands for, seen from the active cell of the sheet in front; null where it stands for none.</summary>
    internal RangeObject? CellsOf(DefinedName name, Worksheet sheet) => Calculated(sheet, NameObject.RefersTo(name)) is { IsReference: true } value ? CellsOf(value.Reference) : null;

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
        // Several areas are one operand only in parentheses. Newer functions are named as users name them, not as files do (_xlfn.XLOOKUP).
        if (sheet.Workbook.Outside(text.Contains(',') ? $"({text})" : text, sheet) is not { } parts)
            return null;
        Settle(sheet.Workbook);
        var (before, failed) = (evaluating, failures);
        evaluating = true;
        Value? value;
        try
        {
            value = sheet.Workbook.Calculator.Refer(parts, default, sheet);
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
        // Excel takes no longer text (measured).
        if (name.ToText() is not { Length: <= 255 } text || Calculated(sheet, text) is not { } value)
            return VbaValue.Error(2015);
        if (value.IsReference)
            return CellsOf(value.Reference) is { } found ? found : VbaValue.Error(2023);
        // A function is no value here (measured: Evaluate("SUM") and Evaluate("LAMBDA(x,x+1)")).
        if (value.Kind == Kind.Lambda)
            return VbaValue.Error(2015);
        if (!value.IsArray)
            return value.IsError && value.Error == CellError.Name && IsByNumbers(text) ? VbaValue.Error(2015) : CellValues.Of(value.ToCell());
        var array = value.Array;
        // One row is an array of one dimension: Evaluate("{1,2,3}")(3) is 3 (measured).
        if (array.Rows == 1)
            return CellValues.List([.. Enumerable.Range(0, array.Columns).Select(c => CellValues.Of(array[0, c].ToCell()))]);
        var values = new CellValue[array.Rows, array.Columns];
        for (var r = 0; r < array.Rows; r++)
        {
            for (var c = 0; c < array.Columns; c++)
                values[r, c] = array[r, c].ToCell();
        }
        return CellValues.Of(values);
    }

    /// <summary>Whether a text names a cell by numbers, "R3C2": it is no formula here, not an unknown name (measured).</summary>
    static bool IsByNumbers(string text) =>
        text.Length > 1 && text[0] is 'R' or 'r' && text.IndexOfAny(['C', 'c']) is > 0 and var column && text.AsSpan(1, column - 1).IndexOfAnyExceptInRange('0', '9') < 0 && text.AsSpan(column + 1).IndexOfAnyExceptInRange('0', '9') < 0;

    /// <summary>The cells all of some ranges have in common; Nothing where there are none.</summary>
    internal VbaValue Intersect(VbaArguments a)
    {
        // Nothing among them is error 5 (measured).
        var first = a.RangeOrNull(0) ?? throw ExcelErrors.Invalid();
        IReadOnlyList<RangeRef> common = first.Areas;
        for (var i = 1; i < a.Count; i++)
        {
            if (!a.Has(i))
                continue;
            var other = a.RangeOrNull(i) ?? throw ExcelErrors.Invalid();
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

    /// <summary>
    /// Application.Run: runs a macro by its name with arguments, and gives what it gives; nothing where it belongs to a sheet or the workbook (measured). An error in it ends all macros, whatever the
    /// caller says On Error; that there is none, or that the arguments do not fit, is the caller's to handle (both measured).
    /// </summary>
    internal async ValueTask<VbaValue> RunAsync(VbaArguments a)
    {
        if (!a.Has(0))
            throw ExcelErrors.Failed();
        if (a[0].AsObject is RangeObject cells)
            return await RunCellsAsync(cells, a.From(1)) ?? throw ExcelErrors.MethodFailed("Run", "_Application");
        // A number is a registered function of a library, which there is none of here (measured: Error 2015).
        if (!a[0].IsText)
            return VbaValue.Error(2015);
        // The arguments up to the last that was given.
        var given = a.From(1);
        var count = Given(given);
        if (MacroSheetOf(a[0].ToText(), BookOf(a.Caller)) is { } start)
            return await RunSheetAsync(start.Book, start.Start, a[0].ToText(), given[..count], default);
        var (book, procedure, own) = CallOf(a[0].ToText(), BookOf(a.Caller));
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

    static int Given(VbaValue[] arguments)
    {
        var count = arguments.Length;
        while (count > 0 && arguments[count - 1].IsMissing)
            count--;
        return count;
    }

    /// <summary>Runs the macro of Excel 4 that begins in a cell, the first of several (measured); null where the cell stands on no macro sheet.</summary>
    internal async ValueTask<VbaValue?> RunCellsAsync(RangeObject cells, VbaValue[] arguments)
    {
        if (cells.Sheet.Kind != SheetKind.Macro || !RunsMacroSheets)
            return null;
        return await RunSheetAsync(cells.Sheet.Workbook, (cells.Sheet, cells.Area.First), cells.Address(), arguments[..Given(arguments)], default);
    }
}
