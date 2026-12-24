using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>
    /// Has a cell's value come from Python code (Formulas &gt; Insert Python): that of its last expression. What the code reads of the workbook it
    /// asks the function xl for, xl("A1:C20", headers=True), a table's parts by their words in the workbook's language or in English; these references
    /// follow their cells as those of formulas do. The code runs with the next calculation where the workbook has somebody to run it
    /// (<see cref="WorkbookPython.Runner"/>).
    /// </summary>
    /// <param name="asObject">Whether the cell keeps the object the code gives, for later cells, and shows its kind; otherwise the object's values, as many cells as they need.</param>
    public void SetPython(int row, int column, string code, bool asObject = false)
    {
        ArgumentException.ThrowIfNullOrEmpty(code);
        Check(row, column);
        PutDynamicFormula(row, column, Workbook.Python.Formula(code.ReplaceLineEndings("\n"), asObject, this, row, column));
        TableEditor.Written(this, row, column);
    }

    /// <inheritdoc cref="SetPython(int, int, string, bool)"/>
    public void SetPython(string cell, string code, bool asObject = false)
    {
        var place = CellRef.Parse(cell);
        SetPython(place.Row, place.Column, code, asObject);
    }

    /// <summary>The Python code a cell's value comes from; null for a cell that has none.</summary>
    public string? PythonCode(int row, int column)
    {
        Load();
        return Cells.TryGet(row, column, out var cell) && WorkbookPython.CallOf(this, row, column, cell.Formula) is { } call ? Workbook.Python.Shown(call) : null;
    }

    /// <inheritdoc cref="PythonCode(int, int)"/>
    public string? PythonCode(string cell)
    {
        var place = CellRef.Parse(cell);
        return PythonCode(place.Row, place.Column);
    }
}
