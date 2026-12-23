using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

/// <summary>The cells the controls of a workbook's dialogs are bound to: ControlSource names one, RowSource the rows of a list.</summary>
sealed class CellBinder(Workbook book) : ICellBinder
{
    ExcelApplication Application => ExcelApplication.Of(book);

    /// <summary>
    /// The cells of a text: "Sheet1!A1", "A1" on the sheet in front, a name; error 380 where it names none (measured, as for two cells or a sheet there is not).
    /// </summary>
    RangeObject Of(string source)
    {
        var application = Application;
        var sheet = (application.ActiveWorkbook ?? book).ActiveSheet is { HasCells: true } front ? front : book.Sheets.FirstOrDefault(s => s.HasCells);
        return sheet != null && application.CellsOf(sheet, source.StartsWith('=') ? source[1..] : source) is { Areas.Count: 1 } cells ? cells : throw FormErrors.Refused();
    }

    RangeObject One(string source) => Of(source) is { Areas: [{ IsSingleCell: true }] } cell ? cell : throw FormErrors.Refused();

    public VbaValue Read(string source)
    {
        var cell = One(source);
        var at = cell.Areas[0];
        Application.Settle(cell.Sheet, at);
        return CellValues.Of(cell.Sheet[at.Row, at.Column]);
    }

    public ValueTask WriteAsync(string source, VbaValue value)
    {
        var cell = One(source);
        var at = cell.Areas[0];
        if (value.kind == VbaKind.String)
            cell.Sheet.Enter(at.Row, at.Column, value.Characters);
        else
            cell.Sheet.SetValue(at.Row, at.Column, CellValues.From(value));
        return Application.Changed(cell.Sheet, at);
    }

    public (VbaValue Value, string Shown)[,] Rows(string source)
    {
        var cells = Of(source);
        var area = cells.Areas[0];
        Application.Settle(cells.Sheet, area);
        var rows = new (VbaValue, string)[Math.Min(area.LastRow - area.Row + 1, 1 << 20), Math.Min(area.LastColumn - area.Column + 1, 256)];
        for (var r = 0; r < rows.GetLength(0); r++)
        {
            for (var c = 0; c < rows.GetLength(1); c++)
                rows[r, c] = (CellValues.Of(cells.Sheet[area.Row + r, area.Column + c]), cells.Sheet.Text(area.Row + r, area.Column + c));
        }
        return rows;
    }

    public string[] Heads(string source)
    {
        var cells = Of(source);
        var area = cells.Areas[0];
        var heads = new string[Math.Min(area.LastColumn - area.Column + 1, 256)];
        for (var c = 0; c < heads.Length; c++)
            heads[c] = area.Row > 0 ? cells.Sheet.Text(area.Row - 1, area.Column + c) : "";
        return heads;
    }
}
