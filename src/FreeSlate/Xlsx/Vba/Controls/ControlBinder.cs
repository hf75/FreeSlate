using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

/// <summary>
/// The cells the ActiveX controls of a sheet are bound to: LinkedCell names one, ListFillRange the rows of a list. What names no sheet means the controls' own one,
/// where the texts of a dialog's controls mean the sheet in front.
/// </summary>
sealed class ControlBinder(Worksheet home) : ICellBinder
{
    /// <summary>The application the workbook is open in, which calculates and tells the sheet's procedures of the change; null for a workbook alone.</summary>
    ExcelApplication? Application => home.Workbook.Application;

    /// <summary>The cells of a text, with what is still to be calculated done; error 380 where it names none.</summary>
    (Worksheet Sheet, RangeRef Range) Of(string source)
    {
        if (ControlCells.Find(home, source) is not var (sheet, range))
            throw FormErrors.Refused();
        Application?.Settle(sheet, range);
        return (sheet, range);
    }

    (Worksheet Sheet, RangeRef Range) One(string source) => Of(source) is { Range.IsSingleCell: true } cell ? cell : throw FormErrors.Refused();

    public VbaValue Read(string source)
    {
        var (sheet, at) = One(source);
        return CellValues.Of(sheet[at.Row, at.Column]);
    }

    public ValueTask WriteAsync(string source, VbaValue value)
    {
        var (sheet, at) = One(source);
        if (value.kind == VbaKind.String)
            sheet.Enter(at.Row, at.Column, value.Characters);
        else
            sheet.SetValue(at.Row, at.Column, CellValues.From(value));
        return Application?.Changed(sheet, at) ?? default;
    }

    public (VbaValue Value, string Shown)[,] Rows(string source)
    {
        var (sheet, area) = Of(source);
        // What lies beneath the last cell filled is empty: a whole column is no longer than what stands in it.
        var last = Math.Max(area.Row, Math.Min(area.LastRow, sheet.UsedRange?.LastRow ?? area.Row));
        var rows = new (VbaValue, string)[last - area.Row + 1, Math.Min(area.LastColumn - area.Column + 1, 256)];
        for (var r = 0; r < rows.GetLength(0); r++)
        {
            for (var c = 0; c < rows.GetLength(1); c++)
                rows[r, c] = (CellValues.Of(sheet[area.Row + r, area.Column + c]), sheet.Text(area.Row + r, area.Column + c));
        }
        return rows;
    }

    public string[] Heads(string source)
    {
        var (sheet, area) = Of(source);
        var heads = new string[Math.Min(area.LastColumn - area.Column + 1, 256)];
        for (var c = 0; c < heads.Length; c++)
            heads[c] = area.Row > 0 ? sheet.Text(area.Row - 1, area.Column + c) : "";
        return heads;
    }
}
