using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Make;

/// <summary>
/// The words of the script 23: which of Excel's error checks cells are no longer marked for (ignore and regard, with the
/// numbers of XlErrorChecks), what is typed into cells that fail them, and the edits the ignoring follows.
/// </summary>
sealed class ErrorWords : MakeWords
{
    public override string Scripts => "23-";

    static ErrorCheck Checks(MakeLine line)
    {
        var checks = ErrorCheck.None;
        foreach (var word in line.Words.Skip(1))
            checks |= (ErrorCheck)(1 << int.Parse(word, CultureInfo.InvariantCulture) - 1);
        return checks;
    }

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "ignore":
            case "regard":
                sheet.IgnoreErrors(line[0], Checks(line), line.Op == "ignore");
                return true;
            case "enter":
                book.Culture = Culture.DeDE;
                foreach (var cell in Cells(line[0]))
                    sheet.Enter(cell.Row, cell.Column, line[1]);
                return true;
            case "insert-rows":
                sheet.InsertRows(RangeRef.Parse(line[0]).Row, RangeRef.Parse(line[0]).Rows);
                return true;
            case "delete-rows":
                sheet.DeleteRows(RangeRef.Parse(line[0]).Row, RangeRef.Parse(line[0]).Rows);
                return true;
            case "insert-columns":
                sheet.InsertColumns(RangeRef.Parse(line[0]).Column, RangeRef.Parse(line[0]).Columns);
                return true;
            case "delete-columns":
                sheet.DeleteColumns(RangeRef.Parse(line[0]).Column, RangeRef.Parse(line[0]).Columns);
                return true;
            case "insert-cells":
                sheet.InsertCells(line[0], line[1] == "down" ? CellShift.Down : CellShift.Right);
                return true;
            case "delete-cells":
                sheet.DeleteCells(line[0], line[1] == "up" ? CellShift.Up : CellShift.Left);
                return true;
            case "copy-cells":
                sheet.CopyCells(line[0], line[1]);
                return true;
            case "move-cells":
                sheet.MoveCells(line[0], line[1]);
                return true;
            case "clear":
                sheet.ClearCells(line[0], CellClear.Contents);
                return true;
            case "clear-all":
                sheet.ClearCells(line[0]);
                return true;
            case "fill-down":
                sheet.FillDown(line[0]);
                return true;
            case "sort":
                sheet.Sort(RangeRef.Parse(line[0]), [new SortField(RangeRef.Parse(line[0]).Column)], SortHeader.Guess);
                return true;
            case "copy-sheet":
                book.CopySheet(sheet, after: sheet);
                return true;
            default:
                return false;
        }
    }

    static IEnumerable<CellRef> Cells(string range)
    {
        var area = RangeRef.Parse(range);
        for (var row = area.Row; row <= area.LastRow; row++)
        {
            for (var column = area.Column; column <= area.LastColumn; column++)
                yield return new CellRef(row, column);
        }
    }

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        dynamic Range() => sheet.Range[line[0]];
        switch (line.Op)
        {
            case "ignore":
            case "regard":
                sheet.Calculate();
                foreach (var word in line.Words.Skip(1))
                {
                    foreach (var cell in Cells(line[0]))
                        sheet.Cells[cell.Row + 1, cell.Column + 1].Errors.Item[int.Parse(word, CultureInfo.InvariantCulture)].Ignore = line.Op == "ignore";
                }
                return true;
            case "enter":
                Range().FormulaLocal = line[1];
                return true;
            case "insert-rows":
                Range().EntireRow.Insert();
                return true;
            case "delete-rows":
                Range().EntireRow.Delete();
                return true;
            case "insert-columns":
                Range().EntireColumn.Insert();
                return true;
            case "delete-columns":
                Range().EntireColumn.Delete();
                return true;
            case "insert-cells":
                Range().Insert(line[1] == "down" ? -4121 : -4161);
                return true;
            case "delete-cells":
                Range().Delete(line[1] == "up" ? -4162 : -4159);
                return true;
            case "copy-cells":
                Range().Copy(sheet.Range[line[1]]);
                return true;
            case "move-cells":
                Range().Cut(sheet.Range[line[1]]);
                return true;
            case "clear":
                Range().ClearContents();
                return true;
            case "clear-all":
                Range().Clear();
                return true;
            case "fill-down":
                Range().FillDown();
                return true;
            case "sort":
                Range().Sort(Key1: Range().Columns[1], Order1: 1, Header: 0);
                return true;
            case "copy-sheet":
                sheet.Copy(Type.Missing, sheet);
                sheet.Activate();
                return true;
            default:
                return false;
        }
    }
}
