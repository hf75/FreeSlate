using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Make;

/// <summary>The words of the scripts 50 to 54: commands that work something out from the cells, Flash Fill, justifying texts and putting names into formulas.</summary>
sealed class CommandWords : MakeWords
{
    public override string Scripts => "50- 51- 52- 53- 54-";

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            // enter B1 "=A1": as a German user types it.
            case "enter":
                book.Culture = Culture.DeDE;
                sheet.Enter(CellRef.Parse(line[0]).Row, CellRef.Parse(line[0]).Column, line[1]);
                return true;
            // flash-fill B1:B4
            case "flash-fill":
                book.Culture = Culture.DeDE;
                if (!sheet.FlashFill(line[0]))
                    throw new InvalidOperationException("Nothing to fill was found.");
                return true;
        }
        return false;
    }

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "enter":
                sheet.Range[line[0]].FormulaLocal = line[1];
                return true;
            case "flash-fill":
                sheet.Range[line[0]].FlashFill();
                return true;
        }
        return false;
    }
}
