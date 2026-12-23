using System.Runtime.InteropServices;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Make;

/// <summary>
/// Words for the rules of Lotus 1-2-3 (script 24-lotus): <c>lotus entry=1 evaluation=1</c> the two options of the sheet,
/// <c>typed C1 "+A1+B1" "@PI" …</c> texts typed one after the other into the cells from C1 down.
/// </summary>
public sealed class LotusWords : MakeWords
{
    /// <summary>What stands in a cell for a formula that was not taken.</summary>
    const string Refused = "refused";

    // XlCalculation
    const int Automatic = -4105;

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "lotus":
                if (line.Flag("evaluation") is { } evaluation)
                    sheet.LotusEvaluation = evaluation;
                if (line.Flag("entry") is { } entry)
                    sheet.LotusEntry = entry;
                book.Recalculate();
                return true;
            case "typed":
                {
                    var cell = CellRef.Parse(line[0]);
                    // Excel takes texts through its object model as an American types them.
                    var culture = book.Culture;
                    book.Culture = Culture.EnUS;
                    for (var i = 1; i < line.Words.Count; i++)
                    {
                        try
                        {
                            sheet.Enter(cell.Row + i - 1, cell.Column, line[i]);
                            // The object model makes formulas of the older kind, which take one value of several.
                            if (sheet.Formula(cell.Row + i - 1, cell.Column) is { } formula)
                                sheet.SetFormula(cell.Row + i - 1, cell.Column, formula);
                        }
                        catch (FormatException)
                        {
                            sheet[cell.Row + i - 1, cell.Column] = Refused;
                        }
                    }
                    book.Culture = culture;
                    book.Recalculate();
                    return true;
                }
            default:
                return false;
        }
    }

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "lotus":
                // The Excel of the checks calculates by hand otherwise.
                app.Calculation = Automatic;
                app.CalculateBeforeSave = true;
                if (line.Flag("evaluation") is { } evaluation)
                    sheet.TransitionExpEval = evaluation;
                if (line.Flag("entry") is { } entry)
                    sheet.TransitionFormEntry = entry;
                return true;
            case "typed":
                {
                    dynamic cell = sheet.Range[line[0]];
                    for (var i = 1; i < line.Words.Count; i++)
                    {
                        try
                        {
                            cell.Offset[i - 1, 0].Value = line[i];
                        }
                        catch (COMException e) when (e.HResult == unchecked((int)0x800A03EC))
                        {
                            cell.Offset[i - 1, 0].Value = Refused;
                        }
                    }
                    return true;
                }
            default:
                return false;
        }
    }
}
