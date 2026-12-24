using System.Globalization;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Pivot;
using XlsxCheck.Make;
using XlsxCheck.Pivots;

namespace XlsxCheck.Cube;

// The words of the scripts 55 to 59:
//   asks L3 =GETPIVOTDATA("[Measures].[Total]",$A$3)    a formula in a cell, as it stands behind the cell's name
sealed partial class ModelPivotWords
{
    /// <summary>What stands behind the first words of a line, as it is.</summary>
    static string Rest(MakeLine line, int words)
    {
        var text = line.Source.Trim();
        for (var i = 0; i < words; i++)
            text = text[(text.IndexOf(' ') + 1)..].TrimStart();
        return text;
    }

    static bool More(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "asks":
                var at = CellRef.Parse(line[0]);
                sheet.SetFormula(at.Row, at.Column, Rest(line, 2));
                book.Calculate();
                return true;
            default:
                return false;
        }
    }

    static void More(Workbook book, PivotTable table, string[] step)
    {
        switch (step[0])
        {
            default:
                throw new FormatException(step[0]);
        }
    }

    [SupportedOSPlatform("windows")]
    static bool More(object book, object sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "asks":
                Com.Set(Com.Get(sheet, "Range", line[0]), "Formula", Rest(line, 2));
                return true;
            default:
                return false;
        }
    }

    [SupportedOSPlatform("windows")]
    static void More(object book, object sheet, object table, string[] step, MakeLine line)
    {
        switch (step[0])
        {
            default:
                throw new FormatException($"line {line.Number}: {step[0]}");
        }
    }
}
