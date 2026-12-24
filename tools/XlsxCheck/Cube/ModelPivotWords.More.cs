using System.Globalization;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sorting;
using XlsxCheck.Make;
using XlsxCheck.Pivots;

namespace XlsxCheck.Cube;

// The words of the scripts 55 to 59:
//   asks L3 =GETPIVOTDATA("[Measures].[Total]",$A$3)    a formula in a cell, as it stands behind the cell's name
//   given orders 700    a table of 40 orders in so many days, in the model of the workbook
//   olap "period Dates[Date] 57"    a filter by its number among Excel's (XlPivotFilterType)
//   olap "group Orders[Day] months years" "autogroup Orders[Day]" "ungroup Orders[Day]"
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
            case "orders":
                Orders(book, int.Parse(line[0], CultureInfo.InvariantCulture));
                return true;
            default:
                return Charts(book, sheet, line);
        }
    }

    /// <summary>A table of 40 orders in the days from 2024-11-03 on, and the model with it.</summary>
    static void Orders(Workbook book, int days)
    {
        var data = book.AddSheet("Data", after: book.Sheets[^1]);
        (data["A1"], data["B1"], data["C1"]) = ("Day", "Item", "Amount");
        for (var i = 0; i < 40; i++)
            (data[i + 1, 0], data[i + 1, 1], data[i + 1, 2]) = (45599 + i * days / 40, i % 3 == 0 ? "Pen" : "Ink", 10 + i);
        data.Format("A2:A41", new FreeSlate.Xlsx.Styles.FormatChange { NumberFormat = "yyyy-mm-dd" });
        book.Model.AddTable(data.AddTable("A1:C41", "Orders"));
    }

    static PivotGroupBy[] Periods(string[] step) => [.. step.Skip(2).Select(p => Enum.Parse<PivotGroupBy>(p, ignoreCase: true))];

    static void More(Workbook book, PivotTable table, string[] step)
    {
        PivotField Of(string name) => table.Field(name) ?? throw new InvalidOperationException($"no field {name}");
        switch (step[0])
        {
            case "period":
                {
                    // XlPivotFilterType counts tomorrow first within each kind, the engine today.
                    var kind = int.Parse(step[2], CultureInfo.InvariantCulture);
                    Of(step[1]).FilterDates(kind switch
                    {
                        37 => DynamicFilter.Tomorrow, 38 => DynamicFilter.Today, 39 => DynamicFilter.Yesterday, 40 => DynamicFilter.NextWeek, 41 => DynamicFilter.ThisWeek, 42 => DynamicFilter.LastWeek,
                        43 => DynamicFilter.NextMonth, 44 => DynamicFilter.ThisMonth, 45 => DynamicFilter.LastMonth, 46 => DynamicFilter.NextQuarter, 47 => DynamicFilter.ThisQuarter, 48 => DynamicFilter.LastQuarter,
                        49 => DynamicFilter.NextYear, 50 => DynamicFilter.ThisYear, 51 => DynamicFilter.LastYear, 52 => DynamicFilter.YearToDate, _ => DynamicFilter.Quarter1 + (kind - 53),
                    });
                    return;
                }
            case "group":
                Of(step[1]).GroupDates(Periods(step));
                return;
            case "autogroup":
                table.AddDateFields(step[1], step.ElementAtOrDefault(2) == "columns");
                return;
            case "ungroup":
                Of(step[1]).Ungroup();
                return;
            default:
                if (!Sets(table, step))
                    throw new FormatException(step[0]);
                return;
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
                return Charts(book, sheet, line);
        }
    }

    [SupportedOSPlatform("windows")]
    static void More(object book, object sheet, object table, string[] step, MakeLine line)
    {
        object Cube(string name) => Com.Get(Com.Get(table, "CubeFields"), "Item", Unique(name))!;
        // The first cell with an item of a field that shows.
        object Cell(string name) => Com.Get(Com.Get(Com.Call(table, "PivotFields", Field(name)), "DataRange"), "Cells", 1, 1)!;
        switch (step[0])
        {
            case "group":
                {
                    var periods = Periods(step);
                    var asked = new[] { PivotGroupBy.Seconds, PivotGroupBy.Minutes, PivotGroupBy.Hours, PivotGroupBy.Days, PivotGroupBy.Months, PivotGroupBy.Quarters, PivotGroupBy.Years }.Select(p => (object)periods.Contains(p)).ToArray();
                    Com.Call(Cell(step[1]), "Group", Type.Missing, Type.Missing, Type.Missing, asked);
                    return;
                }
            case "autogroup":
                Com.Call(Cube(step[1]), "AutoGroup", step.ElementAtOrDefault(2) == "columns" ? 2 : 1, 1);
                return;
            case "ungroup":
                Com.Call(Cell(step[1]), "Ungroup");
                return;
            default:
                if (!Sets(table, step))
                    throw new FormatException($"line {line.Number}: {step[0]}");
                return;
        }
    }
}
