using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using XlsxCheck.Make;
using XlsxCheck.Pivots;

namespace XlsxCheck.Cube;

// The words of script 57, about sets:
//   olap "define [Two colors] '{[Products].[Color].&[Red]}' 'Red and blue' folder=Mine order=kept"    a set by its MDX, its caption, folder, and whether it keeps its order
//   olap "set-row [Two colors]" "set-column [Two colors]" "set-page [Two colors]" "set-off [Two colors]" "undefine [Two colors]" "set-caption [Two colors] Colours"
//   olap "drill-to Products[Color] Red Products[Product]"    the item Red shown by another field, as Quick Explore does (script 59)
//   olap "calculate [Double] '[Measures].[Total]*2' measure"    a measure or a member that MDX calculates
sealed partial class ModelPivotWords
{
    static string? Said(string[] step, string word) => step.FirstOrDefault(s => s.StartsWith(word + "=", StringComparison.Ordinal))?[(word.Length + 1)..];

    static bool Sets(PivotTable table, string[] step)
    {
        PivotSet Of(string name) => table.Sets.FirstOrDefault(s => s.UniqueName == name) ?? throw new InvalidOperationException($"no set {name}");
        switch (step[0])
        {
            case "define":
                table.AddSet(step[1], step[2], step.Length > 3 && !step[3].Contains('=') ? step[3] : null, Said(step, "folder"), keepOrder: Said(step, "order") == "kept");
                return true;
            case "undefine":
                Of(step[1]).Remove();
                return true;
            case "set-row":
                table.AddRowField(step[1]);
                return true;
            case "set-column":
                table.AddColumnField(step[1]);
                return true;
            case "set-page":
                table.AddPageField(step[1]);
                return true;
            case "set-off":
                Of(step[1]).Orientation = PivotAxis.None;
                return true;
            case "set-caption":
                Of(step[1]).Caption = step[2];
                return true;
            case "drill-to":
                table.DrillTo(table.Field(step[1])!.Item(step[2]) ?? throw new InvalidOperationException($"no item {step[2]}"), step[3]);
                return true;
            case "calculate":
                // Excel adds neither to a table on the model: there the measures are DAX's.
                throw new InvalidOperationException("no calculated members on the model");
            default:
                return false;
        }
    }

    [SupportedOSPlatform("windows")]
    static bool Sets(object table, string[] step)
    {
        object Of(string name) => Com.Get(Com.Get(table, "CubeFields"), "Item", name)!;
        switch (step[0])
        {
            case "drill-to":
                var shown = Com.Call(Com.Call(table, "PivotFields", Field(step[1])), "PivotItems", $"{(step[1].Count(c => c == '[') > 1 ? Field(step[1]) : Unique(step[1]))}.&[{step[2]}]")!;
                Com.Call(table, "DrillTo", shown, Of(Unique(step[3])));
                return true;
            case "define":
                Com.Call(Com.Get(table, "CalculatedMembers"), "Add", step[1], step[2], Type.Missing, 1, false, (object?)Said(step, "folder") ?? Type.Missing, Said(step, "order") != "kept");
                Com.Call(Com.Get(table, "CubeFields"), "AddSet", step[1], step.Length > 3 && !step[3].Contains('=') ? step[3] : step[1].Trim('[', ']'));
                return true;
            case "undefine":
                Com.Call(Com.Call(Com.Get(table, "CalculatedMembers"), "Item", step[1])!, "Delete");
                return true;
            case "set-row":
            case "set-column":
            case "set-page":
            case "set-off":
                Com.Set(Of(step[1]), "Orientation", step[0] switch { "set-row" => 1, "set-column" => 2, "set-page" => 3, _ => 0 });
                return true;
            case "set-caption":
                Com.Set(Of(step[1]), "Caption", step[2]);
                return true;
            case "calculate":
                Com.Call(Com.Get(table, "CalculatedMembers"), "Add", step[1], step[2], Type.Missing, step.ElementAtOrDefault(3) == "measure" ? 2 : 0);
                return true;
            default:
                return false;
        }
    }
}
