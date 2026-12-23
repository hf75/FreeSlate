using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// What a function a formula calls may do with Excel's objects: read them all, and change nothing of the workbooks.
/// <para>
/// Excel answers attempts in three ways (measured, member by member; questions vbaexcel1/16): cells, names, tables and a few more raise error 1004; most others do nothing and say nothing (formats, sizes,
/// the selection, sheets, windows, printing); and some take effect by an oversight of many versions (a comment, a shape, merged cells, a sheet's color). Here the third kind does nothing either: a calculation
/// that changes the workbook could not be undone and would give something else each time. Four settings of the application do take effect, as they do in Excel.
/// </para>
/// </summary>
sealed class FormulaGuard : IVbaGuard
{
    public static readonly FormulaGuard Instance = new();

    /// <summary>Settings of the application that are kept.</summary>
    static readonly HashSet<string> settings = new(StringComparer.OrdinalIgnoreCase) { "EnableEvents", "ScreenUpdating", "DisplayAlerts", "Cursor" };

    /// <summary>What Excel refuses with an error.</summary>
    static readonly HashSet<string> refused = new(StringComparer.OrdinalIgnoreCase)
    {
        "Range._Default", "Range.Value", "Range.Value2", "Range.Formula", "Range.Formula2", "Range.FormulaR1C1", "Range.Formula2R1C1", "Range.FormulaLocal", "Range.Formula2Local",
        "Range.FormulaR1C1Local", "Range.Formula2R1C1Local", "Range.Name", "Interior.Color", "Hyperlinks.Add", "ListObjects.Add", "Names.Add", "Name.Delete", "Name.RefersTo", "Name.RefersToLocal",
        "Name.RefersToR1C1", "Name.RefersToR1C1Local", "Range.Calculate", "Application.CalculateFull", "Application.CalculateFullRebuild",
    };

    /// <summary>Methods that only tell something, whatever object has them: most collections of old are methods.</summary>
    static readonly HashSet<string> reading = new(StringComparer.OrdinalIgnoreCase)
    {
        "_Default", "_Evaluate", "_Run2", "_WSFunction", "Arcs", "AreaGroups", "Axes", "BarGroups", "Buttons", "CalculatedFields", "CalculatedItems", "CanCheckIn", "CanCheckOut", "CategoryCollection",
        "CentimetersToPoints", "Characters", "ChartGroups", "ChartObjects", "CheckAbort", "CheckBoxes", "CheckSpelling", "ColumnDifferences", "ColumnGroups", "ConvertFormula", "DataLabels", "DoughnutGroups",
        "DrawingObjects", "Drawings", "DropDowns", "EditBoxes", "Evaluate", "ExecuteExcel4Macro", "Find", "FindControl", "FindControls", "FindNext", "FindPrevious", "FullCategoryCollection", "FullSeriesCollection",
        "GetActive", "GetChartElement", "GetCustomListContents", "GetCustomListNum", "GetData", "GetEnabledMso", "GetImageMso", "GetItem", "GetItemAt", "GetLabelMso", "GetMeasure", "GetOpenFilename", "GetPhonetic",
        "GetPivotData", "GetPressedMso", "GetProperty", "GetSaveAsFilename", "GetScreentipMso", "GetSupertipMso", "GetVisibleMso", "GroupBoxes", "GroupObjects", "InchesToPoints", "InputBox", "Intersect",
        "IsResearchService", "Item", "Labels", "LegendEntries", "LineGroups", "Lines", "LinkInfo", "LinkSources", "List", "ListBoxes", "Next", "NextNode", "NoteText", "OLEObjects", "OptionButtons", "Ovals",
        "Pictures", "PieGroups", "PieSliceLocation", "PivotCache", "PivotCaches", "PivotFields", "PivotItems", "PivotTables", "PivotValueCell", "Points", "PointsToScreenPixelsX", "PointsToScreenPixelsY",
        "Previous", "PrevNode", "RadarGroups", "RangeFromPoint", "Rectangles", "RowDifferences", "Run", "Scenarios", "ScrollBars", "Selected", "SeriesCollection", "SharePointVersion", "SpecialCells", "Spinners",
        "Support", "Text", "TextBoxes", "Trendlines", "Union", "Vertices", "Volatile", "Wait", "XmlDataQuery", "XmlMapQuery", "XYGroups",
    };

    public bool Allows(VbaTypeMember member, VbaMemberKinds kinds, VbaArguments arguments)
    {
        // Lists, files and patterns of other libraries are the function's own, and what is only read may be.
        if (member.DeclaringType.Library is not { Name: "Excel" or "Office" } || (kinds & VbaMemberKinds.Get) != 0 && (member.Kinds & VbaMemberKinds.Get) != 0)
            return true;
        var type = member.DeclaringType.Name;
        if ((kinds & (VbaMemberKinds.Let | VbaMemberKinds.Set)) == 0)
        {
            // Two methods of notes read a text without arguments, and write one with them. The functions of worksheets stand on their object and on the application.
            if (type == "WorksheetFunction" || reading.Contains(member.Name) && (member.Name is not ("Text" or "NoteText") || !arguments.Has(0)))
                return true;
        }
        else if (type == "Application" && settings.Contains(member.Name))
            return true;
        if (refused.Contains(type + "." + member.Name))
            throw ExcelErrors.Failed($"A function that a formula calls cannot change the workbook ({type}.{member.Name}).");
        return false;
    }
}
