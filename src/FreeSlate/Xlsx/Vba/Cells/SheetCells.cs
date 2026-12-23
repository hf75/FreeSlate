using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// What sheets, workbooks and the application hand out of what lies on cells.

sealed partial class WorksheetObject
{
    static partial void AddCells(VbaTypeBuilder<WorksheetObject> t)
    {
    }
}

sealed partial class SheetsObject
{
    static partial void AddCells(VbaTypeBuilder<SheetsObject> t)
    {
    }
}

sealed partial class WorkbookObject
{
    static partial void AddCells(VbaTypeBuilder<WorkbookObject> t)
    {
        t.Get("Styles As Styles", o => new StylesObject(o.Book));
    }
}

/// <summary>The members of the application that belong to cells: the formats Find looks for, what was cut or copied.</summary>
static class ApplicationCells
{
    public static void Describe(VbaTypeBuilder<ApplicationObject> t)
    {
        t.Get("FindFormat As CellFormat", o => new CellFormatObject(o.Excel, o.Excel.FindFormat, true));
        t.Get("ReplaceFormat As CellFormat", o => new CellFormatObject(o.Excel, o.Excel.ReplaceFormat, false));
        t.Kept("CutCopyMode As XlCutCopyMode", 0);
    }
}
