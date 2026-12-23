using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What sheets, workbooks and the application hand out of what lies on cells; their descriptions call these with one line each.</summary>
static class SheetCells
{
    /// <summary>The members of a worksheet that belong to its cells: tables, notes, links, filters, the page, protection of ranges.</summary>
    public static void Describe(VbaTypeBuilder<WorksheetObject> t)
    {
    }
}

/// <summary>The same for workbooks: styles of cells and tables, sets of icons.</summary>
static class BookCells
{
    public static void Describe(VbaTypeBuilder<WorkbookObject> t)
    {
        t.Get("Styles As Styles", o => new StylesObject(o.Book));
    }
}

/// <summary>The same for the application: the formats Find looks for, what was cut or copied.</summary>
static class ApplicationCells
{
    public static void Describe(VbaTypeBuilder<ApplicationObject> t)
    {
        t.Get("FindFormat As CellFormat", o => new CellFormatObject(o.Excel, o.Excel.FindFormat, true));
        t.Get("ReplaceFormat As CellFormat", o => new CellFormatObject(o.Excel, o.Excel.ReplaceFormat, false));
        t.Kept("CutCopyMode As XlCutCopyMode", 0);
    }
}
