using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The object whose members macros call without naming one: what the application has of the sheet in front and of the workbook in front.</summary>
sealed class GlobalObject(ExcelApplication excel) : ExcelObject
{
    public static readonly VbaType Described = VbaType.Of<GlobalObject>("Global", t =>
    {
        Describe(t);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => excel;

    public override object Identity => (excel, "Global");

    /// <summary>The members the global object and the application have alike.</summary>
    public static void Describe<T>(VbaTypeBuilder<T> t) where T : ExcelObject
    {
        t.Get("ActiveCell As Range", o => o.Excel.ActiveCell);
        t.Get("ActiveSheet As Object", o => o.Excel.ActiveSheet is { } sheet ? o.Excel.ObjectOf(sheet) : VbaValue.Nothing);
        t.Get("ActiveWorkbook As Workbook", o => o.Excel.ActiveWorkbook is { } book ? new WorkbookObject(book) : VbaValue.Nothing);
        t.Get("ThisWorkbook As Workbook", (o, a) => o.Excel.BookOf(a.Caller) is { } book ? new WorkbookObject(book) : throw ExcelErrors.ObjectFailed("ThisWorkbook", "Application"));
        t.Get("Selection As Object", o => o.Excel.Selection);
        t.Get("ActiveChart As Chart", o => o.Excel.ChartInFront(o.Excel.ActiveWorkbook));
        t.Get("ActiveWindow As Window", o => o.Excel.ActiveWorkbook is { } book ? new WindowObject(book) : VbaValue.Nothing);
        t.Get("Windows As Windows", o => new WindowsObject(o.Excel));
        t.Get("Names As Names", o => new NamesObject(Front(o, "Names")));
        t.Get("Workbooks As Workbooks", o => new WorkbooksObject(o.Excel));
        t.Get("Sheets As Sheets", o => new SheetsObject(Front(o, "Sheets"), SheetGroup.All));
        t.Get("Worksheets As Sheets", o => new SheetsObject(Front(o, "Worksheets"), SheetGroup.Worksheets));
        t.Get("Charts As Sheets", o => new SheetsObject(Front(o, "Charts"), SheetGroup.Charts));
        t.Get("Excel4MacroSheets As Sheets", o => new SheetsObject(Front(o, "Excel4MacroSheets"), SheetGroup.Macros));
        t.Get("Excel4IntlMacroSheets As Sheets", o => new SheetsObject(Front(o, "Excel4IntlMacroSheets"), SheetGroup.InternationalMacros));
        t.Get("DialogSheets As Sheets", o => new SheetsObject(Front(o, "DialogSheets"), SheetGroup.Dialogs));
        t.Get("Cells As Range", o => WorksheetObject.All(Cells(o, "Cells")));
        t.Get("Rows As Range", o => WorksheetObject.All(Cells(o, "Rows"), RangeKind.Rows));
        t.Get("Columns As Range", o => WorksheetObject.All(Cells(o, "Columns"), RangeKind.Columns));
        t.Get("Range(Cell1, [Cell2]) As Range", (o, a) => WorksheetObject.Range(Cells(o, "Range"), a, "Global"));
        t.Method("Calculate", async (o, _) => await o.Excel.CalculateAsync());
        t.Method($"Intersect(Arg1 As Range, Arg2 As Range, {Descriptions.Numbered("Arg", 3, 30)}) As Range", (o, a) => o.Excel.Intersect(a));
        t.Method($"Union(Arg1 As Range, Arg2 As Range, {Descriptions.Numbered("Arg", 3, 30)}) As Range", (o, a) => o.Excel.Union(a));
        t.Method("Evaluate(Name)", (o, a) => o.Excel.Evaluate(o.Excel.ActiveSheet, a[0]));
        t.Method("_Evaluate(Name)", (o, a) => o.Excel.Evaluate(o.Excel.ActiveSheet, a[0]));
        t.Evaluate((o, name) => o.Excel.Evaluate(o.Excel.ActiveSheet, name));
        t.Method($"Run([Macro], {Descriptions.Numbered("Arg", 1, 30)})", async (o, a) => await o.Excel.RunAsync(a));
    }

    static Workbook Front(ExcelObject o, string member) => o.Excel.ActiveWorkbook ?? throw ExcelErrors.ObjectFailed(member, o is GlobalObject ? "Global" : "Application");

    /// <summary>The sheet in front, which has to have cells.</summary>
    static Worksheet Cells(ExcelObject o, string member) => o.Excel.ActiveSheet is { HasCells: true } sheet ? sheet : throw ExcelErrors.ObjectFailed(member, o is GlobalObject ? "Global" : "Application");
}
