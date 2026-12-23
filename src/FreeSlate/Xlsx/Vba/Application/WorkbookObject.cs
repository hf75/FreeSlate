using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A workbook.</summary>
sealed class WorkbookObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<WorkbookObject>("Workbook", t =>
    {
        t.Get("Name As String", o => o.Excel.NameOf(o.Book));
        t.Get("_Default As String", o => o.Excel.NameOf(o.Book));
        t.Default("_Default");
        t.Get("CodeName As String", o => o.Book.CodeName ?? "");
        t.Get("ActiveSheet As Object", o => o.Excel.ObjectOf(o.Book.ActiveSheet));
        t.Get("Sheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.All));
        t.Get("Worksheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.Worksheets));
        t.Get("Charts As Sheets", o => new SheetsObject(o.Book, SheetGroup.Charts));
        t.Get("Excel4MacroSheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.Macros));
        t.Get("Excel4IntlMacroSheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.InternationalMacros));
        t.Get("DialogSheets As Sheets", o => new SheetsObject(o.Book, SheetGroup.Dialogs));
        BookCells.Describe(t);
        Meanwhile.Describe(t);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => Book;

    public override VbaObject? Parent => Excel.Object;
}
