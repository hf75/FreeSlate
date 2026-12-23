using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The workbooks that are open.</summary>
sealed class WorkbooksObject(ExcelApplication excel) : ExcelObject
{
    public static readonly VbaType Described = VbaType.Of<WorkbooksObject>("Workbooks", t =>
    {
        t.Collection("Workbook", o => o.Excel.BookCount, (o, index) => o.Item(index));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => excel;

    public override object Identity => (excel, "Workbooks");

    WorkbookObject Item(VbaValue index)
    {
        var place = ArgumentReading.Place(index, excel.BookCount, i => excel.NameOf(excel.BookAt(i)));
        return new WorkbookObject(excel.BookAt(place >= 0 ? place : throw ExcelErrors.OutOfRange()));
    }
}
