using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The workbooks that are open.</summary>
sealed class WorkbooksObject(ExcelApplication excel) : ExcelObject
{
    const string Reading = "Filename As String, [Origin], [StartRow], [DataType], [TextQualifier As XlTextQualifier = 1], [ConsecutiveDelimiter], [Tab], [Semicolon], [Comma], [Space], [Other], [OtherChar], [FieldInfo], [TextVisualLayout]";

    const string Opening = "Filename As String, [UpdateLinks], [ReadOnly], [Format], [Password], [WriteResPassword], [IgnoreReadOnlyRecommended], [Origin], [Delimiter], [Editable], [Notify], [Converter], [AddToMru]";

    public static readonly VbaType Described = VbaType.Of<WorkbooksObject>("Workbooks", t =>
    {
        t.Collection("Workbook", o => o.Excel.BooksShown.Count, (o, index) => o.Item(index));
        t.Method("Add([Template]) As Workbook", async (o, a) => (VbaValue)new WorkbookObject(await o.Excel.AddAsync(a)));
        t.Method("Open(" + Opening + ", [Local], [CorruptLoad]) As Workbook", async (o, a) => (VbaValue)new WorkbookObject(await o.Excel.OpenAsync(a)));
        t.Method("_Open(" + Opening + ") As Workbook", async (o, a) => (VbaValue)new WorkbookObject(await o.Excel.OpenAsync(a)));
        t.Method("OpenText(" + Reading + ", [DecimalSeparator], [ThousandsSeparator], [TrailingMinusNumbers], [Local])", async (o, a) => await o.Excel.OpenTextAsync(a));
        t.Method("_OpenText(" + Reading + ", [DecimalSeparator], [ThousandsSeparator])", async (o, a) => await o.Excel.OpenTextAsync(a));
        t.Method("__OpenText(" + Reading + ")", async (o, a) => await o.Excel.OpenTextAsync(a));
        t.Method("Close", async (o, _) => await o.Excel.CloseAllAsync());
        t.Method("CanCheckOut(Filename As String) As Boolean", (_, _) => false);
        t.Harmless("CanCheckOut");
        t.Refused("CheckOut", "needs a server that holds the workbook");
        t.Refused("OpenDatabase", "needs a driver for databases");
        t.Method("OpenXML(Filename As String, [Stylesheets], [LoadOption]) As Workbook", async (o, a) => (VbaValue)new WorkbookObject(await o.Excel.OpenXmlAsync(a)));
        t.Method("_OpenXML(Filename As String, [Stylesheets]) As Workbook", async (o, a) => (VbaValue)new WorkbookObject(await o.Excel.OpenXmlAsync(a)));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => excel;

    WorkbookObject Item(VbaValue index)
    {
        // An add-in is no member that is counted, but is found by its name.
        var books = index.IsText ? excel.Workbooks : excel.BooksShown;
        var place = ArgumentReading.Place(index, books.Count, i => excel.NameOf(books[i]));
        return new WorkbookObject(place >= 0 ? books[place] : throw ExcelErrors.OutOfRange());
    }
}
