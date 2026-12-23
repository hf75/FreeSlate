using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// What sheets, workbooks and the application hand out of what lies on cells.

sealed partial class WorksheetObject
{
    static partial void AddCells(VbaTypeBuilder<WorksheetObject> t)
    {
        t.Method("Paste([Destination], [Link])", async (o, a) =>
        {
            var link = a.Flag(1, false);
            if (o.Excel.Clipping is not { } taken || link && a.Has(0))
                throw ExcelErrors.MethodFailed("Paste", "Worksheet");
            await taken.PasteAsync(o.Sheet, a.RangeOrNull(0), link);
        });
        t.Method("PasteSpecial([Format], [Link], [DisplayAsIcon], [IconFileName], [IconIndex], [IconLabel], [NoHTMLFormatting])", Special);
        t.Method("_PasteSpecial([Format], [Link], [DisplayAsIcon], [IconFileName], [IconIndex], [IconLabel])", Special);

        // The formats of other programs' clipboards are none of it: cells are put in as they are, or by their texts.
        static async ValueTask Special(WorksheetObject o, VbaArguments a)
        {
            if (o.Excel.Clipping is not { } taken)
                throw ExcelErrors.MethodFailed("PasteSpecial", "Worksheet");
            await taken.PasteAsync(o.Sheet, null, a.Flag(1, false));
        }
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

sealed partial class ApplicationObject
{
    static partial void AddCells(VbaTypeBuilder<ApplicationObject> t)
    {
        t.Get("FindFormat As CellFormat", o => new CellFormatObject(o.Excel, o.Excel.FindFormat, true));
        t.Get("ReplaceFormat As CellFormat", o => new CellFormatObject(o.Excel, o.Excel.ReplaceFormat, false));
        // Whatever it is set to ends it.
        t.Property("CutCopyMode As XlCutCopyMode", o => o.Excel.Clipping switch { null => 0, { IsCut: true } => 2, _ => 1 }, (o, _) => o.Excel.Clip(null));
    }
}
