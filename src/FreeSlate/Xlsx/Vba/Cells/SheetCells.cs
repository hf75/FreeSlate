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

        t.Get("Sort As Sort", o => new SortObject(o.Excel.SortOf(o.Sheet)));
        t.Get("AutoFilter As AutoFilter", o => o.Sheet.AutoFilterRange == null ? VbaValue.Nothing : new AutoFilterObject(o.Sheet, null));
        // A filter is turned on with a range; this turns it off.
        t.Get("AutoFilterMode As Boolean", o => o.Sheet.AutoFilterRange != null);
        t.Let("AutoFilterMode As Boolean", (o, _, value) =>
        {
            if (value.ToBoolean())
                throw ExcelErrors.CannotSet("AutoFilterMode", "Worksheet");
            if (o.Sheet.AutoFilterRange == null)
                return ValueTask.CompletedTask;
            RangeObject.Unfiltered(o.Excel, o.Sheet);
            return o.Excel.Affected(o.Sheet.Workbook);
        });
        t.Get("FilterMode As Boolean", o => o.Sheet.IsFiltered);
        t.Method("ShowAllData", (o, _) =>
        {
            // The filter of a table counts where the active cell lies in the table.
            if (!Sorting.Filtering.Filtered(o.Sheet) && (o.Sheet.Workbook.Tables.At(o.Sheet, o.Sheet.ActiveCell.Row, o.Sheet.ActiveCell.Column) is not { } table || !Sorting.Filtering.Filtered(table)))
                throw ExcelErrors.MethodFailed("ShowAllData", "Worksheet");
            o.Sheet.ShowAllData();
            return o.Excel.Affected(o.Sheet.Workbook);
        });
        t.Get("ListObjects As ListObjects", o => new ListObjectsObject(o.Sheet));
        t.Get("Comments As Comments", o => new CommentsObject(o.Sheet));
        t.Get("CommentsThreaded As CommentsThreaded", o => new ThreadsObject(o.Sheet, null));
        t.Get("Hyperlinks As Hyperlinks", o => new HyperlinksObject(o.Sheet, null));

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
        t.Get("TableStyles As TableStyles", o => new TableStylesObject(o.Book));
        t.Get("IconSets As IconSets", o => new IconSetsObject(o.Book));
        t.Get("DefaultTableStyle", o => new TableStyleObject(o.Book, o.Book.Styles.DefaultTableStyle ?? "TableStyleMedium2"));
        t.Get("DefaultPivotTableStyle", o => new TableStyleObject(o.Book, o.Book.Styles.DefaultPivotStyle ?? "PivotStyleLight16"));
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
