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

        foreach (var name in new[] { "Sort", "_Sort" })
            t.Get(name + " As Sort", o => new SortObject(o.Excel.SortOf(o.Sheet)));
        foreach (var name in new[] { "AutoFilter", "_AutoFilter" })
            t.Get(name + " As AutoFilter", o => o.Sheet.AutoFilterRange == null ? VbaValue.Nothing : new AutoFilterObject(o.Sheet, null));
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
        t.Get("PageSetup As PageSetup", o => new PageSetupObject(o.Sheet));
        // Whether the window draws dashed lines where pages end: remembered, as Excel does while the workbook is open, and not drawn.
        t.Kept("DisplayPageBreaks As Boolean", false);
        t.Property("DisplayAutomaticPageBreaks As Boolean", o => o.Kept("DisplayPageBreaks", false), (o, value) => o.Excel.KeptOf(o.KeptBy)["DisplayPageBreaks"] = value.ToBoolean());
        t.Harmless("DisplayPageBreaks, DisplayAutomaticPageBreaks");
        t.Get("HPageBreaks As HPageBreaks", o => new PageBreaksObject(o.Sheet, true));
        t.Get("VPageBreaks As VPageBreaks", o => new PageBreaksObject(o.Sheet, false));
        t.Method("ResetAllPageBreaks", o => o.Sheet.ClearPageBreaks());
        t.Method("Scenarios([Index]) As Object", (o, a) => a.Has(0) ? new ScenariosObject(o.Sheet).Call("Item", a[0]) : new ScenariosObject(o.Sheet));
        t.Get("NamedSheetViews As NamedSheetViewCollection", o => new NamedViewsObject(o.Sheet));
        // What the last Consolidate put together: its function, whether labels counted and links were made, and its sources (measured; without one a sum and no sources).
        t.Get("ConsolidationFunction As XlConsolidationFunction", o => RangeObject.Functions.Of(o.Sheet.Consolidation?.Function ?? Pivot.PivotFunction.Sum));
        t.Get("ConsolidationOptions", o => o.Sheet.Consolidation is var last && last == null ? CellValues.List([false, false, false]) : CellValues.List([last.TopLabels, last.LeftLabels, last.Links]));
        t.Get("ConsolidationSources", o => o.Sheet.Consolidation is { Sources.Count: > 0 } last ? CellValues.List([.. last.Sources.Select(s => (VbaValue)(o.Excel.CellsOf(o.Sheet, s) is { } cells
            ? Culture.EnUS.SheetName(cells.Sheet.Name) + "!" + cells.Address() : s))]) : VbaValue.Empty);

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
        // There are such, but nothing in them, whatever breaks the sheets have (measured).
        t.Get("HPageBreaks As HPageBreaks", o => new NoPageBreaksObject(o, true));
        t.Get("VPageBreaks As VPageBreaks", o => new NoPageBreaksObject(o, false));
    }
}

sealed partial class WorkbookObject
{
    static partial void AddCells(VbaTypeBuilder<WorkbookObject> t)
    {
        t.Get("Styles As Styles", o => new StylesObject(o.Book));
        t.Get("TableStyles As TableStyles", o => new TableStylesObject(o.Book));
        t.Get("IconSets As IconSets", o => new IconSetsObject(o.Book));
        t.Method("DeleteNumberFormat(NumberFormat As String)", (o, a) => { o.Book.DeleteNumberFormat(a[0].ToText()); });
        t.Property("DefaultTableStyle", o => TableStyleObject.Usual(o.Book, o.Book.DefaultTableStyle), (o, value) => o.Book.DefaultTableStyle = TableStyleObject.Chosen(o.Book, value));
        t.Property("DefaultPivotTableStyle", o => TableStyleObject.Usual(o.Book, o.Book.DefaultPivotStyle), (o, value) => o.Book.DefaultPivotStyle = TableStyleObject.Chosen(o.Book, value));
    }
}

sealed partial class ApplicationObject
{
    static partial void AddCells(VbaTypeBuilder<ApplicationObject> t)
    {
        t.Get("FindFormat As CellFormat", o => new CellFormatObject(o.Excel, o.Excel.FindFormat, true));
        t.Get("ReplaceFormat As CellFormat", o => new CellFormatObject(o.Excel, o.Excel.ReplaceFormat, false));
        // Whatever it is set to ends it.
        t.Property("CutCopyMode As XlCutCopyMode", o => o.Excel.Clipping switch { not { IsOfCells: true } => 0, { IsCut: true } => 2, _ => 1 }, (o, _) =>
        {
            if (o.Excel.Clipping is { IsOfCells: true })
                o.Excel.Clip(null);
        });
    }
}
