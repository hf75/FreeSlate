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
        t.Get("PageSetup As PageSetup", o => new PageSetupObject(o.Sheet));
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
    }
}

sealed partial class WorkbookObject
{
    static partial void AddCells(VbaTypeBuilder<WorkbookObject> t)
    {
        t.Get("Styles As Styles", o => new StylesObject(o.Book));
        t.Get("TableStyles As TableStyles", o => new TableStylesObject(o.Book));
        t.Get("IconSets As IconSets", o => new IconSetsObject(o.Book));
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
        t.Property("CutCopyMode As XlCutCopyMode", o => o.Excel.Clipping switch { null => 0, { IsCut: true } => 2, _ => 1 }, (o, _) => o.Excel.Clip(null));
        t.Method("ConvertFormula(Formula, FromReferenceStyle As XlReferenceStyle, [ToReferenceStyle], [ToAbsolute], [RelativeTo])", (o, a) => o.Converted(a));
    }

    static readonly Choices<ReferenceStyle> Notations = new((ReferenceStyle.A1, 1), (ReferenceStyle.R1C1, -4150));

    /// <summary>A formula with its cells named the other way, or with absolute or relative references. What is no formula, and one of 255 characters and more, gives #VALUE! (measured).</summary>
    VbaValue Converted(VbaArguments a)
    {
        var text = a[0].ToText();
        var from = Notations.Get(a[1], "FromReferenceStyle", "Application");
        var to = a.Has(2) ? Notations.Get(a[2], "ToReferenceStyle", "Application") : from;
        (bool, bool)? absolute = !a.Has(3) ? null : a[3].ToInt32() switch { 1 => (true, true), 2 => (true, false), 3 => (false, true), 4 => (false, false), _ => throw ExcelErrors.MethodFailed("ConvertFormula", "Application") };
        if ((a.RangeOrNull(4) ?? Excel.ActiveCell) is not { } cells)
            throw ExcelErrors.MethodFailed("ConvertFormula", "Application");
        try
        {
            return text.Length < 255 ? cells.Sheet.ConvertFormula(text, from, to, cells.Area.First, absolute) : VbaValue.Error(2015);
        }
        catch (FormatException)
        {
            return VbaValue.Error(2015);
        }
    }
}
