using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// TEMPORARY: members of sheets, workbooks and the application that x2-vbaexcel1 brings, as far as the questions of this package need them. Goes at the merge.
static class Meanwhile
{
    public static void Describe(VbaTypeBuilder<SheetsObject> t) => t.Method("Add([Before], [After], [Count], [Type]) As Object", (o, a) =>
    {
        var (before, after) = (a.Object<WorksheetObject>(0)?.Sheet, a.Object<WorksheetObject>(1)?.Sheet);
        var sheet = o.Book.AddSheet(before ?? (after == null ? o.Book.ActiveSheet : null), after);
        sheet.Activate();
        o.Excel.SelectedObject = null;
        o.Excel.Pend(o.Book);
        return o.Excel.ObjectOf(sheet);
    });

    public static void Describe(VbaTypeBuilder<WorksheetObject> t)
    {
        t.Method("Activate", o =>
        {
            o.Sheet.Activate();
            o.Excel.SelectedObject = null;
        });
        t.Method("Select([Replace])", (o, a) => o.Sheet.Activate());
        t.Method("Delete", o =>
        {
            o.Book.DeleteSheet(o.Sheet);
            o.Excel.Pend(o.Book);
            return true;
        });
        t.Property("Visible As XlSheetVisibility", o => o.Sheet.Visibility == SheetVisibility.Visible ? -1 : 0, (o, value) => o.Sheet.Visibility = value.ToInt32() == -1 ? SheetVisibility.Visible : SheetVisibility.Hidden);
        t.Method("Protect([Password], [DrawingObjects], [Contents], [Scenarios], [UserInterfaceOnly], [AllowFormattingCells], [AllowFormattingColumns], [AllowFormattingRows], [AllowInsertingColumns], [AllowInsertingRows], [AllowInsertingHyperlinks], [AllowDeletingColumns], [AllowDeletingRows], [AllowSorting], [AllowFiltering], [AllowUsingPivotTables])", (o, a) =>
        {
            var allow = SheetAllowances.Usual;
            SheetAllowances[] kinds = [SheetAllowances.FormatCells, SheetAllowances.FormatColumns, SheetAllowances.FormatRows, SheetAllowances.InsertColumns, SheetAllowances.InsertRows, SheetAllowances.InsertHyperlinks,
                SheetAllowances.DeleteColumns, SheetAllowances.DeleteRows, SheetAllowances.Sort, SheetAllowances.AutoFilter, SheetAllowances.PivotTables];
            for (var i = 0; i < kinds.Length; i++)
            {
                if (a.Flag(5 + i, false))
                    allow |= kinds[i];
            }
            if (a.Flag(2, true))
                o.Sheet.Protect(a.Text(0), allow);
            o.Excel.OpenToMacros(o.Sheet, a.Flag(4, false));
        });
        t.Method("Unprotect([Password])", (o, a) => o.Sheet.Unprotect(a.Text(0)));
        t.Get("ProtectContents As Boolean", o => o.Sheet.IsProtected);
        t.Get("Names As Names", o => new MeanwhileNames(o.Book, o.Sheet));
    }

    public static void Describe(VbaTypeBuilder<WorkbookObject> t) => t.Get("Names As Names", o => new MeanwhileNames(o.Book, null));

    public static void Describe(VbaTypeBuilder<ApplicationObject> t)
    {
        t.Kept("Calculation As XlCalculation", -4105);
        t.Method("Goto([Reference], [Scroll])", async (o, a) =>
        {
            var cells = a[0].AsObject as RangeObject ?? o.Excel.CellsOf(o.Excel.ActiveSheet!, o.Excel.ActiveSheet!.ConvertFormula("=" + a[0].ToText(), ReferenceStyle.R1C1, ReferenceStyle.A1)) ?? throw ExcelErrors.Failed();
            if (cells.Sheet != o.Excel.ActiveSheet)
                cells.Sheet.Activate();
            await cells.SelectAsync();
            if (a.Flag(1, false))
                cells.Scroll(true);
            return true;
        });
    }
}

sealed class MeanwhileNames(Workbook book, Worksheet? sheet) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<MeanwhileNames>("Names", t =>
    {
        t.Method("Add([Name], [RefersTo], [Visible], [MacroType], [ShortcutKey], [Category], [NameLocal], [RefersToLocal], [CategoryLocal], [RefersToR1C1], [RefersToR1C1Local]) As Name", (o, a) =>
        {
            var name = a[0].ToText();
            var on = o.sheet;
            if (name.LastIndexOf('!') is >= 0 and var at)
                (on, name) = (o.Book.Sheet(name[..at].Trim('\'')), name[(at + 1)..]);
            var text = a[1].AsObject is RangeObject cells ? "=" + cells.Sheet.Address(cells.Area, external: false).Insert(0, "'" + cells.Sheet.Name.Replace("'", "''") + "'!") : a[1].ToText();
            o.Book.Names.SetLocal(name, text, o.Book.ActiveSheet, o.Book.ActiveSheet.ActiveCell, on, ReferenceStyle.A1, Culture.EnUS);
            o.Excel.Pend(o.Book);
            return VbaValue.Nothing;
        });
        t.Inherits(Shared);
    });

    readonly Worksheet? sheet = sheet;

    public override VbaType Type => Described;
}
