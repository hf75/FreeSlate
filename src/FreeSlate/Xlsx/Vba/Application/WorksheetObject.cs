using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A sheet with cells.</summary>
sealed class WorksheetObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<WorksheetObject>("Worksheet", t =>
    {
        t.Property("Name As String", o => o.Sheet.Name, (o, value) =>
        {
            o.Book.RenameSheet(o.Sheet, value.ToText());
            o.Excel.Pend(o.Book);
        });
        t.Get("CodeName As String", o => o.Sheet.CodeName ?? "");
        t.Get("Index As Long", o => o.Sheet.Index + 1);
        t.Get("Cells As Range", o => All(o.Sheet));
        t.Get("Rows As Range", o => All(o.Sheet, RangeKind.Rows));
        t.Get("Columns As Range", o => All(o.Sheet, RangeKind.Columns));
        t.Get("Range(Cell1, [Cell2]) As Range", (o, a) => Range(o.Sheet, a, "Worksheet"));
        t.Get("UsedRange As Range", o => new RangeObject(o.Sheet, o.Sheet.UsedRange ?? new RangeRef(0, 0, 0, 0)));
        t.Method("Evaluate(Name)", (o, a) => o.Excel.Evaluate(o.Sheet, a[0]));
        t.Method("_Evaluate(Name)", (o, a) => o.Excel.Evaluate(o.Sheet, a[0]));
        t.Evaluate((o, name) => o.Excel.Evaluate(o.Sheet, name));
        t.Method("Calculate", o => o.Excel.Calculate(o.Sheet));
        t.Event("Change(Target As Range)");
        t.Event("SelectionChange(Target As Range)");
        t.Event("Activate");
        t.Event("Deactivate");
        t.Event("Calculate");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => Sheet;

    public override VbaObject? Parent => new WorkbookObject(Book);

    /// <summary>All cells of a sheet, counted as cells, rows or columns.</summary>
    public static RangeObject All(Worksheet sheet, RangeKind kind = RangeKind.Cells) => new(sheet, [new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1)], kind);

    /// <summary>
    /// The cells Range(Cell1, Cell2) means on a sheet: a text that names cells ("A1:B3", "A1,C3", "Total", "Sales[Amount]"), or the rectangle between two
    /// corners, which are texts or ranges.
    /// </summary>
    public static RangeObject Range(Worksheet sheet, VbaArguments a, string type)
    {
        var first = Corner(a[0]);
        if (!a.Has(1))
            return first;
        var last = Corner(a[1]);
        if (first.Sheet != last.Sheet)
            throw ExcelErrors.ObjectFailed("Range", type);
        return new RangeObject(first.Sheet, first.Areas.Concat(last.Areas).Aggregate((x, y) => x.Union(y)));

        RangeObject Corner(VbaValue value) => value.AsObject is RangeObject cells ? cells : ExcelApplication.Of(sheet.Workbook).CellsOf(sheet, value.ToText()) ?? throw ExcelErrors.ObjectFailed("Range", type);
    }
}
