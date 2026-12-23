using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The application: what macros know as Application.</summary>
sealed class ApplicationObject(ExcelApplication excel) : ExcelObject
{
    public static readonly VbaType Described = VbaType.Of<ApplicationObject>("Application", t =>
    {
        GlobalObject.Describe(t);
        t.Get("Name As String", _ => "Microsoft Excel");
        t.Get("_Default As String", _ => "Microsoft Excel");
        t.Default("_Default");
        t.Property("ScreenUpdating As Boolean", o => o.Excel.ScreenUpdating, (o, value) => o.Excel.ScreenUpdating = value);
        t.Property("DisplayAlerts As Boolean", o => o.Excel.DisplayAlerts, (o, value) => o.Excel.DisplayAlerts = value);
        t.Property("EnableEvents As Boolean", o => o.Excel.EnableEvents, (o, value) => o.Excel.EnableEvents = value);
        t.Property("Interactive As Boolean", o => o.Excel.Interactive, (o, value) => o.Excel.Interactive = value);
        t.Property("Cursor As XlMousePointer", o => o.Excel.Cursor, (o, value) => o.Excel.Cursor = value);
        t.Property("StatusBar", o => o.Excel.StatusBar is { } text ? text : (VbaValue)false, (o, value) => o.Excel.StatusBar = value.Kind == VbaKind.Boolean && !value.ToBoolean() ? null : value.ToText());
        t.Property("Calculation As XlCalculation", o => o.Excel.Calculation, (o, value) => { });
        t.Let("Calculation As XlCalculation", async (o, _, value) => await o.Excel.SetCalculationAsync(value.ToInt32()));
        t.Method("CalculateFull", async (o, _) => await o.Excel.CalculateAsync(all: true));
        t.Method("CalculateFullRebuild", async (o, _) => await o.Excel.CalculateAsync(all: true));
        t.Method("Goto([Reference], [Scroll])", async (o, a) => await o.Excel.GotoAsync(a[0], a.Flag(1, false)));
        t.Get("PreviousSelections([Index])", (o, a) => o.Excel.PreviousSelections(a[0]));
        ApplicationCells.Describe(t);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override ExcelApplication Excel => excel;

    public override object Identity => excel;

    public override VbaObject? Parent => this;
}
