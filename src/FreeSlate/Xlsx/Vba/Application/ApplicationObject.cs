using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The application: what macros know as Application.</summary>
sealed partial class ApplicationObject(ExcelApplication excel) : ExcelObject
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
        t.Get("Caller([Index])", o => o.Excel.CallerNow);
        t.Get("ThisCell As Range", o => o.Excel.ThisCell);
        t.Method("Volatile([Volatile])", (o, a) => o.Excel.SetVolatile(a.Flag(0, true)));
        t.Method("Goto([Reference], [Scroll])", async (o, a) => await o.Excel.GotoAsync(a[0], a.Flag(1, false)));
        t.Get("PreviousSelections([Index])", (o, a) => o.Excel.PreviousSelections(a[0]));
        AddCells(t);
        AddDrawings(t);
        AddPivotTables(t);
        AddQueries(t);
        AddControls(t);
        t.Inherits(Shared);
    });

    /// <summary>What the application has of cells: the formats Find looks for, what was cut or copied.</summary>
    static partial void AddCells(VbaTypeBuilder<ApplicationObject> t);

    /// <summary>What it has of shapes and charts.</summary>
    static partial void AddDrawings(VbaTypeBuilder<ApplicationObject> t);

    /// <summary>What it has of pivot tables and slicers.</summary>
    static partial void AddPivotTables(VbaTypeBuilder<ApplicationObject> t);

    /// <summary>What it has of queries and databases.</summary>
    static partial void AddQueries(VbaTypeBuilder<ApplicationObject> t);

    /// <summary>What it has of controls and forms.</summary>
    static partial void AddControls(VbaTypeBuilder<ApplicationObject> t);

    public override VbaType Type => Described;

    public override ExcelApplication Excel => excel;

    public override object Identity => excel;

    public override VbaObject? Parent => this;
}
