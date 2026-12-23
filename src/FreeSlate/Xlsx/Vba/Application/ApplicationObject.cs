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
        t.Get("Value As String", _ => "Microsoft Excel");
        AddSettings(t);
        AddTools(t);
        AddAsking(t);
        AddParts(t);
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
