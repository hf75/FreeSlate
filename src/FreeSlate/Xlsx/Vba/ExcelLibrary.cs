using System.Text;
using FreeSlate.Vba;
using FreeSlate.Vba.Library;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The library "Excel": all types, enumerations and constants macros find under that name. Each group of objects is described in a folder of its own,
/// in a file that adds its types here by one of the partial methods; what a group does not describe yet is named by the listing of the library
/// (Resources/excelLibrary.txt), so that every macro which uses it compiles and learns by error 445 what is not done.
/// </summary>
static partial class ExcelLibrary
{
    public static readonly VbaLibrary Library = new("Excel", l =>
    {
        l.Uses(OfficeLibrary.Library);
        l.Uses(StandardOle.Library);
        l.Uses(ProjectLibrary.Library);
        l.Share(ExcelObject.Shared);
        AddApplication(l);
        AddCells(l);
        AddDrawings(l);
        AddCharts(l);
        AddPivotTables(l);
        AddQueries(l);
        AddControls(l);
        l.Globals(GlobalObject.Described);
        l.Declares(() => Listing("excelLibrary.txt"));
    }, "Microsoft Excel 16.0 Object Library");

    /// <summary>The application, workbooks, sheets, windows, names and what belongs to them (folder Application).</summary>
    static partial void AddApplication(VbaLibrary l);

    /// <summary>Ranges and what lies on cells: formats, notes, links, rules, filters, tables, the page (folder Cells).</summary>
    static partial void AddCells(VbaLibrary l);

    /// <summary>Shapes, pictures and the drawing objects of old (folder Drawings).</summary>
    static partial void AddDrawings(VbaLibrary l);

    /// <summary>Charts and their parts (folder Charts).</summary>
    static partial void AddCharts(VbaLibrary l);

    /// <summary>Pivot tables, their caches and slicers (folder Pivot).</summary>
    static partial void AddPivotTables(VbaLibrary l);

    /// <summary>Queries, connections, the model and XML maps (folder Queries).</summary>
    static partial void AddQueries(VbaLibrary l);

    /// <summary>Controls on sheets (folder Controls).</summary>
    static partial void AddControls(VbaLibrary l);

    /// <summary>The text of a listing among the engine's resources.</summary>
    public static string Listing(string name)
    {
        using var stream = typeof(ExcelLibrary).Assembly.GetManifestResourceStream(name) ?? throw new InvalidOperationException($"The engine lacks its part {name}.");
        using var reader = new StreamReader(stream, Encoding.UTF8);
        return reader.ReadToEnd();
    }
}

/// <summary>
/// The library "Office", which the applications of Office share: its enumerations (all that begin with mso), and the objects Excel hands out from it,
/// each group added by one of the partial methods as in <see cref="ExcelLibrary"/>.
/// </summary>
static partial class OfficeLibrary
{
    public static readonly VbaLibrary Library = new("Office", l =>
    {
        l.Uses(StandardOle.Library);
        l.Share(ExcelObject.Shared);
        AddApplication(l);
        AddDrawings(l);
        l.Declares(() => ExcelLibrary.Listing("officeLibrary.txt"));
    }, "Microsoft Office 16.0 Object Library");

    /// <summary>Command bars, file dialogs, document properties and what else the application hands out (folder Application).</summary>
    static partial void AddApplication(VbaLibrary l);

    /// <summary>The parts of shapes that are Office's: texts, glow, reflection, SmartArt (folder Drawings).</summary>
    static partial void AddDrawings(VbaLibrary l);
}

/// <summary>The library "VBIDE" ("Microsoft Visual Basic for Applications Extensibility"): the project as an object of its own programs.</summary>
static partial class ProjectLibrary
{
    public static readonly VbaLibrary Library = new("VBIDE", l =>
    {
        l.Uses(OfficeLibrary.Library);
        l.Share(ExcelObject.Shared);
        AddProjects(l);
        l.Declares(() => ExcelLibrary.Listing("projectLibrary.txt"));
    }, "Microsoft Visual Basic for Applications Extensibility 5.3");

    /// <summary>Projects, their components and references (folder Application).</summary>
    static partial void AddProjects(VbaLibrary l);
}
