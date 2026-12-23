using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Embedded files and the controls of other programs, as OLEObject and OLEObjects have them. Files are put onto a sheet and told what they are; opening them is the host's.</summary>
static class EmbeddedObjects
{
    /// <summary>The program an object is of; null for one of the sheet's own.</summary>
    public static string? ProgramOf(SheetDrawing drawing) => drawing.Embedded?.ProgramId ?? drawing.ActiveX?.ProgramId;

    public static bool Fits(SheetDrawing drawing) => drawing.Kind is DrawingKind.Embedded or DrawingKind.ActiveX;
}

/// <summary>OLEObject: an embedded or linked file, or an ActiveX control.</summary>
sealed class OleObject : OldSet
{
    readonly SheetDrawing drawing;
    readonly int number;

    public OleObject(SheetDrawing drawing) : base(drawing.Sheet, "OLEObject") => (this.drawing, number) = (drawing, drawing.Number);

    public static readonly VbaType Described = VbaType.Of<OleObject>("OLEObject", t =>
    {
        Describe(t, "OLEObject");
        t.Property("Name As String", o => o.drawing.Name, (o, value) => ShapeObject.Rename(o.Excel, o.drawing, value.ToText()));
        t.Get("Index As Long", o => OleObjects.All(o.Sheet).TakeWhile(d => d.Number != o.number).Count() + 1);
        t.Get("TopLeftCell As Range", o => new RangeObject(o.Sheet, new RangeRef(o.drawing.Corners.First)));
        t.Get("BottomRightCell As Range", o => new RangeObject(o.Sheet, new RangeRef(o.drawing.Corners.Last)));
        t.Get("progID As String", o => EmbeddedObjects.ProgramOf(o.drawing) ?? "");
        // XlOLEType: 0 for a link, 1 for a file, 2 for a control.
        t.Get("OLEType", o => o.drawing.ActiveX != null ? 2 : o.drawing.Embedded?.IsLinked == true ? 0 : 1);
        t.Get("SourceName As String", o => o.drawing.Embedded?.LinkPath ?? throw ExcelErrors.CannotGet("SourceName", "OLEObject"));
        t.Property("LinkedCell As String", o => o.Control("LinkedCell").LinkedCell, (o, value) => o.Control("LinkedCell").LinkedCell = value.ToText());
        t.Property("ListFillRange As String", o => o.Control("ListFillRange").InputRange, (o, value) => o.Control("ListFillRange").InputRange = value.ToText());
        t.Kept("AutoLoad As Boolean", false, o => o.Excel.KeptOf(o.Identity));
        t.Refused("Object", "the objects of controls come with the forms, and those of files with their programs");
        t.Refused("Activate, Verb, Update", "opens another program, which is the host's to do");
        t.Inherits(Shared);
    });

    ActiveXControl Control(string property) => drawing.ActiveX ?? throw ExcelErrors.CannotGet(property, "OLEObject");

    public override IReadOnlyList<SheetDrawing> Drawings => [drawing];

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, number, nameof(OleObject));
}

/// <summary>OLEObjects: the embedded files and ActiveX controls of a sheet.</summary>
sealed class OleObjects(Worksheet sheet) : OldSet(sheet, "OLEObjects")
{
    public static readonly VbaType Described = VbaType.Of<OleObjects>("OLEObjects", t =>
    {
        Describe(t, "OLEObject");
        t.Collection("Item(Index) As Object", o => o.Drawings.Count, (o, index) => new OleObject(ShapesObject.Find(o.Excel, o.Drawings, index)));
        t.Method("Add([ClassType], [Filename], [Link], [DisplayAsIcon], [IconFileName], [IconIndex], [IconLabel], [Left], [Top], [Width], [Height]) As OLEObject", (o, a) => new OleObject(Made(o.Sheet, o.Excel, a)));
        t.Inherits(Shared);
    });

    public static IEnumerable<SheetDrawing> All(Worksheet sheet) => sheet.Drawings.Where(EmbeddedObjects.Fits);

    /// <summary>Puts a file onto the sheet, as OLEObjects.Add and Shapes.AddOLEObject do, which have the same arguments. New objects of a class would need its program.</summary>
    public static SheetDrawing Made(Worksheet sheet, ExcelApplication excel, VbaArguments a)
    {
        if (!a.Has(1) || a[1].ToText() is not { Length: > 0 } file)
            throw ExcelErrors.NotDone("OLEObjects.Add of a class: controls and documents of other programs are kept, but not made");
        if (a.Flag(2, false))
            throw ExcelErrors.NotDone("OLEObjects.Add with a link: files are put in, but not linked");
        var (left, top, _, _) = sheet.BoxOf(new RangeRef(sheet.ActiveCell));
        var made = sheet.AddEmbedded(ShapesObject.Read(excel, a, file), file[(file.LastIndexOfAny(['/', '\\', ':']) + 1)..], a.Has(7) ? a[7].ToDouble() : left, a.Has(8) ? a[8].ToDouble() : top);
        if (a.Has(9))
            made.Width = a[9].ToDouble();
        if (a.Has(10))
            made.Height = a[10].ToDouble();
        return made;
    }

    public override IReadOnlyList<SheetDrawing> Drawings => [.. All(Sheet)];

    public override VbaType Type => Described;
}
