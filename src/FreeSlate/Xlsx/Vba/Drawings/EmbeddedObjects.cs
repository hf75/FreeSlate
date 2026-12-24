using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Embedded files, beside the controls of other programs, as OLEObject and OLEObjects have them. Files are put onto a sheet and told what they are; opening them is the host's.</summary>
static class EmbeddedObjects
{
    /// <summary>The program an object is of; null for one of the sheet's own.</summary>
    public static string? ProgramOf(SheetDrawing drawing) => drawing.Embedded?.ProgramId ?? drawing.ActiveX?.ProgramId;

    public static bool Fits(SheetDrawing drawing) => drawing.Kind is DrawingKind.Embedded or DrawingKind.ActiveX;

    /// <summary>
    /// Puts a file or a control of Microsoft Forms onto the sheet, as OLEObjects.Add and Shapes.AddOLEObject do, which have the same arguments. New objects of another
    /// class would need its program.
    /// </summary>
    public static SheetDrawing Made(Worksheet sheet, ExcelApplication excel, VbaArguments a)
    {
        if (!a.Has(1) || a[1].ToText() is not { Length: > 0 } file)
        {
            if (!a.Has(0) || Objects.ActiveXMarkup.KindOf(a[0].ToText()) is not { } kind)
                throw ExcelErrors.NotDone("OLEObjects.Add of a class: the controls of Microsoft Forms are made, those and the documents of other programs are kept, but not made");
            var (x, y, _, _) = sheet.BoxOf(new RangeRef(sheet.ActiveCell));
            return sheet.AddActiveX(kind, a.Has(7) ? a[7].ToDouble() : x, a.Has(8) ? a[8].ToDouble() : y, a.Has(9) ? a[9].ToDouble() : null, a.Has(10) ? a[10].ToDouble() : null).Drawing;
        }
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
}
