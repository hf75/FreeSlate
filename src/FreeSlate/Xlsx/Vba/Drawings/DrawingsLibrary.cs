using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// The types of shapes, and what sheets, workbooks and the application have of them.

static partial class ExcelLibrary
{
    static partial void AddDrawings(VbaLibrary l)
    {
        l.Add(ControlFormatObject.Described);
        l.Add(OleFormatObject.Described);
        l.Add(LinkFormatObject.Described);
        l.Add(ShapesObject.Described);
        l.Add(ShapeObject.Described);
        l.Add(NoteShapeObject.Described);
        l.Add(NoteShapeObject.Ranged);
        l.Add(NoteAdjustmentsObject.Described);
        l.Add(NoteTextBoxObject.Described);
        l.Add(ShapeRangeObject.Described);
        l.Add(GroupShapesObject.Described);
        l.Add(FreeformBuilderObject.Described);
        l.Add(ShapeNodesObject.Described);
        l.Add(ShapeNodeObject.Described);
        l.Add(AdjustmentsObject.Described);
        l.Add(ConnectorObject.Described);
        l.Add(CalloutObject.Described);
        l.Add(Model3DObject.Described);
        l.Add(PictureFormatObject.Described);
        l.Add(TextEffectObject.Described);
        l.Add(ColorObject.Described);
        l.Add(FillObject.Described);
        l.Add(LineObject.Described);
        l.Add(ShadowObject.Described);
        l.Add(DepthObject.Described);
        l.Add(TextFrameObject.Described);
        l.Add(NoteFrameObject.Described);
        l.Add(TextFrame2Object.Described);
        foreach (var type in OldObject.Described.Values.Concat(OldObjects.Described.Values))
            l.Add(type);
    }
}

static partial class OfficeLibrary
{
    static partial void AddDrawings(VbaLibrary l)
    {
        // Both libraries have these; the objects are the same, with the members Excel's has.
        foreach (var type in new[]
        {
            ColorObject.Described, FillObject.Described, LineObject.Described, ShadowObject.Described, DepthObject.Described, TextFrame2Object.Described, AdjustmentsObject.Described, CalloutObject.Described,
            ConnectorObject.Described, FreeformBuilderObject.Described, GroupShapesObject.Described, PictureFormatObject.Described, ShapeObject.Described, ShapeNodeObject.Described, ShapeNodesObject.Described,
            ShapeRangeObject.Described, ShapesObject.Described, TextEffectObject.Described, Model3DObject.Described,
        })
        {
            type.Library = ExcelLibrary.Library;
            l.Add(type);
        }
        l.Add(GradientStopsObject.Described);
        l.Add(GradientStopObject.Described);
        l.Add(GlowObject.Described);
        l.Add(SoftEdgeObject.Described);
        l.Add(ReflectionObject.Described);
        l.Add(CropObject.Described);
        l.Add(TextRange2Object.Described);
        l.Add(Font2Object.Described);
        l.Add(ParagraphFormat2Object.Described);
        l.Add(BulletFormat2Object.Described);
        l.Add(TabStops2Object.Described);
        l.Add(TabStop2Object.Described);
        l.Add(TextColumn2Object.Described);
        l.Add(Ruler2Object.Described);
        l.Add(RulerLevels2Object.Described);
        l.Add(RulerLevel2Object.Described);
        l.Add(ThemeObject.Described);
        l.Add(ThemeColorsObject.Described);
        l.Add(ThemeColorObject.Described);
        l.Add(ThemeFontSchemeObject.Described);
        l.Add(ThemeFontsObject.Described);
        l.Add(ThemeFontObject.Described);
        l.Add(ThemeEffectsObject.Described);
    }
}

sealed partial class WorksheetObject
{
    static partial void AddDrawings(VbaTypeBuilder<WorksheetObject> t)
    {
        t.Get("Shapes As Shapes", o => new ShapesObject(o.Sheet));
        foreach (var plural in OldObject.Kinds.Select(k => k.Plural).Where(k => k != "EditBoxes").Append("DrawingObjects"))
        {
            t.Method(plural + "([Index]) As Object", (o, a) => OldObjects.Of(o.Sheet, plural, a));
            t.Hide(plural);
        }
    }
}

sealed partial class WorkbookObject
{
    static partial void AddDrawings(VbaTypeBuilder<WorkbookObject> t)
    {
        t.Get("Theme As OfficeTheme", o => new ThemeObject(o.Book));
        t.Method("ApplyTheme(Filename As String)", (o, a) =>
        {
            try
            {
                o.Book.ApplyTheme(o.Excel.FileOf(a[0].ToText()) ?? throw ExcelErrors.MethodFailed("ApplyTheme", "Workbook"));
            }
            catch (InvalidDataException)
            {
                throw ExcelErrors.MethodFailed("ApplyTheme", "Workbook");
            }
        });
    }
}
