using System.Xml.Linq;
using FreeSlate.Pptx.SmartArt;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// Shapes of a SmartArt diagram as Shape and ShapeRange: those of a point (SmartArtNode.Shapes), and what GroupItems gives of all. The layout sees to where they are, how large and of which form, so that
/// macros only read this; their looks and their words are changed as those of other shapes are, and go to the points the shape stands for (measured: questions/vba/vbaexcel3/40-smartart).
/// </summary>
/// <param name="parent">The point or the group they were asked for from.</param>
/// <param name="smart">The diagram.</param>
/// <param name="shapes">The shapes as the diagram has them now.</param>
/// <param name="isRange">Whether they are a ShapeRange.</param>
sealed class DiagramShapeObject(VbaObject parent, SmartArtObject smart, IReadOnlyList<XElement> shapes, bool isRange = false) : SheetPart(smart.Home), IDrawsText
{
    public static readonly VbaType Described = VbaType.Of<DiagramShapeObject>("Shape", t => Describe(t, false)), Item = VbaType.Of<DiagramShapeObject>("Shape", t => Describe(t, true)),
        Ranged = VbaType.Of<DiagramShapeObject>("ShapeRange", t =>
        {
            t.Collection("Shape", o => o.ids.Count, (o, index) => o.One(ArgumentReading.Place(index, o.ids.Count)));
            Describe(t, false);
            t.Fails("Group, Regroup", ByLayout);
            t.Fails("Align, Distribute", DrawingErrors.Bad);
        });

    /// <summary>What the layout alone sees to.</summary>
    static VbaException ByLayout() => ExcelErrors.NotDone("the layout of the diagram sees to it");

    /// <param name="t">The description.</param>
    /// <param name="ofGroup">Whether it is one of GroupItems: these raise another error than those of points for what only shapes on a sheet have.</param>
    static void Describe(VbaTypeBuilder<DiagramShapeObject> t, bool ofGroup)
    {
        t.Get("Type As MsoShapeType", o => o.Shapes.Count > 0 ? 1 : LookPart.MixedChoice);
        t.Get("AutoShapeType As MsoAutoShapeType", o => o.Told(s => Preset(s) is { } preset ? ShapeKinds.Of(preset)?.Number ?? ShapeKinds.Mixed : ShapeKinds.NotPrimitive, LookPart.MixedChoice));
        t.Let("AutoShapeType As MsoAutoShapeType", (_, _) => throw ByLayout());
        t.Get("Child As MsoTriState", _ => -1);
        t.Get("ParentGroup As Shape", o => o.IsRange ? throw DrawingErrors.Denied() : new ShapeObject(o.Smart.Drawing));
        foreach (var (name, attribute) in new[] { ("AlternativeText", "descr"), ("Title", "title") })
        {
            t.Property(name + " As String", o => o.Told(s => o.Smart.Diagram.Held.Holders(s) is [var holder, ..] ? Diagram.Said(holder, attribute) ?? "" : "", ""), (o, value) =>
            {
                var said = value.ToText();
                o.Each((diagram, shape) =>
                {
                    foreach (var holder in diagram.Holders(shape))
                        Diagram.Describe(holder, attribute, said);
                });
            });
        }

        // Where it lies.
        t.Get("Left As Single", o => o.Number(b => b.Left));
        t.Get("Top As Single", o => o.Number(b => b.Top));
        t.Get("Width As Single", o => o.Number(b => b.Width));
        t.Get("Height As Single", o => o.Number(b => b.Height));
        foreach (var side in new[] { "Left", "Top", "Width", "Height" })
            t.Let(side + " As Single", (_, _) => throw ByLayout());
        t.Property("LockAspectRatio As MsoTriState", o => o.Said.TryGetValue("LockAspectRatio", out var on) ? on : 0, (o, value) => o.Said["LockAspectRatio"] = LookPart.Flag(value) ? -1 : 0);
        // It turns, and tells nothing of it.
        t.Property("Rotation As Single", o => o.Shapes.Count > 0 ? 0f : throw ExcelErrors.Deleted(), (o, value) => o.Turn(value.ToDouble(), false));
        t.Method("IncrementRotation(Increment As Single)", (o, a) => o.Turn(a[0].ToDouble(), true));
        t.Get("HorizontalFlip As MsoTriState", _ => 0);
        t.Get("VerticalFlip As MsoTriState", _ => 0);
        t.Get("ZOrderPosition As Long", _ => 0);

        // What it looks like.
        t.Get("Fill As FillFormat", o => new FillObject(o, o.Looks));
        t.Get("Line As LineFormat", o => new LineObject(o, o.Looks, o.Shapes.Any(s => Preset(s) is "line" or "straightConnector1" or null)));
        t.Get("Shadow As ShadowFormat", o => new ShadowObject(o, o.Looks));
        t.Get("Glow As GlowFormat", o => new GlowObject(o, o.Looks));
        t.Get("SoftEdge As SoftEdgeFormat", o => new SoftEdgeObject(o, o.Looks));
        t.Get("Reflection As ReflectionFormat", o => new ReflectionObject(o, o.Looks));
        t.Get("ThreeD As ThreeDFormat", o => new DepthObject(o, o.Looks));
        // Any look made by hand makes them mixed (measured).
        t.Property("ShapeStyle As MsoShapeStyleIndex", o => o.Told(s => o.Smart.Diagram.Held.Holders(s) is [var holder, ..] ? IsDressed(holder) ? LookPart.MixedChoice : ShapeStyles.Number(Styled(holder)) : 0, LookPart.MixedChoice), (o, value) =>
        {
            var made = new XElement("shape", new XElement("spPr"));
            if (!ShapeStyles.Apply(made, value.ToInt32()))
                throw DrawingErrors.Bad();
            var (look, style) = (made.Elements().First(), made.Elements().Last());
            o.Each((diagram, shape) => diagram.Dress(shape, style.Elements(), [.. look.Elements()]));
        });
        t.Property("BackgroundStyle As MsoBackgroundStyleIndex", o => o.Told(s => o.Smart.Diagram.Held.Holders(s) is [var holder, ..] && IsDressed(holder) ? LookPart.MixedChoice : 0, LookPart.MixedChoice), (_, _) => throw DrawingErrors.Bad());
        t.Property("GraphicStyle As MsoGraphicStyleIndex", _ => 0, (_, _) => throw DrawingErrors.Bad());
        t.Property("BlackWhiteMode As MsoBlackWhiteMode", _ => 1, (_, _) => throw ByLayout());

        // Its text and its outline.
        t.Get("TextFrame2 As TextFrame2", o => o.Texts.Count > 0 ? new TextFrame2Object(o, o.Book, () => o.Texts) : new TextFrame2Object(o, o.Book, () => [Wordless(o.Book)]) { IsWordless = true });
        t.Get("TextFrame As TextFrame", o => new TextFrameObject(o, o.Book, () => o.Texts is { Count: > 0 } all ? all : [Wordless(o.Book)]) { Kind = ofGroup ? TextFrameObject.OfDiagram : TextFrameObject.OfPoint });
        t.Get("TextEffect As TextEffectFormat", o => new TextEffectObject(o, () => o.Texts is { Count: > 0 } all ? all : throw ExcelErrors.Deleted()));
        t.Get("Adjustments As Adjustments", o => new DiagramOutlineObject(o, true));
        t.Get("Nodes As ShapeNodes", o => new DiagramOutlineObject(o, false));

        // What becomes of it.
        t.Method("Delete", o => o.Delete());
        t.Method("Select([Replace])", async (o, _) => await o.SelectAsync());
        // Excel leaves nothing that could be pasted of a single shape, and cuts the whole diagram with it (measured).
        t.Method("Copy", o =>
        {
            _ = o.Shapes;
            o.Excel.Clip(null);
        });
        t.Method("Cut", o =>
        {
            _ = o.Shapes;
            o.Excel.Clip(null);
            ShapeObject.Delete(o.Excel, o.Smart.Drawing);
        });
        t.Method("CopyPicture([Appearance As XlPictureAppearance = 1], [Format As XlCopyPictureFormat = -4147])", (_, _) => throw ExcelErrors.NotDone("a picture of one shape of a diagram"));

        // These do nothing here, as in Excel.
        t.Property("Decorative As MsoTriState", _ => 0, (_, _) => { });
        t.Method("ZOrder(ZOrderCmd As MsoZOrderCmd)", (_, _) => { });
        t.Method("ScaleWidth(Factor As Single, RelativeToOriginalSize As MsoTriState, [Scale])", (_, _) => { });
        t.Method("ScaleHeight(Factor As Single, RelativeToOriginalSize As MsoTriState, [Scale])", (_, _) => { });
        t.Method("Apply", _ => { });
        t.Harmless("Decorative, ZOrder, ScaleWidth, ScaleHeight, Apply");
        t.Get("Script As Script", _ => VbaValue.Nothing);
        t.Get("HasSmartArt As MsoTriState", _ => 0);

        // What it has not.
        t.Fails("Name, ID, Visible, Connector, ConnectionSiteCount, HasChart, Chart, HasDiagram, HasDiagramNode, Diagram, DiagramNode, IncrementLeft, IncrementTop, Ungroup, RerouteConnections", ByLayout);
        t.Fails("PickUp, SetShapesDefaultProperties, Flip, SmartArt", DrawingErrors.Bad);
        t.Fails("Vertices", DrawingErrors.Failed);
        t.Fails("Callout, PictureFormat, Model3D", () => ExcelErrors.NotDone("callouts, pictures and models among the shapes of a diagram"));
        Func<VbaException> lacks = ofGroup ? static () => ExcelErrors.Failed() : ExcelErrors.NoSuchMember;
        t.Fails("GroupItems", ofGroup ? lacks : DrawingErrors.Denied);
        t.Fails("Locked, ConnectorFormat, CanvasItems, Duplicate", ofGroup ? lacks : ByLayout);
        t.Fails("OnAction, Placement, TopLeftCell, BottomRightCell, DrawingObject, Hyperlink, FormControlType, ControlFormat, LinkFormat, OLEFormat, PlacePictureInCell", lacks);
        t.Fails("CanvasCropLeft, CanvasCropTop, CanvasCropRight, CanvasCropBottom", ExcelErrors.NoSuchMember);
        t.Inherits(Shared);
    }

    static readonly XNamespace A = Dml.A;

    readonly IReadOnlyList<string> ids = [.. shapes.Select(IdOf)];

    static string IdOf(XElement shape) => (string?)shape.Attribute("modelId") ?? "";

    static XElement? Child(XElement shape, string name) => shape.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    static string? Preset(XElement shape) => (string?)Child(shape, "spPr")?.Element(A + "prstGeom")?.Attribute("prst");

    /// <summary>The style of its own a point has and what is said beside it, as a shape has them.</summary>
    static XElement Styled(XElement point) => new("shape", new XElement("spPr", Child(point, "spPr")?.Elements()), Child(point, "prSet") is { } set ? Child(set, "style") : null);

    /// <summary>Whether a point has a fill, a line, effects or depth of its own; that its line was taken away does not count (measured).</summary>
    static bool IsDressed(XElement point) => Child(point, "spPr") is { } look && look.Elements().Any(e => e.Name.LocalName switch
    {
        "solidFill" or "gradFill" or "pattFill" or "blipFill" or "noFill" or "grpFill" or "effectDag" or "scene3d" or "sp3d" => true,
        "ln" => e.HasAttributes || e.Elements().Any(part => part.Name.LocalName != "noFill"),
        "effectLst" => e.HasElements,
        _ => false,
    });

    SmartArtObject Smart => smart;

    bool IsRange => isRange;

    /// <summary>The shapes as they are now: the diagram may have been arranged anew.</summary>
    /// <exception cref="VbaException">Error 424: one is there no longer.</exception>
    IReadOnlyList<XElement> Shapes => smart.IsThere ? [.. ids.Select(id => smart.Diagram.Held.Shape(id) ?? throw ExcelErrors.Deleted())] : throw ExcelErrors.Deleted();

    IDictionary<string, VbaValue> Said => Excel.KeptOf((OriginSheet, ids[0], nameof(DiagramShapeObject)));

    DiagramShapeObject One(int place) => Shapes is var all && place >= 0 ? new(parent, smart, [all[place]]) : throw DrawingErrors.Failed();

    VbaValue Told(Func<XElement, VbaValue> read, VbaValue mixed) => LookPart.Common(Shapes, read, mixed);

    VbaValue Number(Func<(double Left, double Top, double Width, double Height), double> read) => Told(s => (float)read(smart.Diagram.Place(s)), LookPart.MixedNumber);

    /// <summary>Does something to each shape; the diagram is arranged anew once.</summary>
    void Each(Action<Diagram, XElement> change)
    {
        var (diagram, all) = (smart.Diagram, Shapes);
        SmartArtObject.Try(() => diagram.Change(d =>
        {
            foreach (var shape in all)
                change(d, shape);
        }));
    }

    void Turn(double degrees, bool more)
    {
        if (!double.IsFinite(degrees) || Math.Abs(degrees) > 1e6)
            throw DrawingErrors.Bad();
        Each((diagram, shape) => diagram.Turn(shape, degrees, more));
    }

    LookPlaces Looks => new(Book, _ =>
    {
        var diagram = smart.Diagram;
        return [.. Shapes.Select(s => new DiagramShapePlace(diagram, IdOf(s)))];
    });

    /// <summary>How many proportions the outline of the first has.</summary>
    public int Proportions => Shapes is [var first, ..] ? ShapeOutline.Adjustments(Child(first, "spPr")?.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom")).Count : 0;

    /// <summary>The words of all points the shapes show.</summary>
    IReadOnlyList<DrawingText> Texts => smart.Diagram is var diagram ? [.. Shapes.SelectMany(diagram.Held.Shown).Select(p => diagram.Held.Points.Find(IdOf(p))).OfType<TreePoint>().Select(p => diagram.Of(p).WordsBy(SmartArtObject.Try))] : [];

    /// <summary>What a shape that shows the words of no point has instead: a frame that tells what is usual, and takes nothing.</summary>
    static DrawingText Wordless(Workbook book) => new(book, () => null, () => throw DrawingErrors.Bad(), _ => throw DrawingErrors.Bad()) { Arranged = true };

    public (Func<DrawnLetters> Letters, int Before)? Drawn => Shapes is [var shape] ? (() => smart.Diagram.Letters(shape), 0) : null;

    /// <summary>Takes all points away whose words the shapes show; what shows none cannot go.</summary>
    void Delete()
    {
        var diagram = smart.Diagram;
        var points = Shapes.SelectMany(diagram.Held.Shown).Select(IdOf).ToHashSet(StringComparer.Ordinal);
        if (points.Count == 0)
            throw DrawingErrors.Bad();
        SmartArtObject.Try(() => diagram.Change(d =>
        {
            foreach (var id in points)
            {
                if (d.Points.Find(id) is { } point)
                    d.Delete(point);
            }
        }));
    }

    async ValueTask SelectAsync()
    {
        _ = Shapes;
        if (Sheet.Ground != Excel.ActiveSheet)
            throw ExcelErrors.Failed("Select method of Shape class failed");
        await Excel.LeaveObjectAsync();
        Excel.SelectedObject = this;
    }

    public override VbaType Type => isRange ? Ranged : parent is DiagramItemsObject ? Item : Described;

    public override VbaObject? Parent => parent;
}

/// <summary>GroupShapes of a SmartArt diagram: all shapes it is drawn with, from the hindmost on. Excel gives none where there is a single one (measured); here it is given.</summary>
sealed class DiagramItemsObject(SmartArtObject smart) : SheetPart(smart.Home)
{
    public static readonly VbaType Described = VbaType.Of<DiagramItemsObject>("GroupShapes", t =>
    {
        t.Collection("Shape", o => o.Shapes.Count, (o, index) => new DiagramShapeObject(o, o.Smart, [o.Find(index)]));
        t.Get("Range(Index) As ShapeRange", (o, a) => new DiagramShapeObject(o, o.Smart, a[0].AsArray is { } several ? [.. Enumerable.Range(0, several.Length).Select(i => o.Find(several.ElementAt(i))).Distinct()] : [o.Find(a[0])], true));
        t.Inherits(Shared);
    });

    SmartArtObject Smart => smart;

    IReadOnlyList<XElement> Shapes => [.. smart.Diagram.Held.AllShapes];

    XElement Find(VbaValue index) => Shapes is var all && ArgumentReading.Place(index, all.Count) is >= 0 and var at ? all[at] : throw ExcelErrors.Failed();

    public override VbaType Type => Described;

    public override VbaObject? Parent => new ShapeObject(smart.Drawing);
}

/// <summary>Adjustments and ShapeNodes of a shape in a diagram: how many proportions its outline has, whose numbers macros learn as little as the points of the outline (measured).</summary>
sealed class DiagramOutlineObject(DiagramShapeObject shape, bool isAdjusted) : BookPart(shape.Book)
{
    public static readonly VbaType Adjusted = VbaType.Of<DiagramOutlineObject>("Adjustments", t =>
    {
        t.Get("Count As Long", o => o.Shape.Proportions);
        t.Property("Item(Index As Long) As Single", (_, _) => throw DrawingErrors.Failed(), (_, _, _) => throw ExcelErrors.Invalid());
        t.Default("Item");
        t.Inherits(Shared);
    }), Nodes = VbaType.Of<DiagramOutlineObject>("ShapeNodes", t =>
    {
        t.Get("Count As Long", _ => 0);
        t.Method("Item(Index) As ShapeNode", (_, _) => throw DrawingErrors.Bad());
        t.Default("Item");
        t.Each(_ => []);
        t.Fails("Delete, Insert, SetEditingType, SetPosition, SetSegmentType", DrawingErrors.Bad);
        t.Inherits(Shared);
    });

    DiagramShapeObject Shape => shape;

    public override VbaType Type => isAdjusted ? Adjusted : Nodes;

    public override VbaObject? Parent => shape;
}
