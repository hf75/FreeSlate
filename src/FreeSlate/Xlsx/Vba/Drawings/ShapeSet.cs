using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// One shape or several of a sheet or in a chart: what Shape and ShapeRange have alike. What is read of several is the same of all, or the value that says they differ; what is set goes to all. A group tells and
/// takes looks for its members (measured: questions/vba/vbaexcel3/05-ranges).
/// </summary>
abstract class ShapeSet(Worksheet sheet) : SheetPart(sheet)
{
    /// <summary>The shapes.</summary>
    /// <exception cref="VbaException">Error 424: one of them was deleted.</exception>
    public abstract IReadOnlyList<SheetDrawing> Drawings { get; }

    protected static SheetDrawing Living(SheetDrawing drawing)
    {
        try
        {
            _ = drawing.Index;
        }
        catch (InvalidOperationException)
        {
            throw ExcelErrors.Deleted();
        }
        return drawing.Home.IsCut(drawing) ? throw ExcelErrors.Deleted() : drawing;
    }

    /// <summary>The shape, where there is one: several have no name, number and place in the order in common (measured).</summary>
    public SheetDrawing One => Drawings is [var one] ? one : throw DrawingErrors.Denied();

    /// <summary>The first shape, for the parts of which macros see one only.</summary>
    SheetDrawing First => Drawings is [var first, ..] ? first : throw DrawingErrors.Bad();

    /// <summary>The shapes with looks of their own: the members in the place of a group.</summary>
    static IEnumerable<SheetDrawing> Leaves(IEnumerable<SheetDrawing> drawings) => drawings.SelectMany(d => d.Kind == DrawingKind.Group ? d.AllMembers : [d]);

    protected LookPlaces Looks => new(Origin, _ => [.. Leaves(Drawings).Select(ShapeObject.PlaceOf)]);

    IReadOnlyList<DrawingText> Texts => [.. Leaves(Drawings).Where(d => d.HasWords).Select(d => d.Words)];

    protected VbaValue Told(Func<SheetDrawing, VbaValue> read, VbaValue mixed) => LookPart.Common(Drawings, read, mixed);

    VbaValue Number(Func<SheetDrawing, double> read) => Told(d => (float)read(d), LookPart.MixedNumber);

    VbaValue Choice(Func<SheetDrawing, int> read) => Told(d => read(d), LookPart.MixedChoice);

    VbaValue Tri(Func<SheetDrawing, bool> read) => Told(d => read(d) ? -1 : 0, LookPart.MixedChoice);

    void Each(Action<SheetDrawing> change)
    {
        foreach (var drawing in Drawings)
            change(drawing);
    }

    /// <summary>Describes the members a shape and a range of shapes have alike.</summary>
    protected static void Describe<T>(VbaTypeBuilder<T> t) where T : ShapeSet
    {
        // What it is.
        t.Property("Name As String", o => ShapeNames.Told(o.One), (o, value) =>
        {
            var name = value.ToText() is { Length: > 0 } given ? given : throw DrawingErrors.Bad();
            ShapeObject.Rename(o.Excel, o.One, name);
        });
        t.Get("ID As Long", o => o.One.Number);
        t.Get("Type As MsoShapeType", o => o.Choice(ShapeObject.TypeOf));
        t.Property("AutoShapeType As MsoAutoShapeType", o => o.Choice(ShapeObject.KindOf), (o, value) =>
        {
            var kind = ShapeKinds.Of(value.ToInt32()) ?? throw DrawingErrors.Bad();
            o.Each(d => ShapeObject.Reshape(d, kind.Preset));
        });
        t.Get("Connector As MsoTriState", o => o.Tri(d => d.Kind == DrawingKind.Connector));
        t.Get("ConnectionSiteCount As Long", o => ShapeObject.SitesOf(o.One));
        t.Get("Child As MsoTriState", o => o.Tri(d => d.Parent != null));
        t.Get("ParentGroup As Shape", o => o.First.Parent is { } group ? new ShapeObject(group) : throw ExcelErrors.Failed());
        t.Get("GroupItems As GroupShapes", o => o.One switch
        {
            { Kind: DrawingKind.Group } group => new GroupShapesObject(group),
            { Kind: DrawingKind.SmartArt } diagram => new DiagramItemsObject(new SmartArtObject(diagram)),
            _ => throw ExcelErrors.Failed(),
        });
        t.Property("AlternativeText As String", o => o.Told(d => d.Description, ""), (o, value) => o.Each(d => d.Description = value.ToText()));
        t.Property("Title As String", o => o.Told(d => d.Title, ""), (o, value) => o.Each(d => d.Title = value.ToText()));
        t.Property("Decorative As MsoTriState", o => o.Tri(d => d.Decorative), (o, value) =>
        {
            var on = LookPart.Flag(value);
            o.Each(d => d.Decorative = on);
        });

        // Where it lies: numbers below zero are zero, and members that keep the relation of width and height change both.
        t.Property("Left As Single", o => o.Number(d => d.Left), (o, value) => o.Each(d => ShapeObject.Put(d, value.ToDouble(), d.Top, d.Width, d.Height)));
        t.Property("Top As Single", o => o.Number(d => d.Top), (o, value) => o.Each(d => ShapeObject.Put(d, d.Left, value.ToDouble(), d.Width, d.Height)));
        t.Property("Width As Single", o => o.Number(d => d.Width), (o, value) => o.Each(d => ShapeObject.Widen(d, Math.Max(0, value.ToDouble()))));
        t.Property("Height As Single", o => o.Number(d => d.Height), (o, value) => o.Each(d => ShapeObject.Raise(d, Math.Max(0, value.ToDouble()))));
        t.Method("IncrementLeft(Increment As Single)", (o, a) => o.Each(d => ShapeObject.Put(d, d.Left + a[0].ToDouble(), d.Top, d.Width, d.Height)));
        t.Method("IncrementTop(Increment As Single)", (o, a) => o.Each(d => ShapeObject.Put(d, d.Left, d.Top + a[0].ToDouble(), d.Width, d.Height)));
        t.Method("ScaleWidth(Factor As Single, RelativeToOriginalSize As MsoTriState, [Scale])", (o, a) => o.Scale(a, true));
        t.Method("ScaleHeight(Factor As Single, RelativeToOriginalSize As MsoTriState, [Scale])", (o, a) => o.Scale(a, false));
        t.Property("LockAspectRatio As MsoTriState", o => o.Tri(d => d.KeepsRatio), (o, value) =>
        {
            var on = LookPart.Flag(value);
            o.Each(d => d.KeepsRatio = on);
        });
        t.Property("Rotation As Single", o => o.Number(d => d.Rotation), (o, value) => o.Each(d => ShapeObject.Turn(d, value.ToDouble())));
        t.Method("IncrementRotation(Increment As Single)", (o, a) => o.Each(d => ShapeObject.Turn(d, d.Rotation + a[0].ToDouble())));
        t.Get("HorizontalFlip As MsoTriState", o => o.Tri(d => d.Flipped.Across));
        t.Get("VerticalFlip As MsoTriState", o => o.Tri(d => d.Flipped.Down));
        t.Method("Flip(FlipCmd As MsoFlipCmd)", (o, a) =>
        {
            var down = a[0].ToInt32() switch { 0 => false, 1 => true, _ => throw DrawingErrors.Bad() };
            o.Each(d => ShapeObject.Turnable(d).Mirror(down));
        });
        t.Get("ZOrderPosition As Long", o => ShapeObject.PlaceInOrder(o.One));
        t.Method("ZOrder(ZOrderCmd As MsoZOrderCmd)", (o, a) =>
        {
            // The two commands for texts are Word's: nothing changes here (measured).
            var command = a[0].ToInt32() is >= 0 and <= 5 and var number ? number : throw DrawingErrors.Bad();
            foreach (var drawing in command == 1 ? o.Drawings.Reverse() : o.Drawings)
            {
                if (command == 0)
                    drawing.BringToFront();
                else if (command == 1)
                    drawing.SendToBack();
                else if (command is 2 or 3)
                    drawing.Step(command == 2);
            }
        });
        t.Property("Visible As MsoTriState", o => o.Tri(d => !d.Hidden), (o, value) =>
        {
            var state = value.Kind == VbaKind.Boolean ? value.ToBoolean() ? -1 : 0 : value.ToInt32();
            o.Each(d => d.Hidden = state == -3 ? !d.Hidden : state == 0);
        });

        // What it looks like.
        t.Get("Fill As FillFormat", o => new FillObject(o, o.Looks));
        t.Get("Line As LineFormat", o => new LineObject(o, o.Looks, Leaves(o.Drawings).Any(d => d.HasEnds)));
        t.Get("Shadow As ShadowFormat", o => new ShadowObject(o, o.Looks));
        t.Get("Glow As GlowFormat", o => new GlowObject(o, o.Looks));
        t.Get("SoftEdge As SoftEdgeFormat", o => new SoftEdgeObject(o, o.Looks));
        t.Get("Reflection As ReflectionFormat", o => new ReflectionObject(o, o.Looks));
        t.Get("ThreeD As ThreeDFormat", o => new DepthObject(o, o.Looks));
        t.Property("ShapeStyle As MsoShapeStyleIndex", o => o.Choice(d => d.StyleNumber), (o, value) =>
        {
            var number = value.ToInt32();
            if (number is < 1 or > ShapeStyles.ShapeCount and < ShapeStyles.FirstLine || number >= ShapeStyles.FirstLine + ShapeStyles.LineCount)
                throw DrawingErrors.Bad();
            foreach (var drawing in Leaves(o.Drawings).Where(d => d.Kind != DrawingKind.SmartArt))
                drawing.StyleNumber = number;
        });
        t.Property("BackgroundStyle As MsoBackgroundStyleIndex", _ => 0, (o, value) =>
        {
            var number = value.ToInt32() is >= 1 and <= ShapeStyles.BackgroundCount and var given ? given : throw DrawingErrors.Bad();
            foreach (var drawing in Leaves(o.Drawings).Where(d => d.Kind != DrawingKind.SmartArt))
                drawing.ApplyBackground(number);
        });
        t.Get("GraphicStyle As MsoGraphicStyleIndex", _ => 0);
        t.Let("GraphicStyle As MsoGraphicStyleIndex", (_, _) => throw ExcelErrors.NotDone("the styles of graphics"));
        t.Property("BlackWhiteMode As MsoBlackWhiteMode", o => o.Choice(d => d.ColorlessWay), (o, value) =>
        {
            var way = value.ToInt32() is >= 1 and var number && number < SheetDrawing.Colorless.Length ? number : throw DrawingErrors.Bad();
            foreach (var drawing in o.Drawings.Where(d => d.Kind != DrawingKind.SmartArt))
                drawing.ColorlessWay = way;
        });
        // A diagram has no look of its own that another object could take, and takes none (measured).
        t.Method("PickUp", o => o.Excel.PickedUp = o.First is { Kind: not DrawingKind.SmartArt } one ? one.Model : throw DrawingErrors.Bad());
        t.Method("Apply", o =>
        {
            var all = Leaves(o.Drawings).ToList();
            var look = all.Exists(d => d.Kind == DrawingKind.SmartArt) ? throw DrawingErrors.Bad() : o.Excel.PickedUp ?? throw DrawingErrors.Failed();
            foreach (var drawing in all)
                drawing.TakeLook(look);
        });
        t.Method("SetShapesDefaultProperties", o =>
        {
            if (o.Drawings is not [{ } one] || one.Kind is not (DrawingKind.Shape or DrawingKind.Connector or DrawingKind.Control))
                throw DrawingErrors.Bad();
            // Buttons and the like do not say no, but nothing comes of it (measured).
            if (one.Kind != DrawingKind.Control)
                one.SetAsDefault();
        });

        // Its text and its outline.
        t.Get("TextFrame As TextFrame", o => new TextFrameObject(o, o.Book, () => o.Texts) { Kind = o.Drawings.Any(d => d.Kind == DrawingKind.SmartArt) ? TextFrameObject.OfDiagram : null });
        t.Get("TextFrame2 As TextFrame2", o => new TextFrame2Object(o, o.Book, () => o.Texts));
        t.Get("TextEffect As TextEffectFormat", o => Leaves(o.Drawings).All(d => d.Kind == DrawingKind.Shape) ? new TextEffectObject(o, () => o.Texts) : throw DrawingErrors.Bad());
        t.Get("Adjustments As Adjustments", o => new AdjustmentsObject(o));
        t.Get("Nodes As ShapeNodes", o => new ShapeNodesObject(o, o.First));
        t.Get("Vertices", o => ShapeObject.VerticesOf(o.First));
        t.Get("Callout As CalloutFormat", o => new CalloutObject(o));
        t.Get("ConnectorFormat As ConnectorFormat", o => new ConnectorObject(o));
        t.Get("PictureFormat As PictureFormat", o => new PictureFormatObject(o));
        t.Method("RerouteConnections", o => o.Each(ConnectorObject.RerouteAll));

        // What else it may be.
        t.Get("HasChart As MsoTriState", o => o.Tri(d => d.Kind == DrawingKind.Chart));
        t.Get("Chart As Chart", o => ShapeObject.ChartOf(o.One) ?? throw DrawingErrors.Bad());
        t.Refused("HasDiagram, HasDiagramNode, Diagram, DiagramNode, CanvasItems, CanvasCropLeft, CanvasCropTop, CanvasCropRight, CanvasCropBottom", "is of diagrams and canvases of old, which Excel has no longer");
        t.Get("Model3D As Model3DFormat", o => new Model3DObject(o));

        // What becomes of it.
        t.Method("Delete", o =>
        {
            foreach (var drawing in o.Drawings.ToList())
            {
                try
                {
                    ShapeObject.Delete(o.Excel, drawing);
                }
                // A protected sheet keeps its diagrams with an error of their own (measured).
                catch (InvalidOperationException) when (drawing.Kind == DrawingKind.SmartArt)
                {
                    throw DrawingErrors.Bad();
                }
            }
        });
        t.Method("Select([Replace])", async (o, a) => await o.Excel.SelectDrawingsAsync(o.Sheet, o.Drawings, a.Flag(0, true)));
        t.Method("Ungroup As ShapeRange", o =>
        {
            if (o.Drawings.Any(d => d.Kind != DrawingKind.Group))
                throw DrawingErrors.Denied();
            var members = o.Drawings.SelectMany(d => d.Ungroup()).ToList();
            o.Excel.Forget(o.OriginSheet);
            return new ShapeRangeObject(o.Sheet, members);
        });
    }

    void Scale(VbaArguments a, bool across)
    {
        var factor = a[0].ToDouble();
        var original = LookPart.Flag(a[1]);
        var from = a.Whole(2, 0) is >= 0 and <= 2 and var given ? given : throw DrawingErrors.Bad();
        if (factor < 0)
            throw DrawingErrors.Bad();
        Each(drawing =>
        {
            var (left, top, width, height) = (drawing.Left, drawing.Top, drawing.Width, drawing.Height);
            var size = original ? ShapeObject.OriginalSize(drawing) ?? throw DrawingErrors.Bad() : (width, height);
            var (w, h) = across ? (size.Item1 * factor, height) : (width, size.Item2 * factor);
            // Measured from its own size a picture that keeps its proportions gets both sides from there.
            if (drawing.KeepsRatio && original)
                (w, h) = (size.Item1 * factor, size.Item2 * factor);
            else if (drawing.KeepsRatio)
                (w, h) = across ? (w, width > 0 ? height * w / width : height) : (height > 0 ? width * h / height : width, h);
            var part = from / 2.0;
            ShapeObject.Put(drawing, left + (width - w) * (across || drawing.KeepsRatio ? part : 0), top + (height - h) * (!across || drawing.KeepsRatio ? part : 0), w, h);
        });
    }
}
