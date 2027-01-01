using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pptx;

/// <summary>
/// What a shape is drawn with, worked out through its placeholders and the theme as the renderer does it, for those who say it in
/// another format: its box on the page before it is turned (EMU), the turn about its middle clockwise in degrees, whether it is mirrored
/// left to right before that (a shape mirrored top to bottom is one mirrored left to right and turned by half), geometry, paint and effects.
/// </summary>
sealed record ShapeLook(List<PartElement> Chain, (double X, double Y, double W, double H) Box, double Turn, bool Mirrored, GeometryDefinition Definition, List<Guide> Adjustments,
    Fill Fill, Outline? Outline, XElement? Effects)
{
    /// <summary>The preset's name, where the shape has one.</summary>
    public string? Preset { get; init; }

    /// <summary>The element that lists its effects, whatever their kind, and its scene and body, where it stands in one.</summary>
    public XElement? Scene { get; init; }
    public XElement? Solid { get; init; }
    public XElement? Style { get; init; }

    /// <summary>The shape's geometry at its size, in CSS pixels.</summary>
    public EvaluatedGeometry Drawn => drawn ??= GeometryEvaluator.Evaluate(Definition, Box.W, Box.H, Adjustments);
    EvaluatedGeometry? drawn;
}

public sealed partial class SlideRenderer
{
    /// <summary>Where the shapes stand that are in no group.</summary>
    internal static Placement OnPage => Placement.Root;

    /// <summary>The shapes a page shows, from back to front: those not hidden, prompts of masters and layouts among them.</summary>
    internal static IEnumerable<XElement> Shapes(XDocument page) => Tree(page)?.Elements().Where(e => e.Name.LocalName is "sp" or "cxnSp" or "pic" or "grpSp" or "graphicFrame" or "contentPart") ?? [];

    /// <summary>The shapes of a group.</summary>
    internal static IEnumerable<XElement> Members(XElement group) => group.Elements().Where(e => e.Name.LocalName is "sp" or "cxnSp" or "pic" or "grpSp" or "graphicFrame" or "contentPart");

    /// <summary>What a picture shows: its image with what is cut off it, how it is recolored and how it lies in its box; null for none.</summary>
    internal Drawing.PictureFill? PictureOf(XElement picture, string part) => PictureFill(picture, part, 0, null) as Drawing.PictureFill;

    /// <summary>Whether a shape is there and not to be seen.</summary>
    internal static bool Unseen(XElement shape) => IsHidden(shape);

    /// <summary>Whether a shape holds no text at all.</summary>
    internal static bool Empty(XElement shape) => !shape.Descendants().Any(e => e.Name == Ns.A + "t" && e.Value.Length > 0 || e.Name == Ns.A + "fld" || e.Name == Equations.Equation.A14 + "m");

    /// <summary>The slide it draws.</summary>
    internal SlideContext Page => slide;

    /// <summary>A shape's name, number and description (p:cNvPr).</summary>
    internal static XElement? Identity(XElement shape) => NonVisual(shape);

    /// <summary>Where the shapes of a group stand; the group's own place where it says none.</summary>
    internal Placement Inside(XElement group, string part, Placement placement)
    {
        var spPr = group.Element(Ns.P + "grpSpPr");
        if (spPr?.Element(Ns.A + "xfrm") is not { } xfrm || xfrm.Element(Ns.A + "ext") == null)
            return placement;
        var (x, y, w, h, rotation, flipH, flipV) = ReadTransform(xfrm);
        var (bx, by, bw, bh) = placement.Map(x, y, w, h, rotation);
        var chOff = xfrm.Element(Ns.A + "chOff");
        var chExt = xfrm.Element(Ns.A + "chExt");
        var chW = chExt.Long("cx") ?? w;
        var chH = chExt.Long("cy") ?? h;

        var (cx, cy) = (bx + bw / 2, by + bh / 2);
        var rotFlip = Matrix.Translate(cx, cy).Then(Matrix.Rotate(rotation)).Then(Matrix.Scale(flipH ? -1 : 1, flipV ? -1 : 1)).Then(Matrix.Translate(-cx, -cy));

        var groupFill = FillReader.FindFill(spPr) is { } f ? FillReader.Read(f, slide.Colors, slide.Images(part), slide.ImageSizes(part)) : null;
        if (groupFill is GroupFill)
            groupFill = placement.GroupFill;

        return new Placement(
            placement.Transform.Then(rotFlip),
            bx, by,
            chW != 0 ? bw / chW : 1,
            chH != 0 ? bh / chH : 1,
            chOff.Long("x") ?? x,
            chOff.Long("y") ?? y,
            groupFill ?? placement.GroupFill);
    }

    /// <summary>What a shape, connector or picture is drawn with; null for one that has no place.</summary>
    /// <param name="held">Whether what it does not say comes from the placeholders of the layout and master.</param>
    internal ShapeLook? Look(XElement shape, string part, Placement placement, bool held)
    {
        var chain = Chain(shape, part, held);
        if (chain.Select(s => SpPr(s.Element)?.Element(Ns.A + "xfrm")).FirstOrDefault(x => x?.Element(Ns.A + "ext") != null) is not { } xfrm)
            return null;
        var (x, y, w, h, rotation, flipH, flipV) = ReadTransform(xfrm);
        var (box, turn, mirrored) = Placed(placement, x, y, w, h, rotation, flipH, flipV);
        var (definition, adjustments) = Geometry(chain);
        var style = chain.Select(s => s.Element.Element(Ns.P + "style")).FirstOrDefault(s => s != null);
        var fill = shape.Name.LocalName == "pic" ? ResolveFill(chain, placement.GroupFill)
            : shape.Bool("useBgFill") == true ? new SlideFill(SlideBackground(), slide.Presentation.SlideWidth, slide.Presentation.SlideHeight, default) : ResolveFill(chain, placement.GroupFill);
        var preset = chain.Select(s => SpPr(s.Element)).Where(p => p != null).Select(p => (Preset: p!.Element(Ns.A + "prstGeom"), Custom: p.Element(Ns.A + "custGeom")))
            .FirstOrDefault(p => p.Preset != null || p.Custom != null).Preset;
        return new ShapeLook(chain, box, turn, mirrored, definition, [.. adjustments], fill, ResolveOutline(chain), Effects(chain, style))
        {
            Preset = preset.Str("prst"), Scene = Scene3D(chain, style), Solid = Shape3D(chain, style), Style = style,
        };
    }

    /// <summary>A box of a placement as it lies on the page: its size and middle, the turn about that, and whether it is mirrored.</summary>
    internal static ((double X, double Y, double W, double H) Box, double Turn, bool Mirrored) Placed(Placement placement, double x, double y, double w, double h, double rotation, bool flipH, bool flipV)
    {
        var (bx, by, bw, bh) = placement.Map(x, y, w, h, rotation);
        var matrix = placement.Transform.Then(LocalMatrix(bx, by, bw, bh, rotation, flipH, flipV));
        var (cx, cy) = matrix.Map((bw / 2, bh / 2));
        var mirrored = matrix.A * matrix.D - matrix.B * matrix.C < 0;
        var turn = (mirrored ? Math.Atan2(-matrix.B, -matrix.A) : Math.Atan2(matrix.B, matrix.A)) * 180 / Math.PI;
        turn = Math.Round((turn % 360 + 360) % 360, 6);
        return ((cx - bw / 2, cy - bh / 2, bw, bh), turn == 360 ? 0 : turn, mirrored);
    }

    /// <summary>The place of a frame (a table's, a chart's, an object's), which is neither turned nor mirrored but by its groups.</summary>
    internal static ((double X, double Y, double W, double H) Box, double Turn, bool Mirrored)? FramePlace(XElement frame, Placement placement)
    {
        if (frame.Element(Ns.P + "xfrm") is not { } xfrm || xfrm.Element(Ns.A + "ext") == null)
            return null;
        var (x, y, w, h, rotation, flipH, flipV) = ReadTransform(xfrm);
        return Placed(placement, x, y, w, h, rotation, flipH, flipV);
    }

    /// <summary>The text of a shape with all it stands on; null for one without a text.</summary>
    internal TextRenderer.Looks? TextOf(ShapeLook look, bool held)
    {
        var chain = look.Chain;
        if (chain[0].Element.Element(Ns.P + "txBody") == null)
            return null;
        var placeholder = held && chain.Count > 1 && chain[1].Part == slide.LayoutPart ? Placeholders.Ph(chain[1].Element) : Placeholders.Ph(chain[0].Element);
        return text.LooksOf(new TextChain
        {
            Shapes = chain, StyleKind = placeholder == null ? "other" : Placeholders.TextStyle(Placeholders.Type(placeholder)), FontRef = look.Style?.Element(Ns.A + "fontRef"),
            Defaults = textDefaults,
        });
    }

    /// <summary>The text of a shape of the slide or of a cell of a table with all it stands on, whether it has a place or not; null for one without a text.</summary>
    internal TextRenderer.Looks? TextOf(XElement holder, string part)
    {
        if (holder.Name.LocalName == "tc")
            return Tables.Look(holder.Ancestors(Ns.A + "tbl").First())?.Cells.FirstOrDefault(c => c.Element == holder)?.Text;
        var chain = Chain(holder, part, true);
        if (chain[0].Element.Element(Ns.P + "txBody") == null)
            return null;
        var placeholder = chain.Count > 1 && chain[1].Part == slide.LayoutPart ? Placeholders.Ph(chain[1].Element) : Placeholders.Ph(chain[0].Element);
        return text.LooksOf(new TextChain
        {
            Shapes = chain, StyleKind = placeholder == null ? "other" : Placeholders.TextStyle(Placeholders.Type(placeholder)),
            FontRef = chain.Select(s => s.Element.Element(Ns.P + "style")).FirstOrDefault(s => s != null)?.Element(Ns.A + "fontRef"), Defaults = textDefaults,
        });
    }

    /// <summary>
    /// What a shape of any kind looks like, as a metafile, and the box round it on the page (EMU); null where nothing is drawn.
    /// </summary>
    internal (byte[] Picture, (double X, double Y, double W, double H) Box)? Photograph(XElement shape, string part, Placement placement)
    {
        if ((shape.Element(P14 + "xfrm") ?? shape.Element(Ns.P + "xfrm") ?? SpPr(shape)?.Element(Ns.A + "xfrm")) is not { } xfrm || xfrm.Element(Ns.A + "ext") == null)
            return null;
        var items = new List<SceneItem>();
        RenderTree(new XElement("tree", shape), part, items, placement, isSlide: true);
        if (items.Count == 0)
            return null;
        var (x, y, w, h, rotation, flipH, flipV) = ReadTransform(xfrm);
        var (box, turn, _) = Placed(placement, x, y, w, h, rotation, flipH, flipV);
        var (sin, cos) = Math.SinCos(turn * Math.PI / 180);
        // Strokes of a pen reach over the box of the points they follow.
        var reach = shape.Name.LocalName == "contentPart" && slide.Presentation.Package.Relationship(part, shape.Attribute(Ns.R + "id")?.Value ?? "") is { External: false } ink && slide.Presentation.Package.Exists(ink.Target)
            ? Units.EmuPerPixel * Ink.Reach(slide.Presentation.Load(ink.Target)) : 0;
        box = (box.X - reach, box.Y - reach, box.W + 2 * reach, box.H + 2 * reach);
        var (wide, high) = (Math.Max(Units.EmuPerPoint, Math.Abs(box.W * cos) + Math.Abs(box.H * sin)), Math.Max(Units.EmuPerPoint, Math.Abs(box.W * sin) + Math.Abs(box.H * cos)));
        var (left, top) = (box.X + (box.W - wide) / 2, box.Y + (box.H - high) / 2);
        return (Metafiles.MetafileWriter.Write([new TransformItem(Matrix.Translate(-Units.ToPx(left), -Units.ToPx(top)), items)], wide / Units.EmuPerPoint, high / Units.EmuPerPoint), (left, top, wide, high));
    }

    /// <summary>A chart as the inside of an SVG drawing of a size in points.</summary>
    internal string ChartDrawing(string part, double width, double height) => Chart(part).Render(width, height, 0, 0);

    /// <summary>Says a chart of a size in points in another form; null for one that cannot be read, and for the kinds of Office 2016.</summary>
    internal T? Said<T>(string chart, double width, double height, Func<Charts.ChartRenderer.Looks, T?> say) where T : class => Chart(chart).Said(width, height, say);

    /// <summary>Says the shapes that lie on a chart, in places counted from its corner in EMU; the texts in them begin at another size than those of slides.</summary>
    internal T? OnChart<T>(string chart, double width, double height, Func<List<XElement>, string, T> say) where T : class
    {
        if (slide.Presentation.Package.FirstRelationship(chart, "chartUserShapes")?.Target is not { } part || !slide.Presentation.Package.Exists(part))
            return null;
        var outside = textDefaults;
        textDefaults = ElevenPoints();
        try
        {
            return say([.. PlacedOnChart(slide.Presentation.Load(part).Root, (0, 0, width, height)).Elements()], part);
        }
        finally
        {
            textDefaults = outside;
        }
    }

    /// <summary>What fills the page behind its shapes.</summary>
    internal Fill Ground => SlideBackground();

    /// <summary>The text of shapes.</summary>
    internal TextRenderer Text => text;

    /// <summary>The drawing a diagram is kept with, as a group of shapes in the frame's place; null for one without.</summary>
    internal (XElement Group, string Part)? DiagramOf(XElement frame, string part)
    {
        if (frame.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Elements().FirstOrDefault(e => e.Name.LocalName == "relIds") is not { } relIds || frame.Element(Ns.P + "xfrm") is not { } xfrm)
            return null;
        var (x, y, w, h, _, _, _) = ReadTransform(xfrm);
        if (DiagramShapes(relIds, part, w, h) is not var (shapes, drawingPart, dataModel, _, _))
            return null;
        var place = new XElement(Ns.A + "xfrm", new XElement(Ns.A + "off", new XAttribute("x", (long)x), new XAttribute("y", (long)y)), new XElement(Ns.A + "ext", new XAttribute("cx", (long)w), new XAttribute("cy", (long)h)),
            new XElement(Ns.A + "chOff", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(Ns.A + "chExt", new XAttribute("cx", (long)w), new XAttribute("cy", (long)h)));
        return (new XElement(Ns.P + "grpSp", new XElement(Ns.P + "nvGrpSpPr", Identity(frame) is { } name ? new XElement(name) : null, new XElement(Ns.P + "cNvGrpSpPr"), new XElement(Ns.P + "nvPr")), new XElement(Ns.P + "grpSpPr", place),
            DiagramGround(dataModel, w, h, outline: false), shapes.Elements().Where(e => e.Name.LocalName is "sp" or "cxnSp" or "pic" or "grpSp" or "graphicFrame"), DiagramGround(dataModel, w, h, outline: true)), drawingPart);
    }
}
