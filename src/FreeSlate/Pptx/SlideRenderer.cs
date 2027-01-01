using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pptx;

/// <summary>
/// Renders one slide: background, the master's and layout's non-placeholder shapes, then the slide's shapes.
/// Every shape becomes an absolutely positioned div with one CSS matrix, an SVG for geometry and paint and an
/// HTML layer for text.
/// </summary>
public sealed partial class SlideRenderer(SlideContext slide, SvgPaint paint)
{
    readonly TextRenderer text = new(slide, slide.Presentation.Fonts) { Paint = paint, Pixels = slide.Presentation.Pixels.OfText };

    /// <summary>
    /// The morph transition this slide takes part in (into it or out of it; byObject, byWord, byChar), or null: its
    /// shapes carry their names (data-name), and by words or letters its text is drawn in units.
    /// </summary>
    public string? Morph { get; init; }

    /// <summary>
    /// Shapes (by id) whose text fits itself to them anew as the slide is drawn (see TextRenderer.Refit): those whose text
    /// was just edited; how each fitted is in Fitted.
    /// </summary>
    public IReadOnlySet<uint>? Refitting { get; init; }
    public Dictionary<uint, TextFit> Fitted { get; } = [];

    /// <summary>Whether they shrink as LibreOffice's texts do (see TextRenderer.Finely).</summary>
    public bool RefittingFinely { get; init; }
    internal TableRenderer Tables => tables ??= new TableRenderer(slide, paint, text);
    TableRenderer? tables;

    /// <summary>
    /// Shapes whose text the slide show builds letter by letter or word by word (p:iterate type lt or wd) or animates
    /// in character ranges (p:charRg): their text is drawn character by character.
    /// </summary>
    HashSet<string> Iterated => iterated ??= slide.Slide.Root?.Element(Ns.P + "timing") is { } timing
        ? timing.Descendants(Ns.P + "cTn").Where(c => c.Element(Ns.P + "iterate")?.Attribute("type")?.Value is "lt" or "wd")
            .SelectMany(c => c.Descendants(Ns.P + "spTgt"))
            .Concat(timing.Descendants(Ns.P + "spTgt").Where(t => t.Element(Ns.P + "txEl")?.Element(Ns.P + "charRg") != null))
            .Select(t => t.Attribute("spid")?.Value).OfType<string>().ToHashSet()
        : [];
    HashSet<string>? iterated;

    /// <summary>
    /// Shapes whose fill the slide show turns on (p:set fill.on: color effects on a shape without fill): their
    /// fillable paths are marked (data-fillable) so that the player can fill them.
    /// </summary>
    HashSet<string> FillsTurnedOn => fillsTurnedOn ??= slide.Slide.Root?.Element(Ns.P + "timing") is { } timing
        ? timing.Descendants(Ns.P + "cBhvr").Where(b => b.Element(Ns.P + "attrNameLst")?.Elements(Ns.P + "attrName").Any(a => a.Value.Trim() == "fill.on") == true)
            .Select(b => b.Element(Ns.P + "tgtEl")?.Element(Ns.P + "spTgt")?.Attribute("spid")?.Value).OfType<string>().ToHashSet()
        : [];
    HashSet<string>? fillsTurnedOn;

    /// <summary>The formattings the slide show gives shapes' text (catalog: animation.behaviors), by shape id.</summary>
    Dictionary<string, List<TextOverride>> Restyled => restyled ??= TextVariants.Collect(slide.Slide.Root?.Element(Ns.P + "timing"));
    Dictionary<string, List<TextOverride>>? restyled;

    /// <summary>Maps child coordinates of a group to slide coordinates (EMU); Transform holds rotations and flips.</summary>
    internal readonly record struct Placement(Matrix Transform, double OffX, double OffY, double ScaleX, double ScaleY, double ChildX, double ChildY, Fill? GroupFill)
    {
        public static readonly Placement Root = new(Matrix.Identity, 0, 0, 1, 1, 0, 0, null);

        /// <summary>
        /// A child's box: its center moved with the group, its size scaled; a child turned by 45° to 135° (or 225° to
        /// 315°) lies across the group, its width scaled as the group's height and its height as the width (measured:
        /// LibreOffice's tdf141463_GroupTransform, a child turned by 80° in a group squeezed to two thirds of its height).
        /// </summary>
        public (double X, double Y, double W, double H) Map(double x, double y, double w, double h, double rotation = 0)
        {
            var turn = (rotation % 180 + 180) % 180;
            var (sw, sh) = turn is >= 45 and < 135 ? (ScaleY, ScaleX) : (ScaleX, ScaleY);
            var (cx, cy) = (OffX + (x + w / 2 - ChildX) * ScaleX, OffY + (y + h / 2 - ChildY) * ScaleY);
            return (cx - w * sw / 2, cy - h * sh / 2, w * sw, h * sh);
        }

        /// <summary>The slide transform of the element the shapes are drawn into (a SmartArt frame); null for the slide.</summary>
        public Matrix? Container { get; init; }

        /// <summary>A shape transform <paramref name="local"/> in this placement as a slide transform.</summary>
        public Matrix OnSlide(Matrix local) => Container is { } container ? container.Then(local) : local;

        /// <summary>
        /// The 3D scene the shapes stand in (a SmartArt diagram's): its a:scene3d and its center (EMU, in the shapes'
        /// coordinates); shapes without a scene of their own are turned with its camera about its center.
        /// </summary>
        public (XElement Scene3d, double X, double Y)? Scene { get; init; }
    }

    /// <summary>
    /// The slide as a section element, its pictures' tokens written as their data URIs (see Rendering.Pictures);
    /// <paramref name="attributes"/> and <paramref name="appendix"/> (notes) are added as given.
    /// </summary>
    public string Render(string attributes = "", string appendix = "")
    {
        var (width, height, items) = Scene();
        var html = new StringBuilder();
        // On device pixels of their own (PixelGrid) the slide is scaled to them.
        var pixels = slide.Presentation.Pixels;
        var scale = pixels.IsCss ? "" : FormattableString.Invariant($";transform:scale({pixels.X:R},{pixels.Y:R});transform-origin:0 0");
        html.Append($"<section class=\"slide\" id=\"slide-{slide.Number}\"{attributes} style=\"width:{Units.Css(width)}px;height:{Units.Css(height)}px{scale}\">");
        HtmlScene.Write(items, html);
        html.Append(appendix).Append("</section>");
        return Rendering.Pictures.Resolved(html.ToString());
    }

    /// <summary>
    /// The slide as it is drawn (catalog: engine.output): its size in CSS pixels and its items from back to front, its
    /// background first, then the master's and the layout's shapes where it shows them, then its own.
    /// </summary>
    public (double Width, double Height, List<SceneItem> Items) Scene()
    {
        var width = Units.ToPx(slide.Presentation.SlideWidth);
        var height = Units.ToPx(slide.Presentation.SlideHeight);
        var items = new List<SceneItem> { Background(width, height) };

        var showMaster = slide.Slide.Root.Bool("showMasterSp") ?? true;
        if (showMaster && (slide.Layout?.Root.Bool("showMasterSp") ?? true) && slide.Master != null)
            RenderTree(Tree(slide.Master), slide.MasterPart!, items, Placement.Root, isSlide: false);
        if (showMaster && slide.Layout != null)
            RenderTree(Tree(slide.Layout), slide.LayoutPart!, items, Placement.Root, isSlide: false);
        RenderTree(Tree(slide.Slide), slide.SlidePart, items, Placement.Root, isSlide: true);

        // ActiveX controls are drawn from their stored pictures (catalog: picture.ole).
        foreach (var control in slide.Slide.Root?.Element(Ns.P + "cSld")?.Element(Ns.P + "controls")?.Elements(Ns.P + "control") ?? [])
        {
            if (control.Element(Ns.P + "pic") is { } preview)
            {
                var told = Meet(preview, items, isSlide: true);
                RenderShape(preview, slide.SlidePart, items, Placement.Root, isSlide: true);
                Said(told, preview, slide.SlidePart, items, isSlide: true);
            }
            // PowerPoint 2007 kept the control's picture and place in the slide's VML drawing only (catalog: legacy.vml).
            else if (LegacyDrawing.Find(slide.Presentation, slide.SlidePart, control.Str("spid")) is { Box: { } box } legacy)
                RenderShape(LegacyDrawing.Element(legacy, "0", control.Str("name") ?? "", box), legacy.Part, items, Placement.Root, isSlide: true);
        }
        return (width, height, items);
    }

    static XElement? Tree(XDocument document) => document.Root?.Element(Ns.P + "cSld")?.Element(Ns.P + "spTree");

    /// <summary>
    /// One shape, picture, group or graphic frame in PresentationML names, drawn at its own transform (EMU from the
    /// page's top left): the drawings of Word documents (catalog: drawing.inline, drawing.anchor).
    /// </summary>
    public List<SceneItem> RenderItems(XElement element, string part)
    {
        var items = new List<SceneItem>();
        RenderTree(new XElement(Ns.P + "spTree", element), part, items, Placement.Root, isSlide: true);
        return items;
    }

    /// <summary>What is drawn as HTML or SVG (see MarkupItem), where it is not empty.</summary>
    static void AddMarkup(List<SceneItem> items, string html)
    {
        if (html.Length > 0)
            items.Add(new MarkupItem(html));
    }

    /// <summary>A frame's drawing (a chart's) on a canvas of its box, at least a pixel each way.</summary>
    static BoxItem Framed(double width, double height, Matrix transform, string attributes, string markup) =>
        Framed(width, height, transform, attributes, markup.Length > 0 ? [new MarkupItem(markup)] : []);

    /// <summary>A frame's drawing as items (a table's) on a canvas of its box, at least a pixel each way.</summary>
    static BoxItem Framed(double width, double height, Matrix transform, string attributes, List<SceneItem> drawn) =>
        new((width, height), transform, attributes, [new SvgItem(Math.Max(width, 1), Math.Max(height, 1), drawn)]);

    void RenderTree(XElement? tree, string part, List<SceneItem> items, Placement placement, bool isSlide)
    {
        foreach (var element in tree?.Elements() ?? [])
        {
            if (IsHidden(element))
                continue;   // catalog: shape.accessibility, hidden="1" shapes are not drawn
            var told = Meet(element, items, isSlide);
            switch (element.Name.LocalName)
            {
                case "sp" or "cxnSp" or "pic":
                    // Placeholders of layouts and masters are prompts and never drawn on slides.
                    if (isSlide || Placeholders.Ph(element) == null)
                        RenderShape(element, part, items, placement, isSlide);
                    break;
                case "grpSp":
                    RenderGroup(element, part, items, placement, isSlide);
                    break;
                case "graphicFrame":
                    if (isSlide || Placeholders.Ph(element) == null)
                        RenderGraphicFrame(element, part, items, placement, isSlide);
                    break;
                case "contentPart":
                    RenderContentPart(element, part, items, placement, isSlide);
                    break;
            }
            Said(told, element, part, items, isSlide);
        }
    }

    /// <summary>
    /// The shape and, for slide placeholders, the layout and master placeholders it inherits from. A slide
    /// placeholder the layout has no placeholder for inherits from no placeholder at all, not even the master's
    /// of its type (measured: dt and sldNum with an idx the layout lacks take neither position nor the master
    /// placeholders' 12 pt, color and alignment, only the master's text style of their type), unless its idx is
    /// 4294967295 (none): then it inherits from the master's placeholder of its type.
    /// </summary>
    List<PartElement> Chain(XElement shape, string part, bool isSlide)
    {
        var chain = new List<PartElement> { new(shape, part) };
        if (!isSlide || Placeholders.Ph(shape) is not { } ph)
            return chain;
        if (slide.Layout != null)
        {
            if (Placeholders.InLayout(slide.Layout, ph) is { } layoutShape)
            {
                chain.Add(new PartElement(layoutShape, slide.LayoutPart!));
                ph = Placeholders.Ph(layoutShape)!;
            }
            else if (!Placeholders.Unindexed(ph))
                return chain;
        }
        if (Placeholders.InMaster(slide.Master, ph) is { } masterShape)
            chain.Add(new PartElement(masterShape, slide.MasterPart!));
        return chain;
    }

    static XElement? SpPr(XElement shape) => shape.Element(Ns.P + "spPr");

    void RenderShape(XElement shape, string part, List<SceneItem> items, Placement placement, bool isSlide)
    {
        // The markup of a 3D body, which stays as it is drawn (its backdrop's shadow takes the text in later).
        var html = new StringBuilder();
        var chain = Chain(shape, part, isSlide);
        var xfrm = chain.Select(s => SpPr(s.Element)?.Element(Ns.A + "xfrm")).FirstOrDefault(x => x?.Element(Ns.A + "ext") != null);
        if (xfrm == null)
            return;

        var (x, y, w, h, rotation, flipH, flipV) = ReadTransform(xfrm);
        var (bx, by, bw, bh) = placement.Map(x, y, w, h, rotation);
        var matrix = placement.Transform.Then(LocalMatrix(bx, by, bw, bh, rotation, flipH, flipV));

        var (definition, adjustments) = Geometry(chain);
        var geometry = GeometryEvaluator.Evaluate(definition, bw, bh, adjustments);
        // A sketched outline (catalog: shape.sketched) is saved as its hand-drawn paths; the text keeps the text
        // rectangle of the original geometry, which the sketch properties hold.
        if (SketchedGeometry(chain) is var (original, originalAdjustments))
        {
            var text = GeometryEvaluator.Evaluate(original, bw, bh, originalAdjustments);
            geometry = geometry with { TextLeft = text.TextLeft, TextTop = text.TextTop, TextRight = text.TextRight, TextBottom = text.TextBottom };
        }
        // The text's own turn within the shape (SmartArt text rectangles), about the text rectangle's center.
        var (textTurn, textCenter) = (0.0, (X: 0.0, Y: 0.0));
        if (shape.Element(Ns.P + "txXfrm") is { } txXfrm && txXfrm.Element(Ns.A + "ext") != null)
        {
            // SmartArt shapes carry their own text rectangle: placed like the shape (its center where it stands, in
            // the same coordinates), turned by the shape's rotation and its own, which PowerPoint uses to keep the
            // text of turned shapes upright (measured: rot 90° with a text rot of −90°).
            var (tx, ty, tw, th, turn, _, _) = ReadTransform(txXfrm);
            var (tbx, tby, tbw, tbh) = placement.Map(tx, ty, tw, th);
            var (dx, dy) = (tbx + tbw / 2 - (bx + bw / 2), tby + tbh / 2 - (by + bh / 2));
            var angle = -rotation * Math.PI / 180;
            var (lx, ly) = (dx * Math.Cos(angle) - dy * Math.Sin(angle), dx * Math.Sin(angle) + dy * Math.Cos(angle));
            if (flipH)
                lx = -lx;
            if (flipV)
                ly = -ly;
            var (cx, cy) = (Units.ToPx(bw / 2 + lx), Units.ToPx(bh / 2 + ly));
            var (halfWidth, halfHeight) = (Units.ToPx(tbw) / 2, Units.ToPx(tbh) / 2);
            geometry = geometry with { TextLeft = cx - halfWidth, TextTop = cy - halfHeight, TextRight = cx + halfWidth, TextBottom = cy + halfHeight };
            (textTurn, textCenter) = (turn, (cx, cy));
        }
        var style = chain.Select(s => s.Element.Element(Ns.P + "style")).FirstOrDefault(s => s != null);

        var fill = shape.Name.LocalName == "pic"
            ? PictureFill(shape, part, Units.ToPx(bw), PictureBox(shape, placement.OnSlide(matrix), bw, bh))
            : ResolveFill(chain, placement.GroupFill);
        // A shape filled with the slide's background shows the part of the background behind it.
        if (shape.Name.LocalName == "sp" && shape.Bool("useBgFill") == true)
        {
            var toShape = ToPx(placement.OnSlide(matrix)).Invert();
            fill = new SlideFill(SlideBackground(), Units.ToPx(slide.Presentation.SlideWidth), Units.ToPx(slide.Presentation.SlideHeight),
                (toShape.A, toShape.B, toShape.C, toShape.D, toShape.E, toShape.F));
        }
        // Presets that cannot shade along their outline draw such a gradient as a circle gradient.
        if (fill is GradientFill { Path: "shape" } alongOutline && !definition.ShadeShape)
            fill = alongOutline with { Path = "circle" };
        var outline = ResolveOutline(chain);
        if (definition.Pointed && outline is { Join: "round" } && !slide.Presentation.OpenDocument)
            outline = outline with { Join = "miter" };
        if (outline is { Visible: true, WidthEmu: <= 0 } && slide.Presentation.OpenPaint)
            outline = outline with { Hair = true };
        var (pw, ph) = (Units.ToPx(bw), Units.ToPx(bh));

        var defs = new StringBuilder();
        var paths = new List<SceneItem>();
        var slideMatrix = placement.OnSlide(matrix);
        var origin = (Units.ToPx(slideMatrix.E), Units.ToPx(slideMatrix.F));
        var place = default(FramePlace).Of(ToPx(slideMatrix)) is { } whole ? whole with { Boxed = slide.Presentation.Word || slide.Presentation.OpenDocument ? 0 : slide.Presentation.Pixels.Text } : default;
        if (place.Boxed > 0 && fill is PictureFill { Tiling: null, Placed: false } stretched)
            fill = stretched with { Boxed = true };
        var scene3d = Scene3D(chain, style);
        var camera = Camera.Read(scene3d);
        // A diagram's 3D scene turns the shape with the diagram's camera about the diagram's center, lit by the
        // shape's own light rig if it has one (catalog: smartart.styles).
        if (placement.Scene is { } diagramScene && camera is null or { Flat: true })
        {
            var light = scene3d?.Element(Ns.A + "lightRig");
            scene3d = light == null ? diagramScene.Scene3d : new XElement(Ns.A + "scene3d", diagramScene.Scene3d.Element(Ns.A + "camera"), light);
            camera = Camera.Read(scene3d)! with { Pivot = (Units.ToPx(diagramScene.X - bx - bw / 2), Units.ToPx(diagramScene.Y - by - bh / 2)) };
        }
        if (camera != null)
            camera = camera with { Size = (pw, ph) };
        // In a 3D scene two-color gradients run differently (GradientFill.Lit) but in the PDF files of Word and PowerPoint, and
        // pictures are images, not patterns, which PDF files cannot draw in perspective.
        if (camera != null)
            fill = fill switch { GradientFill gradient => gradient with { Lit = !slide.Presentation.Word }, Drawing.PictureFill picture => picture with { Direct = true }, _ => fill };
        var shape3d = camera != null ? Shape3D(chain, style) : null;
        // A flat shape that stands before its plane or behind it is no flat one for a perspective camera, which draws it larger or smaller.
        if (camera != null && shape3d.Long("z") is { } offset)
            camera = camera with { Offset = Units.ToPx(offset) };
        // How opaque a fill is that lets something through. A clear material has an opacity of its own instead; only the shadow is as
        // weak then as the fill would make it (measured).
        var share = camera != null ? Fill.Share(fill) : null;
        var castOpacity = share is { } weak ? $" fill-opacity=\"{Units.Css4(weak)}\"" : "";
        var clear = shape3d?.Str("prstMaterial") is "clear" or "translucentPowder";
        if (clear)
            (fill, share) = (Fill.Opaque(fill), null);
        // The tiles of a pattern lie on the pixels of the slide or the page whatever the shape's turn (PatternFill.ToShape; measured in PowerPoint, Excel and Word), and a
        // gradient that does not turn with the shape keeps the slide's directions through its groups' turns and flips
        // too (GradientFill.Unturn).
        if (!slide.Presentation.Word || paint.Patterns != null || camera == null && (fill is PatternFill { Bits: null } || outline?.Fill is PatternFill { Bits: null }))
        {
            var slideInShape = ToPx(slideMatrix).Invert();
            var (ta, tb, tc, td, _, _) = slideInShape;
            var (pa, pb, pc, pd, pe, pf) = paint.Patterns is { } grid ? slideInShape.Then(grid.Matrix) : slideInShape;
            if (fill is PatternFill pattern)
                fill = pattern with { ToShape = camera != null && !slide.Presentation.Word ? InScene(camera) : (pa, pb, pc, pd, pe, pf), Placed = paint.Patterns != null };
            if (!slide.Presentation.Word && fill is GradientFill { RotateWithShape: false } unturned)
                fill = unturned with { Unturn = (ta, tb, tc, td) };
            if (outline?.Fill is PatternFill linePattern)
                outline = outline with { Fill = linePattern with { ToShape = (pa, pb, pc, pd, pe, pf), Placed = paint.Patterns != null } };
        }
        var (topWidth, topHeight, topProfile) = Bevel3D(shape3d?.Element(Ns.A + "bevelT"), pw, ph);
        var beveled = topWidth > 0;
        var contourWidth = Units.ToPx(shape3d.Long("contourW") ?? 0);
        // The legacyWireframe material draws the body's edges instead of its faces (the text stays).
        var wireframe = shape3d?.Str("prstMaterial") == "legacyWireframe";
        var solidBody = camera is { Flat: false } || camera != null && (beveled || contourWidth > 0.01 || wireframe);
        // Picture borders lie outside the picture (measured: a 6 pt border ends where the picture begins), those of a picture with
        // a body on its edge, as other shapes' do (measured: 15 and 4 pt with a contour, a bevel and both).
        var bordered = !solidBody && shape.Name.LocalName == "pic" && outline is { Visible: true };
        var rectangular = ReferenceEquals(definition, PresetGeometries.Get("rect"));
        // In every other shape too, out of its outline and into its holes; lines of the shape that enclose no part of the picture stay where
        // they are (measured with 15 shapes, turned and not, dashed, compound).
        bool Outset(EvaluatedPath path) => bordered && (rectangular || path is { Stroke: true, Fill: not "none" } && Dashes.Closed(path));
        var outsetBorder = bordered && geometry.Paths.Any(Outset);
        // Not on the slide's pixels where a camera tilts it.
        var axisAligned = camera is null or { Flat: true } && IsAxisAligned(ToPx(matrix));
        // PowerPoint draws outlines in whole pixels (PixelWidth), those of a shape that is not turned on its pixels
        // (OnPixels), their line ends with them; Word's PDF keeps both, and so does LibreOffice's. In a window they are whole pixels of the screen wide.
        var pixelated = !slide.Presentation.Word && !slide.Presentation.OpenDocument;
        double? drawnWidth = outline is not { Visible: true } || outline.Hair ? null : pixelated ? PixelWidth(outline)
            : slide.Presentation.Screen is > 0 and var dots ? Math.Max(1, Math.Round(Units.ToPx(outline.WidthEmu) * dots)) / dots : null;
        var device = slide.Presentation.Pixels;
        // A connector keeps its size on them, any other shape is laid out in the box of whole pixels it takes there.
        var connector = shape.Name.LocalName == "cxnSp";
        var pixelPaths = axisAligned && pixelated && !connector ? InPixelBox(definition, adjustments, geometry, bw, bh, ToPx(slideMatrix)) : geometry.Paths;
        EvaluatedPath Outlined(EvaluatedPath path, int index) =>
            path.Stroke && !Outset(path) && axisAligned && pixelated && drawnWidth is { } pixels && CompoundLines.Parts(outline!.Compound) == null
                ? OnPixels(pixelPaths[index], ToPx(slideMatrix), pixels, (pw, ph), device, connector) : path;
        // Line ends pull the line back under them in the paths they are given: the ones that are drawn.
        var outlinedPaths = geometry.Paths.Select(Outlined).ToList();
        List<SceneItem> ends = outline is { Visible: true }
            ? LineEnds.Apply(outline, outlinedPaths, paint.Fill(outline.Fill, pw, ph, defs, rotation, origin),
                paint.Stroke(LineEnds.OpenPen(outline), pw, ph, defs, origin, drawnWidth: drawnWidth), drawnWidth)
            : [];
        // A fill overlay blends a second fill over the shape's fill, not its outline (catalog: effect.blur).
        var opaque = fill is not NoFill || outline is { Visible: true };
        var effects = Drawable(Effects(chain, style), fill, opaque);
        if (gathered != null)
            Gather(geometry, outline, outsetBorder, effects, ToPx(slideMatrix), Camera.Read(Scene3D(chain, style)) is { Flat: false } or { Perspective: true });
        if (copy != Copy.None)
            effects = Bare(effects);
        var dag = EffectContainer(chain, style) is { Name.LocalName: "effectDag" } effectGraph ? effectGraph : null;
        var dagText = "";
        Camera? textCamera = null;
        var flatText = false;
        var textLayer = "";
        // The places of text drawn as markup (see PlacesOf), where it was laid out flat in the shape.
        List<SceneItem> textPlaces = [];
        var (backdropText, mirroredText, mirroredBehind) = (false, false, false);
        var overlay = effects?.Element(Ns.A + "fillOverlay") is { } fillOverlay && FillReader.FindFill(fillOverlay) is { } overlayFill
            ? (Fill: FillReader.Read(overlayFill, slide.Colors, slide.Images(part), slide.ImageSizes(part)), Blend: fillOverlay.Str("blend") ?? "over")
            : ((Fill Fill, string Blend)?)null;
        // A picture can have a fill of its own behind it, visible through its transparent parts.
        var background = shape.Name.LocalName == "pic" ? ResolveFill(chain, placement.GroupFill) : Fill.None;
        // PowerPoint fills all paths of a geometry before it strokes them (measured: the outline of a first path
        // lies on the fill of a second one); while no stroked path comes before a filled one, that is the same as
        // drawing path after path. Sketched shapes save their outline before their fill (catalog: shape.sketched).
        var lastFilled = geometry.Paths.FindLastIndex(p => p.Fill != "none");
        // So they are over a shadow within the shape, which lies on its fill alone (measured with rectangles, ellipses, cans, cubes and pictures, lines of 0.75
        // to 12 pt, dashed, double and translucent ones, over opaque and translucent fills; on letters it lies over their line).
        var shadedWithin = outline is { Visible: true } && fill is not NoFill && effects?.Element(Ns.A + "innerShdw") != null;
        var strokesLast = outline is { Visible: true } && (shadedWithin || geometry.Paths.Take(Math.Max(0, lastFilled)).Any(p => p.Stroke));
        var strokes = new List<SceneItem>();
        var fillable = isSlide && fill is NoFill && NonVisual(shape)?.Attribute("id")?.Value is { } animatedId && FillsTurnedOn.Contains(animatedId)
            ? " data-fillable=\"\"" : "";
        // A gradient spans the bounds of the geometry's filled paths, not the shape's box, and one that follows the
        // shape (path="shape") repeats their outline (measured: the band of a block arc shows the whole gradient;
        // the shaded faces of cans, cubes and bevels show their part of it).
        var filled = geometry.Paths.Where(p => p.Fill != "none").ToList();
        var outlineData = string.Concat(filled.Select(p => p.Data));
        var paintBounds = PathBounds(new EvaluatedPath(filled.SelectMany(p => p.Segments).ToList(), "norm", false));
        // A gradient or a picture that does not turn with its shape (rotWithShape="0") lies level over the room its outline takes on the
        // slide, turned and mirrored as it is; one that does, a picture too, over the bounds of the outline (measured in PowerPoint with
        // triangles, ellipses and outlines smaller and larger than their box, turned by 30, 60 and 90 degrees and mirrored, on the screen;
        // its PDF files have every gradient about a point in the middle). Excel lays a picture over each part of a note's shape by itself
        // (measured with a cloud and its bubbles). LibreOffice lays all its fillings level, the lines of a hatch counted from the corner of
        // that room.
        Fill Spread(Fill own)
        {
            if (camera != null || shape.Name.LocalName == "pic" || paintBounds is not var (left, top, width, height)
                || own is not (GradientFill { Path: not "shape" } or Drawing.PictureFill or PatternFill { Hatch: not null })
                || own is Drawing.PictureFill && slide.Presentation is { Excel: true, OpenDocument: false } && filled.Count > 1)
                return own;
            var toSlide = ToPx(slideMatrix);
            var level = own switch
            {
                GradientFill gradient => !gradient.RotateWithShape,
                Drawing.PictureFill picture => !picture.RotateWithShape,
                _ => true,
            };
            if (level && (Math.Abs(toSlide.B) > 1e-9 || Math.Abs(toSlide.C) > 1e-9 || toSlide.A < 0 || toSlide.D < 0))
            {
                var points = filled.SelectMany(p => CompoundLines.Flatten(p.Segments)).SelectMany(f => f.Points).Select(toSlide.Map).ToList();
                var (x, y) = (points.Min(p => p.X), points.Min(p => p.Y));
                var (a, b, c, d, e, f) = toSlide.Invert().Then(Matrix.Translate(x, y));
                return new SlideFill(own, points.Max(p => p.X) - x, points.Max(p => p.Y) - y, (a, b, c, d, e, f));
            }
            return own is PatternFill || own is Drawing.PictureFill && (Math.Abs(left) > 0.01 || Math.Abs(top) > 0.01 || Math.Abs(width - pw) > 0.01 || Math.Abs(height - ph) > 0.01)
                ? new SlideFill(own, width, height, (1, 0, 0, 1, left, top)) : own;
        }
        string PathPaint(Fill pathFill, EvaluatedPath path)
        {
            if (pathFill is not GradientFill || paintBounds is not var (x, y, w, h))
                return paint.Fill(pathFill, pw, ph, defs, rotation, origin, outlineData, place: place);
            return paint.Fill(pathFill, w, h, defs, rotation, origin, outlineData, (x, y));
        }
        EdgeColors? EdgePaint() => fill is GradientFill && paintBounds is var (x, y, w, h)
            ? paint.Edges(fill, w, h, rotation, origin, (x, y)) : paint.Edges(fill, pw, ph, rotation, origin);
        for (var index = 0; index < geometry.Paths.Count; index++)
        {
            var path = geometry.Paths[index];
            var pathFill = path.Fill == "none" ? Fill.None : Spread(Shade(fill, path.Fill));
            // PowerPoint draws axis-aligned rectangles and lines without antialiasing: every edge goes to the
            // nearest pixel, which is what crispEdges does (measured on fills and outlines at fractional positions); on
            // device pixels of their own the edges so placed are then where its samples see them (OnPixels), and so are edges
            // that do not lie on the shape's box.
            var rectilinear = axisAligned && IsRectilinear(path);
            var crisp = rectilinear && device.X == 1 && device.Y == 1 && !(pixelated && (connector || !OnBox(path, pw, ph))) ? " shape-rendering=\"crispEdges\"" : "";
            // A part without a line lies on those pixels too, whatever its figure (measured with eight presets at 40 places, without a line up to
            // half a pixel off before); a rectangle's edges go there by themselves as long as it is a pixel wide and high.
            var onGrid = rectilinear ? crisp == "" || pixelated && (pw is > 0 and < 1 || ph is > 0 and < 1) : axisAligned && pixelated;
            var fillPath = onGrid ? OnPixels(pixelPaths[index], ToPx(slideMatrix), 0, (pw, ph), device, connector) : path;
            // Subpaths that overlap leave a hole, as PowerPoint fills them (alternate; measured: LibreOffice's
            // custgeom-overlapping-contours shows the shape below through the overlap of its two rectangles).
            var rule = pathFill is not NoFill && path.Segments.Count(s => s.Command == 'M') > 1 ? " fill-rule=\"evenodd\"" : "";
            if (background is not NoFill && path.Fill != "none")
                paths.Add(new ShapePathItem(fillPath.Data, background, null, $"{paint.Fill(background, pw, ph, defs, rotation, origin, place: place)} stroke=\"none\"{crisp}"));
            var compound = path.Stroke && !Outset(path) && outline is { Visible: true } && CompoundLines.Parts(outline.Compound) != null;
            var closed = Dashes.Closed(path);
            // The fill that shares an element with the outline on PowerPoint's pixels is the same on screen (only under
            // a translucent outline does it move by up to half a pixel).
            var outlined = path.Stroke && !Outset(path) && !compound ? outlinedPaths[index] : fillPath;
            var pathWidth = drawnWidth >= 2 && !ReferenceEquals(outlined, path) && Curved(path) ? drawnWidth - CurvedLowSide : drawnWidth;
            var stroke = path.Stroke && !Outset(path) && !compound ? paint.Stroke(outline, pw, ph, defs, origin, closed, drawnWidth: pathWidth) : " stroke=\"none\"";
            // A part without a line of a shape that has one ends where the lines run: on its box on PowerPoint's pixels.
            if (stroke == " stroke=\"none\"")
                outlined = outline is { Visible: true } && !outsetBorder && axisAligned && pixelated && drawnWidth is { } lined && CompoundLines.Parts(outline.Compound) == null && !IsRectilinear(path)
                    ? OnPixels(pixelPaths[index], ToPx(slideMatrix), lined, (pw, ph), device, connector) : fillPath;
            // A dashed outline starts its pattern where PowerPoint does, in a Word document where Word does (catalog:
            // line.dash).
            var dashed = stroke != " stroke=\"none\"" && Dashes.IsDashed(outline);
            var strokeData = !dashed ? outlined.Data
                : slide.Presentation.Word ? Dashes.WordStart(path, axisAligned).Data : Dashes.StartAtClosingSegment(outlined).Data;
            // Dashes end where their pattern ends, on half pixels too, smoothed there: PowerPoint's band across them lies
            // on its pixels already (Outlined), crisp edges would put their ends on whole pixels (measured: LibreOffice's
            // sd/tdf126741, a 1 px lgDashDotDot line beginning half a pixel in, its dashes' ends half covered;
            // generated/lines-dash, dashes of 2 to 11 px a pixel off with crisp edges). A fill keeps its crisp edges.
            // So do the corners of a line that are not pointed, which PowerPoint smooths.
            var strokeCrisp = stroke != " stroke=\"none\"" && ((dashed || outline is { Join: not "miter" } && drawnWidth >= 3) && !slide.Presentation.Word || slide.Presentation.OpenDocument) ? "" : crisp;
            var strokeTarget = strokesLast ? strokes : paths;
            // What fills a part ends where its line runs.
            var edge = IsRectilinear(path) ? fillPath.Data : outlined.Data;
            if (overlay is var (overlayPaint, blend) && pathFill is not NoFill)
            {
                var mode = blend switch { "mult" => "multiply", "screen" => "screen", "darken" => "darken", "lighten" => "lighten", _ => "overlay" };
                // PowerPoint overlays a translucent color as if it lay on white over the dark channels of the color below, on
                // black over its bright ones (measured with 0, 25 and 50 % over two colors); over other fills as the browser does.
                if (mode == "overlay" && pathFill is SolidFill { Color: var under } && overlayPaint is SolidFill { Color: { A: < 0.999 } tone })
                {
                    double Laid(double channel, double below) => channel * tone.A + (below < 0.5 ? 1 - tone.A : 0);
                    overlayPaint = new SolidFill(new RgbColor(Laid(tone.R, under.R), Laid(tone.G, under.G), Laid(tone.B, under.B)));
                }
                paths.Add(new SvgGroupItem(" style=\"isolation:isolate\"",
                [
                    new ShapePathItem(fillPath.Data, pathFill, null, $"{PathPaint(pathFill, path)} stroke=\"none\"{crisp}{rule}"),
                    new ShapePathItem(fillPath.Data, overlayPaint, null, $"{paint.Fill(overlayPaint, pw, ph, defs, rotation, origin, place: place)} stroke=\"none\" style=\"mix-blend-mode:{mode}\"{crisp}{rule}"),
                ]));
                if (stroke != " stroke=\"none\"")
                    strokeTarget.Add(new ShapePathItem(strokeData, Fill.None, outline, $" fill=\"none\"{stroke}{strokeCrisp}") { DashesClosed = closed });
            }
            else if (strokesLast)
            {
                if (paint.PictureImage(pathFill, pw, ph, edge, defs, crisp) is { } image)
                    paths.Add(new PictureItem(image.Image, image.X, image.Y, image.Width, image.Height, edge, image.Clip, image.Filter));
                else if (pathFill is not NoFill)
                    paths.Add(new ShapePathItem(edge, pathFill, null, $"{PathPaint(pathFill, path)} stroke=\"none\"{crisp}{rule}"));
                if (stroke != " stroke=\"none\"")
                    strokes.Add(new ShapePathItem(strokeData, Fill.None, outline, $" fill=\"none\"{stroke}{strokeCrisp}") { DashesClosed = closed });
            }
            else if (paint.PictureImage(pathFill, pw, ph, edge, defs, crisp) is { } image)
            {
                // A picture prints at its own resolution as an image clipped to the path, the outline over it.
                paths.Add(new PictureItem(image.Image, image.X, image.Y, image.Width, image.Height, edge, image.Clip, image.Filter));
                if (stroke != " stroke=\"none\"")
                    paths.Add(new ShapePathItem(strokeData, Fill.None, outline, $" fill=\"none\"{stroke}{strokeCrisp}") { DashesClosed = closed });
            }
            else if (strokeCrisp != crisp && (pathFill is not NoFill || path.Fill != "none" && fillable.Length > 0))
            {
                paths.Add(new ShapePathItem(strokeData, pathFill, null, $"{PathPaint(pathFill, path)} stroke=\"none\"{crisp}{rule}{(path.Fill != "none" ? fillable : "")}"));
                paths.Add(new ShapePathItem(strokeData, Fill.None, outline, $" fill=\"none\"{stroke}") { DashesClosed = closed });
            }
            else
            {
                paths.Add(new ShapePathItem(strokeData, pathFill, stroke != " stroke=\"none\"" ? outline : null,
                    $"{PathPaint(pathFill, path)}{stroke}{strokeCrisp}{rule}{(path.Fill != "none" ? fillable : "")}") { DashesClosed = closed });
            }
            if (dashed && outline!.Cap == "sq")
                strokeTarget.AddRange(Dashes.SquareEnds(path, outline, Math.Max(Units.ToPx(outline.WidthEmu), 0.5),
                    paint.Stroke(outline with { Dash = "solid", Cap = "flat" }, pw, ph, defs, origin) + strokeCrisp, paint.DashUnit(outline)));
            if (compound)
                strokeTarget.AddRange(CompoundLines.Strokes(path, outline!, part => paint.Stroke(part, pw, ph, defs, origin)));
        }
        var fillItems = paths.Count;
        paths.AddRange(strokes);
        if (outsetBorder && rectangular)
        {
            // In PowerPoint whole pixels wide, half its own width outside of the pixels the picture takes, its corners as the line says
            // (measured at widths of 0.75 to 9 pt and odd places; 1 pt, a pixel wide, covers 1/8 of a second one).
            var onPixels = pixelated && axisAligned && drawnWidth != null;
            var half = Units.ToPx(outline!.WidthEmu) / 2;
            var (left, top, right, bottom) = (-half, -half, pw + half, ph + half);
            if (onPixels && OnPixels(new EvaluatedPath([new('M', [0, 0]), new('L', [pw, 0]), new('L', [pw, ph])], "none", true), ToPx(slideMatrix), 0, (pw, ph), device).Segments is [{ Values: [var x0, var y0] }, _, { Values: [var x1, var y1] }])
                (left, top, right, bottom) = (x0 - half, y0 - half, x1 + half, y1 + half);
            var crisp = axisAligned && !onPixels ? " shape-rendering=\"crispEdges\"" : "";
            // Starting at the bottom left corner, where PowerPoint starts a dash pattern on a rectangle, running up, in
            // Word along the bottom where the rectangle is not turned (Dashes).
            var outset = slide.Presentation.Word && axisAligned
                ? $"M{Units.Css(left)} {Units.Css(bottom)}H{Units.Css(right)}V{Units.Css(top)}H{Units.Css(left)}Z"
                : $"M{Units.Css(left)} {Units.Css(bottom)}V{Units.Css(top)}H{Units.Css(right)}V{Units.Css(bottom)}Z";
            var border = slide.Presentation.OpenDocument ? outline! with { Join = "miter" } : outline!;
            if (CompoundLines.Parts(border.Compound) != null)
                paths.AddRange(CompoundLines.Strokes(new EvaluatedPath([new('M', [left, top]), new('L', [right, top]), new('L', [right, bottom]), new('L', [left, bottom]), new('Z', [])], "none", true),
                    border, part => paint.Stroke(part, pw, ph, defs, origin)));
            else
                paths.Add(new ShapePathItem(outset, Fill.None, border, $" fill=\"none\"{paint.Stroke(border, pw, ph, defs, origin, closed: true, drawnWidth: onPixels ? drawnWidth : null)}{crisp}") { DashesClosed = true });
        }
        else if (outsetBorder)
        {
            foreach (var outset in geometry.Paths.Where(Outset).Select(p => CompoundLines.Outset(p, Units.ToPx(outline!.WidthEmu) / 2)))
            {
                if (CompoundLines.Parts(outline!.Compound) != null)
                    paths.AddRange(CompoundLines.Strokes(outset, outline, part => paint.Stroke(part, pw, ph, defs, origin)));
                else
                    paths.Add(new ShapePathItem(outset.Data, Fill.None, outline, $" fill=\"none\"{paint.Stroke(outline, pw, ph, defs, origin, closed: true)}") { DashesClosed = true });
            }
        }

        // A 3D camera (catalog: effect.scene3d) turns the drawn shape about its center: the outer div keeps the
        // shape's unturned box (the player animates it) and holds the extruded body, an inner div projects the
        // front face with the camera.
        var (bottomWidth, bottomHeight, bottomProfile) = Bevel3D(shape3d?.Element(Ns.A + "bevelB"), pw, ph);
        var depth = Units.ToPx(shape3d.Long("extrusionH") ?? 0);
        var lighting = Lighting.For(scene3d, shape3d, flat: depth <= 0.01 && !beveled && bottomWidth <= 0 && contourWidth <= 0.01);
        if (camera is { Legacy: true })
            lighting = lighting.WithViewer(camera);
        // The contour does not reach in front of the shape's plane: unless the top bevel is as high as the contour's
        // radius, the body moves back by the difference (measured).
        if (camera != null && contourWidth / 2 > topHeight)
            camera = camera with { Offset = camera.Offset - (contourWidth / 2 - topHeight) };
        // The shape's line is part of the 3D body (measured): the body reaches to the line's outer edge, and the line
        // colors the sides (unless the extrusion has a color of its own), the outer band of the bevels and the back.
        var lineWidth = outline is { Visible: true } ? Units.ToPx(outline.WidthEmu) : 0;
        var lineColor = lineWidth > 0 ? Fill.MainColor(outline!.Fill) : null;
        List<List<(double X, double Y)>>? solidOutlines = null;
        var (texturedBevel, faced) = (false, false);
        var bevelShading = "";
        // Tilted, the front face lies as far behind the crest of its bevel as the preset says, and a drawing of its own is laid on
        // the bevel in bands, some of them before the face; the text stays at the height of the crest (measured).
        var sunk = 0.0;
        var (texture, bandsBefore, hidden) = ("", "", "");
        // The geometry with its line: what a perspective camera looks at with the effects round it, and what a reflection and a
        // scaled shadow are aligned with (measured).
        SvgEffects.Extent? extent = effects != null && geometry.Paths.SelectMany(p => CompoundLines.Flatten(p.Segments)).SelectMany(f => f.Points).ToList() is { Count: > 0 } outlinePoints
            ? new(outlinePoints, outsetBorder ? lineWidth : lineWidth / 2) : null;
        if (camera is { Perspective: true, Flat: false, Legacy: false } && placement.Scene == null && extent is { } seen)
        {
            var covered = SvgEffects.Covered(effects, seen, matrix);
            var aim = (X: covered.X + covered.W / 2 - pw / 2, Y: covered.Y + covered.H / 2 - ph / 2);
            if (Math.Abs(aim.X) > 0.01 || Math.Abs(aim.Y) > 0.01)
                camera = camera with { Aim = (flipH ? -aim.X : aim.X, flipV ? -aim.Y : aim.Y) };
        }
        // A body without fill has no faces of its own (measured, local/nofill3d): no bevels and no back, sides only in
        // the extrusion's or the line's color; its line and its text cast the shadow and glow as on a flat shape.
        var hollow = solidBody && fill is NoFill;
        if (solidBody)
        {
            var box = ToPx(placement.Transform.Then(Matrix.Translate(bx, by)));
            html.Append($"<div class=\"sp\"{Accessibility(shape, isSlide, part)} style=\"width:{Units.Css(pw)}px;height:{Units.Css(ph)}px;transform:{box.Css()}\">");
            var faceColor = Fill.MainColor(fill) ?? RgbColor.FromHex("808080");
            var extrusionColor = shape3d?.Element(Ns.A + "extrusionClr") is { } extrusionClr ? slide.Colors.ResolveChild(extrusionClr) : null;
            // Pictures, patterns and gradients show on the bevels and on the back too, unless these are seen from the edge.
            var eye = camera!.View((0, 0, 0));
            var edgewise = 0.05 * Math.Sqrt(eye.X * eye.X + eye.Y * eye.Y + eye.Z * eye.Z);
            var textured = fill is not (SolidFill or NoFill) && !wireframe;
            texturedBevel = beveled && textured && eye.Z > edgewise;
            var drawnBack = textured && eye.Z < -edgewise && (depth > 0.01 || beveled || bottomWidth > 0);
            var drawnSides = textured && !camera.Flat && depth > 0.01 && (extrusionColor ?? lineColor) == null && EdgePaint() == null;
            if (texturedBevel && (!camera.Flat || share != null) || drawnBack || drawnSides)
                texture = $"tx{++litFilters}";
            // Outlines that turn against the largest are holes (frames, donuts): their sides face into the hole
            // (measured: LibreOffice's Scene3d_lightRig_* frames show the walls inside).
            var solid = new Solid(camera, lighting, pw, ph, rotation, flipH, flipV) { Share = share };
            solidOutlines = Solid.Outlines(geometry, lineWidth / 2);
            // The extrusion runs from the top bevel's outer edge backwards; the bottom bevel closes it at the back.
            var (front, back) = (-topHeight, -topHeight - depth);
            if (wireframe && slide.Presentation.Word)
                solid.Wireframe(solidOutlines, front, camera!.Flat ? front : back);
            else if (wireframe)
            {
                // PowerPoint's wires lie outside the body, their inner edge on its edge (the line's outer edge), in the
                // line's color and width, without a line black and 1 pt wide (measured: LibreOffice's
                // Scene3d_material_wireframe, a 1 pt outline's wires centered 1.3 px outside the shape; generated/three-d
                // slide 4, wires without a line 11/8 px wide and about 0.5 px outside it).
                var wire = lineWidth > 0 ? lineWidth : Units.ToPx(12700);
                solid.Wireframe(Solid.Outlines(geometry, (lineWidth + wire) / 2), front, camera!.Flat ? front : back, lineColor, wire);
            }
            else if (!camera!.Flat)
            {
                // The sides have the extrusion's own color, else the line's, else they draw out the fill's colors along the edge. The line
                // of a shape without a fill is a frame, with sides inside. In a color of their own the sides on the far side show too,
                // from within, wherever something lets them through; the others and the back do not (measured).
                if (drawnSides)
                    solid.DrawnSides(solidOutlines, front, back, texture);
                else if (depth > 0.01 && (!hollow || (extrusionColor ?? lineColor) != null))
                {
                    IReadOnlyList<(double At, RgbColor Color)> plain = [(0, extrusionColor ?? lineColor ?? faceColor)];
                    var framed = hollow && lineColor != null;
                    solid.Extrusion(framed ? Solid.Frame(solidOutlines, lineWidth) : solidOutlines, front, back,
                        (extrusionColor ?? lineColor) == null && EdgePaint() is { } drawnOut ? drawnOut : (_, _) => plain,
                        through: extrusionColor is { } own && (own.A < 1 || share != null || hollow && !framed));
                }
                if (bottomWidth > 0 && !hollow)
                    solid.Bevel(solidOutlines, bottomWidth, bottomHeight, bottomProfile, drawnBack ? null : faceColor, back, bottom: true, lineColor, lineWidth);
                if ((depth > 0.01 || beveled || bottomWidth > 0) && !hollow)
                {
                    var backOutlines = bottomWidth > 0 ? Solid.Inside(solidOutlines, bottomWidth) : solidOutlines;
                    var behind = back - bottomHeight + Solid.Sunk(bottomHeight, bottomProfile);
                    if (drawnBack)
                        solid.DrawnBack(backOutlines, behind);
                    else
                        solid.Back(backOutlines, behind, faceColor, lineWidth > bottomWidth ? lineColor : null, lineWidth - bottomWidth);
                }
            }
            if (beveled && !wireframe && !hollow && !camera.Flat)
                sunk = Solid.Sunk(topHeight, topProfile);
            if (beveled && !wireframe && !hollow)
                solid.Bevel(solidOutlines, topWidth, topHeight, topProfile, texturedBevel ? null : faceColor, line: lineColor, lineWidth: lineWidth, tone: Fill.MeanColor(fill));
            // The plain face of a translucent body seen from the front is one picture with its bevel.
            if (share != null && beveled && !wireframe && !hollow && camera.Flat && dag == null && fill is SolidFill plainFace && lighting.Opacity == null && lineWidth <= topWidth)
            {
                solid.Front(Solid.Inside(solidOutlines, topWidth), plainFace.Color);
                faced = true;
            }
            if (contourWidth > 0.01 && !wireframe)
                solid.Contour(solidOutlines, front, back, contourWidth, ContourColor(shape3d), (topWidth, topHeight, topProfile), (bottomWidth, bottomHeight, bottomProfile), through: share != null);
            // In a group with a shadow or a glow it is the outline of its back that casts them too (measured).
            if (copy == Copy.Caster && !hollow)
            {
                html.Append($"<svg class=\"sp\" width=\"{Units.Css(Math.Max(pw, 1))}\" height=\"{Units.Css(Math.Max(ph, 1))}\" style=\"overflow:visible\"><path d=\"{solid.Projected(solidOutlines, back).Data}\" fill=\"#000\"{castOpacity}/></svg></div>");
                items.Add(new MarkupItem(html.ToString()));
                return;
            }
            // A 3D body casts its shadow and glow from its back, in whose plane they lie, seen by the camera (measured);
            // a backdrop (a:backdrop) takes them instead: the flat shape's shadow and glow lie in that plane, seen by
            // the camera, behind the body when the plane is, else over its sides (measured: a floor plane below the
            // shape shows the whole shadow there, a plane through the front face covers the extrusion).
            var planeEffects = "";
            var planeBehind = false;
            // A hollow body leaves them to the flat shape's filter below.
            if (!hollow && Backdrop(scene3d) is { } backdrop && effects != null)
            {
                // The glow lies at the anchor; the shadow moves by its distance along the scene's x and y, not the
                // plane's (measured: a floor plane's shadow only moves sideways).
                var flatOutline = string.Concat(geometry.Paths.Where(p => p.Fill != "none").Select(p => p.Data));
                var layers = new List<(XElement Effects, (double X, double Y) Shift)>();
                if (effects.Element(Ns.A + "glow") is { } planeGlow)
                    layers.Add((new XElement(Ns.A + "effectLst", planeGlow), (0, 0)));
                if (effects.Element(Ns.A + "outerShdw") is { } planeShadow)
                {
                    var (distance, direction) = (Units.ToPx(planeShadow.Long("dist") ?? 0), (planeShadow.Long("dir") ?? 0) / 60000.0 * Math.PI / 180);
                    var still = new XElement(planeShadow);
                    still.SetAttributeValue("dist", null);
                    layers.Insert(0, (new XElement(Ns.A + "effectLst", still), (distance * Math.Cos(direction), distance * Math.Sin(direction))));
                }
                foreach (var (layerEffects, shift) in layers)
                {
                    var planeDefs = new StringBuilder();
                    if (flatOutline.Length == 0 || SvgEffects.Filter(layerEffects, slide.Colors, pw, ph, planeDefs, parts: SvgEffects.Parts.Outer) is not { } planeFilter)
                        continue;
                    var moved = backdrop with { Anchor = (backdrop.Anchor.X + shift.X, backdrop.Anchor.Y + shift.Y, backdrop.Anchor.Z) };
                    // The shadow of the shape's text lies over the shape's own, darker where they overlap (measured: a
                    // floor plane shows the text in the shape's shadow); the text follows once it is laid out.
                    var textShadow = layerEffects.Element(Ns.A + "outerShdw") != null ? $"<g filter=\"url(#{planeFilter})\">{BackdropTextToken}</g>" : "";
                    backdropText |= textShadow.Length > 0;
                    planeEffects += $"<div class=\"sp\" style=\"width:{Units.Css(pw)}px;height:{Units.Css(ph)}px;transform:{OnBackdrop(camera!, pw, ph, rotation, flipH, flipV, moved)}\">" +
                                    $"<svg width=\"{Units.Css(Math.Max(pw, 1))}\" height=\"{Units.Css(Math.Max(ph, 1))}\" style=\"overflow:visible\"><defs>{planeDefs}</defs>" +
                                    $"<path d=\"{flatOutline}\" fill=\"#000\" filter=\"url(#{planeFilter})\"/>{textShadow}</svg></div>";
                }
                planeBehind = backdrop.Anchor.Z < back - 0.01;
            }
            else if (!hollow && extent is { } cast)
            {
                var outerDefs = new StringBuilder();
                // A picture's glow and shadow follow its pixels, not its box (Word's PDF of LibreOffice's extras-ooxmlexport/
                // picture-effects-preservation: a tree on a transparent background in an extruded frame seen isometrically
                // glows around the tree), and a shadow is as transparent as the fill that casts it (measured).
                var caster = paths.Count > 0 && (fill is PictureFill || share != null && (fill is not SolidFill || lineWidth > 0))
                    ? HtmlScene.Markup(paths) : $"<path d=\"{Solid.PathData(solidOutlines)}\" fill=\"#000\"{castOpacity}/>";
                var outer = string.Concat(SvgEffects.Shadows(effects, slide.Colors, cast, outerDefs, matrix)
                    .Select(scaled => $"<g filter=\"url(#{scaled.Filter})\"><g transform=\"{scaled.Transform.Css()}\">{caster}</g></g>"));
                if (SvgEffects.Filter(effects, slide.Colors, pw, ph, outerDefs, parts: SvgEffects.Parts.Outer, frame: matrix, region: cast.Box) is { } outerFilter)
                    outer += $"<g filter=\"url(#{outerFilter})\">{caster}</g>";
                // In that plane lies its reflection too, behind all: of the flat drawing with its line and its text, without the
                // light on them, and of what they cast (measured: beveled, extruded and tilted shapes).
                if (effects?.Element(Ns.A + "reflection") != null)
                {
                    mirroredText = mirroredBehind = true;
                    outer = SvgEffects.Reflection(effects, outer + HtmlScene.Markup(paths) + HtmlScene.Markup(ends) + MirroredTextToken, cast, outerDefs, matrix,
                        original: false, reached: SvgEffects.Reached(effects, cast, matrix)) + outer;
                }
                if (outer.Length > 0)
                    html.Append($"<div class=\"sp\" style=\"width:{Units.Css(pw)}px;height:{Units.Css(ph)}px;transform:{Projection(camera! with { Offset = camera.Offset + back }, pw, ph, rotation, flipH, flipV)}\">" +
                                $"<svg width=\"{Units.Css(Math.Max(pw, 1))}\" height=\"{Units.Css(Math.Max(ph, 1))}\" style=\"overflow:visible\"><defs>{outerDefs}</defs>{outer}</svg></div>");
            }
            if (planeBehind)
                html.Append(planeEffects);
            var solidMarkup = solid.Markup();
            if (solidMarkup.Length > 0)
                html.Append($"<svg class=\"sp\" width=\"{Units.Css(Math.Max(pw, 1))}\" height=\"{Units.Css(Math.Max(ph, 1))}\" style=\"overflow:visible\">{solidMarkup}</svg>");
            if (!planeBehind)
                html.Append(planeEffects);
            bevelShading = solid.OverlayMarkup();
            // A solid body hides its front face from behind: the back face shows there.
            hidden = (depth > 0.01 || beveled || bottomWidth > 0) && !wireframe ? ";backface-visibility:hidden" : "";
            // Light is laid over an opaque copy of a drawing that lets something through, and the whole is then cut by the drawing: over
            // the fill made opaque, a picture faded by its effects through a filter, any other as it is, opaque where it is not empty.
            var opaqueTexture = fill switch
            {
                Drawing.PictureFill { Opacity: > 0.999 } => $"<use href=\"#{texture}\"/>",
                Drawing.PictureFill => $"<use href=\"#{texture}\" filter=\"url(#{texture}o)\"/>",
                _ => $"<use href=\"#{texture}o\"/>",
            };
            string Laid(bool before) => string.Concat(solid.Bands(before).Select(band =>
            {
                var clip = $"bd{++litFilters}";
                var svg = $"width=\"{Units.Css(Math.Max(pw, 1))}\" height=\"{Units.Css(Math.Max(ph, 1))}\" style=\"overflow:visible\"";
                return $"<div class=\"sp\" style=\"width:{Units.Css(pw)}px;height:{Units.Css(ph)}px;transform:{Projection(camera with { Offset = camera.Offset + band.Z }, pw, ph, rotation, flipH, flipV)}\">" +
                       $"<svg {svg}><defs><clipPath id=\"{clip}\"><path d=\"{band.Shown}\"/></clipPath></defs>" +
                       (share == null ? $"<g clip-path=\"url(#{clip})\" style=\"isolation:isolate\"><use href=\"#{texture}\"/>{band.Light}</g></svg></div>"
                           : $"<g clip-path=\"url(#{clip})\"><g mask=\"url(#{texture}m)\"><g style=\"isolation:isolate\">{opaqueTexture}{band.Light}</g></g></g></svg></div>");
            }));
            html.Append(Laid(before: false));
            bandsBefore = Laid(before: true);
            html.Append($"<div class=\"sp\" style=\"width:{Units.Css(pw)}px;height:{Units.Css(ph)}px;transform:{Projection(camera with { Offset = camera.Offset - sunk }, pw, ph, rotation, flipH, flipV)}{hidden}\">");
        }
        var attributes = solidBody ? "" : Accessibility(shape, isSlide, part);
        // A zero-sized SVG is not painted at all, so lines (height or width 0) get a 1 px viewport.
        var (sw, sh) = (Math.Max(pw, 1), Math.Max(ph, 1));
        // A hyperlink or action on the whole shape (catalog: interactivity.hyperlinks).
        var copied = copy is Copy.Picture or Copy.Caster;
        var shapeLink = copied ? null : Links.Resolve(NonVisual(shape)?.Element(Ns.A + "hlinkClick"), part, slide.Presentation);
        // A zoom object's picture: its slides, whether the show returns to it, the zoom transition's duration.
        if (shapeLink != null && (string?)shape.Attribute(Opc.MarkupCompatibility.Annotation + "zoom") is { } zoom && slide.Presentation.ZoomTarget(zoom) is { } range)
        {
            var back = (string?)shape.Attribute(Opc.MarkupCompatibility.Annotation + "zoomReturn") == "0" ? 0 : 1;
            var duration = (string?)shape.Attribute(Opc.MarkupCompatibility.Annotation + "zoomDur") ?? "";
            shapeLink = shapeLink with { Zoom = $"{range.First},{range.Last},{back},{duration}" };
        }
        // Where it leads on a page, on a sheet also to a place of the workbook, which only a printed one knows.
        var leads = shapeLink ?? (copied ? null : Links.Place(NonVisual(shape)?.Element(Ns.A + "hlinkClick")));
        // Effects: the shape's effect list, else the theme effect style referenced by effectRef. Without a visible
        // fill or outline the text casts the effect.
        // The effects reach the geometry also where it leaves the shape's box (a callout's tail: LibreOffice's
        // extras-ooxmlexport/tdf41466_testVmlShapeWithTextbox, a tail 40 pt beside the box casts its shadow too).
        (double X, double Y, double W, double H)? effectRegion = null;
        // A text's reflection and scaled shadow without a drawing are aligned with the shape's box (measured).
        SvgEffects.Extent aligned = (0, 0, pw, ph);
        if (extent is { } drawnAt)
        {
            var (gx, gy, gw, gh) = (drawnAt with { Reach = 0 }).Box;
            if (gx < -0.5 || gy < -0.5 || gx + gw > pw + 0.5 || gy + gh > ph + 0.5)
            {
                var (rx, ry) = (Math.Min(0, gx), Math.Min(0, gy));
                effectRegion = (rx, ry, Math.Max(pw, gx + gw) - rx, Math.Max(ph, gy + gh) - ry);
            }
            if (!solidBody && opaque)
                aligned = drawnAt;
        }
        // A body has neither an inner shadow nor a blur nor soft edges, a tilted shape without one has them all (measured).
        var massive = solidBody && !hollow && (depth > 0.01 || beveled || bottomWidth > 0 || contourWidth > 0.01 || wireframe);
        (string Id, EffectModel Model)? Filtering(XElement? drawing, (double X, double Y, double W, double H)? region) => massive ? null :
            SvgEffects.FilterOf(drawing, slide.Colors, pw, ph, defs, stroke: outline is { Visible: true } ? Units.ToPx(outline.WidthEmu) * (outsetBorder ? 2 : 1) : 0,
                parts: (solidBody && !hollow ? SvgEffects.Parts.Shape | SvgEffects.Parts.SoftEdge : SvgEffects.Parts.All) & (shadedWithin ? ~SvgEffects.Parts.Inner : SvgEffects.Parts.All),
                frame: matrix, region: region, scene: camera != null);
        var filterAt = defs.Length;
        var effectFilterOf = Filtering(effects, effectRegion);
        var filterLength = defs.Length - filterAt;
        // The boxes of the shape's text in its coordinates (see BoxOf), as it stands and as far as it counts.
        (double X, double Y, double W, double H)? lettersBox = null, aroundLetters = null;
        var body = new List<SceneItem>();
        // The text of a body whose face lies elsewhere, or has light laid over it, which does not fall on text (measured).
        var standing = new List<SceneItem>();
        List<SceneItem> shapeItems = wireframe && solidBody || faced ? [] : [.. paths];
        if (shadedWithin && !massive && shapeItems.Count > 0 && fillItems > 0
            && SvgEffects.FilterOf(effects, slide.Colors, pw, ph, defs, parts: SvgEffects.Parts.Inner, region: effectRegion) is { } within)
            shapeItems = [new FilterItem(within.Id, within.Model, paths.GetRange(0, fillItems)), .. paths.Skip(fillItems)];
        if (!(wireframe && solidBody || faced))
            shapeItems.AddRange(ends);
        if (texture.Length > 0 && shapeItems.Count > 0)
        {
            defs.Append($"<g id=\"{texture}\">{HtmlScene.Markup(shapeItems)}</g>");
            if (share != null)
                defs.Append((fill is not Drawing.PictureFill
                                ? $"<g id=\"{texture}o\"><path d=\"{outlineData}\"{PathPaint(Fill.Opaque(fill), geometry.Paths[0])} stroke=\"none\" fill-rule=\"evenodd\"/><use href=\"#{texture}\"/></g>"
                                : $"<filter id=\"{texture}o\" color-interpolation-filters=\"sRGB\"><feColorMatrix type=\"matrix\" values=\"1 0 0 0 0 0 1 0 0 0 0 0 1 0 0 0 0 0 0 1\"/></filter>") +
                            $"<mask id=\"{texture}m\" maskUnits=\"userSpaceOnUse\" x=\"{Units.Css(-pw - 9)}\" y=\"{Units.Css(-ph - 9)}\" width=\"{Units.Css(3 * pw + 18)}\" height=\"{Units.Css(3 * ph + 18)}\" style=\"mask-type:alpha\"><use href=\"#{texture}\"/></mask>");
            shapeItems = [new MarkupItem($"<use href=\"#{texture}\"/>")];
        }
        // The fill shows on the front face inside the bevel; the line lies on the bevel. Under the bands before it the face goes on a
        // little, which closes the seam; a translucent one ends a little before the lines that close the seams of the body's pieces.
        var faceInset = beveled && (!texturedBevel || texture.Length > 0) ? topWidth - (texturedBevel && share == null ? 0.4 : 0) : 0;
        if (share != null && !texturedBevel && massive && (beveled || depth > 0.01 && camera is { Flat: false }))
            faceInset += 0.25;
        if (faceInset > 0 && !hollow && solidOutlines != null && shapeItems.Count > 0)
        {
            var clip = $"bf{++litFilters}";
            defs.Append($"<clipPath id=\"{clip}\"><path d=\"{Solid.PathData(Solid.Inside(solidOutlines, faceInset))}\"/></clipPath>");
            shapeItems = [new SvgGroupItem($" clip-path=\"url(#{clip})\"", shapeItems)];
        }
        // A translucent material (clear, translucentPowder) lets the background through the front face, lit with its
        // highlights added in full; the text on it stays opaque (measured). An effect graph keeps the face opaque.
        var faceOpacity = camera != null && dag == null ? lighting.OpacityAt((0, 0, 1), camera.View((0, 0, 0))) : 1;
        var frontShade = camera != null ? lighting.Shade((0, 0, 1), camera.View((0, 0, 0))) : default;
        // Only the drawing is lit: what it casts keeps its color (measured: a glow in its own red), and so does its text (measured:
        // gray letters under four light rigs, on flat, beveled, extruded, tilted and clear shapes and on shapes without a fill).
        if (faceOpacity < 1 && shapeItems.Count > 0)
            shapeItems = [new SvgGroupItem($" opacity=\"{Units.Css4(faceOpacity)}\" filter=\"url(#{LitFilter(Lighting.Through(frontShade, faceOpacity), defs)})\"", shapeItems)
                { ColorMatrix = LitMatrix(Lighting.Through(frontShade, faceOpacity)) }];
        else if (camera != null && dag == null && (!solidBody || hollow) && shapeItems.Count > 0)
            shapeItems = [Lit(shapeItems)];
        // The shape's own drawing is a group of its own when it has text: animations can build the background and
        // the text separately (catalog: animation.build).
        var hasText = shape.Name.LocalName == "sp" && shape.Element(Ns.P + "txBody")?.Descendants(Ns.A + "t").Any() == true;
        if (hasText && shapeItems.Count > 0)
            shapeItems = [new SvgGroupItem(" data-bg=\"\"", shapeItems)];
        // A scaled, skewed or flipped shadow is a transformed copy of the shape behind it, of what its glow, its blur and its
        // soft edges make of it, without its text (measured).
        foreach (var shadowCopy in !solidBody && opaque && shapeItems.Count > 0 ? SvgEffects.Shadows(effects, slide.Colors, aligned, defs, matrix) : [])
        {
            body.Add(new FilterItem(shadowCopy.Filter, shadowCopy.Model, [new TransformItem(shadowCopy.Transform,
                effectFilterOf is { Model.CastsMore: true } made ? [new FilterItem(made.Id, made.Model, shapeItems)] : shapeItems)]));
        }
        List<SceneItem> filteredItems = effectFilterOf is { } shapeFilter && opaque ? [new FilterItem(shapeFilter.Id, shapeFilter.Model, shapeItems)] : shapeItems;
        body.AddRange(camera != null && dag == null && solidBody && !hollow && faceOpacity >= 1 && shapeItems.Count > 0 ? [Lit(filteredItems)] : filteredItems);
        if (shape.Name.LocalName == "sp")
        {
            // The master's text style follows the layout placeholder a slide placeholder matched, else its own type
            // (measured: type dt with the title's idx is set in the title style; see Chain).
            var placeholder = isSlide && chain.Count > 1 && chain[1].Part == slide.LayoutPart
                ? Placeholders.Ph(chain[1].Element) : Placeholders.Ph(shape);
            // Upright text (bodyPr upright) does not turn with its shape and its groups, nor flip with them: only the middle of
            // its rectangle goes with them. The rectangle keeps its size, width and height swapped where the shape stands on
            // its side (45° up to 135°, 225° up to 315°), and its insets their sides (measured with a homePlate turned and
            // flipped in 46 ways, by itself and in groups).
            var upright = chain.Select(s => s.Element.Element(Ns.P + "txBody")?.Element(Ns.A + "bodyPr")?.Attribute("upright")?.Value)
                .FirstOrDefault(v => v != null) is "1" or "true";
            var (righting, textGeometry) = (Matrix.Identity, geometry);
            if (upright)
            {
                var size = Math.Sqrt(Math.Abs(matrix.A * matrix.D - matrix.B * matrix.C));
                double Part(double value) => Math.Round(value / size, 9);
                var turned = new Matrix(Part(matrix.A), Part(matrix.B), Part(matrix.C), Part(matrix.D), 0, 0);
                var turn = Math.Round(Math.Atan2(turned.B, turned.A) * 180 / Math.PI + 360, 4) % 360;
                var (cx, cy) = ((geometry.TextLeft + geometry.TextRight) / 2, (geometry.TextTop + geometry.TextBottom) / 2);
                if (turn is >= 45 and < 135 or >= 225 and < 315)
                {
                    var (halfWidth, halfHeight) = ((geometry.TextBottom - geometry.TextTop) / 2, (geometry.TextRight - geometry.TextLeft) / 2);
                    textGeometry = geometry with { TextLeft = cx - halfWidth, TextRight = cx + halfWidth, TextTop = cy - halfHeight, TextBottom = cy + halfHeight };
                }
                if (!turned.IsIdentity)
                    righting = Matrix.Translate(cx, cy).Then(turned.Invert()).Then(Matrix.Translate(-cx, -cy));
            }
            // 3D text (catalog: text.threeD): a camera of the text body's own turns the text, an extrusion and bevels of its
            // own give the glyphs a body like a 3D shape's (the shape stays flat); flat text (a:flatTx) in a 3D shape
            // keeps out of the scene, facing the viewer (measured).
            var bodyPrs = chain.Select(s => s.Element.Element(Ns.P + "txBody")?.Element(Ns.A + "bodyPr")).Where(b => b != null).ToList();
            var textScene = bodyPrs.Select(b => b!.Element(Ns.A + "scene3d")).FirstOrDefault(e => e != null);
            var textShape3d = bodyPrs.Select(b => b!.Element(Ns.A + "sp3d")).FirstOrDefault(e => e != null);
            textCamera = solidBody || Camera.Read(textScene) is not { } textView ? null : textView with { Size = (pw, ph) };
            if (textCamera != null && textShape3d.Long("z") is { } textOffset)
                textCamera = textCamera with { Offset = Units.ToPx(textOffset) };
            var textSolid = textCamera != null && (!textCamera.Flat || textShape3d?.Element(Ns.A + "bevelT") != null || textShape3d?.Element(Ns.A + "bevelB") != null
                                                  || (textShape3d.Long("extrusionH") ?? 0) > 0 || (textShape3d.Long("contourW") ?? 0) > 0);
            if (!textSolid)
                textCamera = null;
            flatText = solidBody && bodyPrs.Any(b => b!.Element(Ns.A + "flatTx") != null);
            if (textCamera != null)
                text.Outlines = [];
            var shapeId = isSlide && !copied ? NonVisual(shape)?.Attribute("id")?.Value : null;
            var textChain = new TextChain
            {
                Shapes = chain,
                StyleKind = placeholder == null ? "other" : Placeholders.TextStyle(Placeholders.Type(placeholder)),
                Defaults = textDefaults,
                FontRef = style?.Element(Ns.A + "fontRef"),
                Units = shapeId != null && (Iterated.Contains(shapeId) || Morph is "byWord" or "byChar"),
            };
            // Small letters and the lines under and through text stand on the slide's pixels, turned by quarters too; in 3D text, text
            // that slopes and a Word page's drawings they stand on the box's.
            var inShape = Matrix.Rotate(textTurn, textCenter.X, textCenter.Y).Then(righting);
            text.Grid = textCamera == null && !solidBody && !slide.Presentation.Word ? new FramePlace(0, 0).Of(ToPx(slideMatrix).Then(inShape)) : null;
            var refitted = shapeId != null && uint.TryParse(shapeId, out var refit) && Refitting?.Contains(refit) == true ? refit : (uint?)null;
            (text.Refit, text.Finely) = (refitted != null, RefittingFinely);
            // A text in a group that is turned over is no more mirrored than one in a shape that is, and it is turned back about
            // the middle of its own room, which goes with the shape (measured in Excel and in PowerPoint with shapes and groups
            // turned over in every way: the text of a homePlate whose point is at the left begins behind the point).
            var mirrored = !upright && flipH ^ flipV ^ placement.Transform.A * placement.Transform.D < placement.Transform.B * placement.Transform.C;
            var across = textGeometry.TextLeft + textGeometry.TextRight;
            text.LineBoxes = gathered != null || effects?.Elements().Any(e => e.Name.LocalName is "outerShdw" or "reflection") == true ? [] : null;
            var textItems = text.Render(textChain, textGeometry, across, mirrored);
            if (refitted is { } fitted && text.Fitted is { } fit)
                Fitted[fitted] = fit with { Transform = xfrm };
            (text.Refit, text.Fitted) = (false, null);
            var glyphOutlines = text.Outlines;
            text.Outlines = null;
            if (text.LineBoxes is { Count: > 0 } lineBoxes)
            {
                (lettersBox, aroundLetters) = (BoxOf(lineBoxes, inShape, 0), BoxOf(lineBoxes, inShape, 1));
                if (gathered != null)
                    Gather(lineBoxes, ToPx(slideMatrix).Then(inShape));
            }
            text.LineBoxes = null;
            // Text the slide show restyles is drawn in each formatting too (not 3D text).
            if (textCamera == null && shapeId != null && textItems.Count > 0 && Restyled.TryGetValue(shapeId, out var formattings))
                textItems = [new MarkupItem(TextVariants.Merge(HtmlScene.Markup(textItems),
                    formattings.Select(f => (f.Key, HtmlScene.Markup(text.Render(textChain.With(f), textGeometry, across, mirrored)))).ToList(), textChain.Units)),
                    .. PlacesOf(textItems)];
            text.Grid = null;
            if (!righting.IsIdentity && textItems.Count > 0)
                textItems = [new TransformItem(righting, textItems)];
            if (Math.Abs(textTurn) > 1e-9 && textItems.Count > 0)
                textItems = [TransformItem.Rotation(textTurn, textCenter.X, textCenter.Y, textItems)];
            // On device pixels that map text apart from shapes (PixelGrid.Text), it is scaled about the slide's corner.
            if (slide.Presentation.Pixels is { IsCss: false } ground && textItems.Count > 0 && ToPx(slideMatrix) is var toSlide && toSlide.Invert() is var fromSlide)
                textItems = [new TransformItem(fromSlide.Then(new Matrix(ground.Text, 0, 0, ground.Text * ground.Letters, 0, 0)).Then(toSlide), textItems)];
            if (shapeLink != null)
                textItems = Unlinked(textItems);   // links cannot nest
            if (copied)
                textItems = Shown(Unlinked(textItems));
            // The text's silhouette in a backdrop's shadow: its glyphs without ids, links or effects of their own.
            if (backdropText)
            {
                html.Replace(BackdropTextToken, Silhouette(HtmlScene.Markup(textItems)));
                backdropText = false;
            }
            if (mirroredText)
            {
                html.Replace(MirroredTextToken, UnlinkText(HtmlScene.Markup(textItems)));
                mirroredText = false;
            }
            if (textCamera != null && glyphOutlines is { Count: > 0 } || flatText || dag != null || solidBody)
                textPlaces = PlacesOf(textItems);
            if (textCamera != null && glyphOutlines is { Count: > 0 })
                textLayer = Text3D(textCamera, Lighting.For(textScene, textShape3d, flat: (textShape3d.Long("extrusionH") ?? 0) <= 0 && textShape3d?.Element(Ns.A + "bevelT") == null
                                                                                      && textShape3d?.Element(Ns.A + "bevelB") == null && (textShape3d.Long("contourW") ?? 0) <= 0),
                    textShape3d, glyphOutlines, HtmlScene.Markup(textItems), pw, ph, CastsOuter(textItems));
            else if (flatText)
                textLayer = textItems.Count > 0
                    ? $"<svg class=\"sp\" width=\"{Units.Css(Math.Max(pw, 1))}\" height=\"{Units.Css(Math.Max(ph, 1))}\" style=\"overflow:visible\"><g transform=\"rotate({Units.Css(rotation)} {Units.Css(pw / 2)} {Units.Css(ph / 2)})\">{HtmlScene.Markup(textItems)}</g></svg>"
                    : "";
            else if (dag != null)
                dagText = HtmlScene.Markup(textItems);
            else
            {
                if (effectFilterOf is { } textFilter && !opaque && textItems.Count > 0)
                    body.Add(new FilterItem(textFilter.Id, textFilter.Model, textItems));
                // The text casts the shadow with the shape, which shows where the shape has no fill or one that lets light
                // through, and where the text reaches beyond it (measured): the shape goes through its other effects, then
                // both through the shadow.
                else if (!solidBody && lettersBox is { } letters && textItems.Count > 0 && effectFilterOf is { Model.Shadow: not null }
                         && effects!.Element(Ns.A + "outerShdw") is { } casting && SvgEffects.CastsText(casting) && (LetsThrough(fill) || !Within(letters, aligned.Box)))
                {
                    defs.Remove(filterAt, filterLength);
                    var formed = new XElement(effects);
                    formed.Element(Ns.A + "outerShdw")!.Remove();
                    var forming = Filtering(formed, effectRegion);
                    var lit = SvgEffects.Around(SvgEffects.Reached(formed, aligned, letters: letters));
                    body = Filtering(new XElement(Ns.A + "effectLst", casting), lit) is { } cast
                        ? [new FilterItem(cast.Id, cast.Model, [.. forming is { } own ? [new FilterItem(own.Id, own.Model, shapeItems)] : shapeItems, .. textItems])]
                        : body;
                }
                else
                    (solidBody && (texturedBevel || sunk > 0.01) ? standing : body).AddRange(textItems);
            }
        }
        if (backdropText)
            html.Replace(BackdropTextToken, "");
        if (mirroredText)
            html.Replace(MirroredTextToken, "");
        var content = body;
        if (body.Count > 0 && !mirroredBehind && SvgEffects.ReflectionOf(effects, aligned, defs, matrix, reached: SvgEffects.Reached(effects, aligned, matrix, aroundLetters)) is { } reflected)
            content = [new ReflectionItem(reflected, body) { Reflected = camera != null ? Unlit(body) : null }];
        if (dag != null)
        {
            // An effect graph (catalog: effect.dag) draws the shape from its fill, its line and its text.
            var fillOnly = new StringBuilder();
            var lineOnly = new StringBuilder();
            foreach (var path in geometry.Paths)
            {
                if (path.Fill != "none" && fill is not NoFill)
                    fillOnly.Append($"<path d=\"{path.Data}\"{paint.Fill(Shade(fill, path.Fill), pw, ph, defs, rotation, origin, place: place)} stroke=\"none\"/>");
                if (path.Stroke && outline is { Visible: true })
                {
                    var data = !Dashes.IsDashed(outline) ? path.Data
                        : slide.Presentation.Word ? Dashes.WordStart(path, axisAligned).Data : Dashes.StartAtClosingSegment(path).Data;
                    lineOnly.Append($"<path d=\"{data}\" fill=\"none\"{paint.Stroke(outline, pw, ph, defs, origin, Dashes.Closed(path))}/>");
                }
            }
            lineOnly.Append(HtmlScene.Markup(ends));
            var graph = new EffectDag(slide.Colors, pw, ph, defs,
                element => paint.Fill(FillReader.Read(element, slide.Colors, slide.Images(part), slide.ImageSizes(part)), pw, ph, defs, rotation, origin), matrix);
            content = [];
            AddMarkup(content, graph.Render(dag, new EffectDag.Sources(fillOnly.ToString(), lineOnly.ToString(), HtmlScene.Markup(paths) + HtmlScene.Markup(ends) + dagText)));
        }
        // The front face is lit like the rest of the 3D shape (its normal faces the front).
        if (camera != null && dag != null && content.Count > 0)
            content = [Lit(content)];
        SvgGroupItem Lit(List<SceneItem> face) => new($" filter=\"url(#{LitFilter(frontShade, defs, share ?? 1)})\"", face) { ColorMatrix = LitMatrix(frontShade, share ?? 1) };
        var drawn = new List<SceneItem>();
        if (defs.Length > 0)
            drawn.Add(new DefsItem(defs.ToString()));
        drawn.AddRange(content);
        List<SceneItem> Linking(List<SceneItem> linked) => shapeLink != null ? [new WrappedItem(Links.Open(shapeLink), linked, "</a>")] : linked;
        var canvas = Linking(drawn);
        // The parts of a picture that lead somewhere of their own lie over it, the first one on top.
        if (shape.Name.LocalName == "pic" && !copied)
        {
            foreach (var area in PictureAreas.Of(NonVisual(shape)).Reverse())
            {
                if ((string?)area.Attribute("off") != "1" && Links.Resolve(area.Element(Ns.A + "hlinkClick"), part, slide.Presentation) is { } target)
                {
                    target = target with { Tooltip = (string?)area.Attribute("title") ?? (string?)area.Attribute("descr") ?? target.Tooltip };
                    canvas.Add(new WrappedItem(Links.Open(target), [new ShapePathItem(PictureAreas.Path(area, pw, ph), new NoFill(), null, " fill=\"transparent\"")], "</a>"));
                    // A link of its own beside the picture's.
                    var (ax, ay, aw, ah) = PictureAreas.Box(area);
                    textPlaces.AddRange([new TagItem(new TagKey(null, TagPart.Content, target)), new LinkAreaItem(target, ax * pw, ay * ph, aw * pw, ah * ph), TagItem.End]);
                }
            }
        }
        var over = new StringBuilder();
        var missing = shape.Name.LocalName == "pic" ? MissingPicture(shape, part, pw, ph, Grid(slideMatrix)) : null;
        if (shape.Name.LocalName == "pic" && !copied)
            over.Append(Media(shape, part)).Append(Model3D.Canvas(shape, part, slide));
        if (solidBody)
        {
            html.Append($"<svg width=\"{Units.Css(sw)}\" height=\"{Units.Css(sh)}\">");
            HtmlScene.Write(canvas, html);
            html.Append("</svg>").Append(over);
            if (missing != null)
                html.Append(HtmlScene.Markup(missing));
            html.Append("</div>").Append(bandsBefore);
            if (bevelShading.Length > 0)
                html.Append($"<svg class=\"sp\" width=\"{Units.Css(Math.Max(pw, 1))}\" height=\"{Units.Css(Math.Max(ph, 1))}\" style=\"overflow:visible\">{bevelShading}</svg>");
            if (standing.Count > 0)
            {
                html.Append($"<div class=\"sp\" style=\"width:{Units.Css(pw)}px;height:{Units.Css(ph)}px;transform:{Projection(camera!, pw, ph, rotation, flipH, flipV)}{hidden}\">" +
                            $"<svg width=\"{Units.Css(sw)}\" height=\"{Units.Css(sh)}\">");
                HtmlScene.Write(Linking(standing), html);
                html.Append("</svg></div>");
            }
            html.Append(textLayer).Append("</div>");
            items.Add(new MarkupItem(html.ToString()));
            if (leads != null)
                textPlaces.Insert(0, new LinkAreaItem(leads, 0, 0, pw, ph));
            if (textPlaces.Count > 0)
                items.Add(new BoxItem((pw, ph), ToPx(matrix), "", textPlaces));
            return;
        }
        var shapeCanvas = new SvgItem(sw, sh, canvas);
        var shapeBox = new BoxItem((pw, ph), ToPx(matrix), attributes, [shapeCanvas]);
        AddMarkup(shapeBox.Items, over.ToString());
        if (missing != null)
            shapeBox.Items.Add(missing);
        AddMarkup(shapeBox.Items, textLayer);
        // The shape leads somewhere wherever its text has no link of its own, which comes later and lies over it.
        if (leads != null)
            shapeBox.Items.Insert(0, new LinkAreaItem(leads, 0, 0, pw, ph));
        shapeBox.Items.AddRange(textPlaces);
        items.Add(shapeBox);
    }

    /// <summary>
    /// The places among text's scene items (see PlacesItem) and the areas of its links, in the transforms and groups they stand in, and
    /// nothing else: what keeps them where the text was laid out where it is drawn as markup (3D text, flat text of a 3D body,
    /// text the slide show restyles or an effect graph draws). Text being edited stands flat in its shape, as PowerPoint
    /// shows it then.
    /// </summary>
    static List<SceneItem> PlacesOf(List<SceneItem> items)
    {
        var kept = new List<SceneItem>();
        foreach (var item in items)
        {
            switch (item)
            {
                case PlacesItem or LeadItem and not TagItem:
                    kept.Add(item);
                    break;
                case TransformItem transformed when PlacesOf(transformed.Items) is { Count: > 0 } inner:
                    kept.Add(transformed with { Items = inner });
                    break;
                case SvgGroupItem group when PlacesOf(group.Items) is { Count: > 0 } inner:
                    kept.Add(new SvgGroupItem("", inner) { Transform = group.Transform });
                    break;
                case IHoldsItems holder and not (BoxItem or RotatedItem) when PlacesOf(holder.Items) is { Count: > 0 } inner:
                    kept.AddRange(inner);   // links, filters, reflections, which move nothing
                    break;
            }
        }
        return kept;
    }

    /// <summary>
    /// The CSS transform of a shape's drawing under a 3D camera, in the shape's own pixels: the shape's rotation and
    /// flips in its plane, then the camera's turn and projection about its center.
    /// </summary>
    /// <summary>
    /// A scene's backdrop plane (a:backdrop) in the camera's scene coordinates (pixels about the shape's center, x right,
    /// y down, z towards the viewer, as DrawingML's): its anchor, the directions of a picture's right and down on it
    /// (down along its up vector) and its normal.
    /// </summary>
    sealed record BackdropPlane((double X, double Y, double Z) Anchor, (double X, double Y, double Z) Right, (double X, double Y, double Z) Down,
        (double X, double Y, double Z) Normal);

    /// <summary>
    /// The backdrop of a:scene3d, or null: the shape's picture lies on it with its x along down × normal and its y along
    /// the up vector, its corner where the plane's anchor less half the shape's size is (fitted to the corners of right
    /// triangles' glow PowerPoint renders on walls and floors of both orientations, within 3 px).
    /// </summary>
    static BackdropPlane? Backdrop(XElement? scene3d)
    {
        if (scene3d?.Element(Ns.A + "backdrop") is not { } backdrop)
            return null;
        (double X, double Y, double Z) Vector(string name, (double, double, double) fallback) =>
            backdrop.Element(Ns.A + name) is { } v ? ((v.Long("dx") ?? 0) * 1.0, (v.Long("dy") ?? 0) * 1.0, (v.Long("dz") ?? 0) * 1.0) : fallback;
        static (double X, double Y, double Z) Unit((double X, double Y, double Z) v)
        {
            var length = Math.Sqrt(v.X * v.X + v.Y * v.Y + v.Z * v.Z);
            return length < 1e-9 ? (0, 0, 0) : (v.X / length, v.Y / length, v.Z / length);
        }
        static double Dot((double X, double Y, double Z) a, (double X, double Y, double Z) b) => a.X * b.X + a.Y * b.Y + a.Z * b.Z;
        var normal = Unit(Vector("norm", (0, 0, 1)));
        var down = Vector("up", (0, 1, 0));
        // The up vector as far as it lies in the plane.
        var along = Dot(down, normal);
        down = Unit((down.X - along * normal.X, down.Y - along * normal.Y, down.Z - along * normal.Z));
        if (normal == (0, 0, 0) || down == (0, 0, 0))
            return null;
        var right = (down.Y * normal.Z - down.Z * normal.Y, down.Z * normal.X - down.X * normal.Z, down.X * normal.Y - down.Y * normal.X);
        var anchor = backdrop.Element(Ns.A + "anchor");
        var position = (Units.ToPx(anchor?.Long("x") ?? 0), Units.ToPx(anchor?.Long("y") ?? 0), Units.ToPx(anchor?.Long("z") ?? 0));
        return new BackdropPlane(position, right, down, normal);
    }

    /// <summary>The CSS transform that lays a shape-sized picture onto the backdrop plane and projects it like the camera.</summary>
    static string OnBackdrop(Camera camera, double w, double h, double rotation, bool flipH, bool flipV, BackdropPlane plane)
    {
        var turn = Matrix.Rotate(rotation).Then(Matrix.Scale(flipH ? -1 : 1, flipV ? -1 : 1)).Then(Matrix.Translate(-w / 2, -h / 2));
        double[] local = [turn.A, turn.B, 0, 0, turn.C, turn.D, 0, 0, 0, 0, 1, 0, turn.E, turn.F, 0, 1];
        var (r, d, n) = (plane.Right, plane.Down, plane.Normal);
        // The picture's point (x, y) of the box goes to anchor + x·right + y·down − (w/2, h/2, 0); the turned picture's
        // points are relative to the box's center.
        var a = (X: plane.Anchor.X + w / 2 * r.X + h / 2 * d.X - w / 2, Y: plane.Anchor.Y + w / 2 * r.Y + h / 2 * d.Y - h / 2, Z: plane.Anchor.Z + w / 2 * r.Z + h / 2 * d.Z);
        double[] onPlane = [r.X, r.Y, r.Z, 0, d.X, d.Y, d.Z, 0, n.X, n.Y, n.Z, 0, a.X, a.Y, a.Z, 1];
        double[] center = [1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, w / 2, h / 2, 0, 1];
        var m = Camera.Multiply(center, Camera.Multiply(camera.Matrix3D(), Camera.Multiply(onPlane, local)));
        return Matrix3D(m);
    }

    static string Projection(Camera camera, double w, double h, double rotation, bool flipH, bool flipV)
    {
        // An oblique camera turns its picture by the shape's rotation (Camera.TurnsPicture), the others the shape.
        var turned = camera.TurnsPicture ? rotation : 0;
        var plane = Matrix.Rotate(rotation - turned).Then(Matrix.Scale(flipH ? -1 : 1, flipV ? -1 : 1)).Then(Matrix.Translate(-w / 2, -h / 2));
        // Column-major 4×4 of the plane's 2D transform.
        double[] local = [plane.A, plane.B, 0, 0, plane.C, plane.D, 0, 0, 0, 0, 1, 0, plane.E, plane.F, 0, 1];
        var projection = camera.Matrix3D();
        double[] center = [1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, w / 2, h / 2, 0, 1];
        var (sin, cos) = Math.SinCos(turned * Math.PI / 180);
        double[] turn = [cos, sin, 0, 0, -sin, cos, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1];
        var m = Multiply(center, Multiply(turn, Multiply(projection, local)));
        return Matrix3D(m);

        static double[] Multiply(double[] a, double[] b)
        {
            // Column-major: (a·b)[c * 4 + r] = Σ a[k * 4 + r] · b[c * 4 + k].
            var result = new double[16];
            for (var c = 0; c < 4; c++)
                for (var r = 0; r < 4; r++)
                    for (var k = 0; k < 4; k++)
                        result[c * 4 + r] += a[k * 4 + r] * b[c * 4 + k];
            return result;
        }
    }

    /// <summary>A 4×4 matrix (column major) in CSS. What it takes of the perspective is written with more places: a thousandth is much of it.</summary>
    static string Matrix3D(double[] m) => "matrix3d(" + string.Join(",", m.Select((v, i) => i % 4 == 3 ? Units.Css8(v) : Units.Css4(v))) + ")";

    static int litFilters;

    /// <summary>
    /// Where the bits of a pattern lie in the pixels of a shape in a 3D scene: they begin near its corner, not on the slide's pixels, and
    /// are pixels of the screen along both of its sides however it is tilted (measured with a shape seen from the front, turned by 60°
    /// and tilted by 30° to both sides).
    /// </summary>
    static (double A, double B, double C, double D, double E, double F) InScene(Camera camera)
    {
        var (ox, oy) = camera.Project(0, 0, 0);
        double Shown(double x, double y)
        {
            var (px, py) = camera.Project(x, y, 0);
            return Math.Max(0.05, Math.Sqrt((px - ox) * (px - ox) + (py - oy) * (py - oy)));
        }
        var (across, down) = (1 / Shown(1, 0), 1 / Shown(0, 1));
        return (across, 0, 0, down, across, 1.5 * down);
    }

    /// <summary>
    /// The color matrix of a face's light: its colors times the diffuse light and the highlights, which are added in full to what lets
    /// something through too (see Lighting.Through): exactly so to opaque parts and to those of this <paramref name="opacity"/>.
    /// </summary>
    static double[] LitMatrix(((double R, double G, double B) Diffuse, (double R, double G, double B) Specular) shade, double opacity = 1)
    {
        var (diffuse, specular) = shade;
        var (less, plus) = opacity < 0.999 ? (-1 / Math.Max(opacity, 0.02), 1 + 1 / Math.Max(opacity, 0.02)) : (0, 1);
        return [diffuse.R, 0, 0, specular.R * less, specular.R * plus, 0, diffuse.G, 0, specular.G * less, specular.G * plus,
            0, 0, diffuse.B, specular.B * less, specular.B * plus, 0, 0, 0, 1, 0];
    }

    /// <summary>A filter with a face's light (see <see cref="LitMatrix"/>); returns its id.</summary>
    internal static string LitFilter(((double R, double G, double B) Diffuse, (double R, double G, double B) Specular) shade, StringBuilder defs, double opacity = 1)
    {
        var lit = $"l{++litFilters}";
        defs.Append($"<filter id=\"{lit}\" color-interpolation-filters=\"sRGB\"><feColorMatrix type=\"matrix\" values=\"" +
                    $"{string.Join(' ', LitMatrix(shade, opacity).Select(v => Units.Css4(v)))}\"/></filter>");
        return lit;
    }

    /// <summary>Whether drawn items cast a shadow, glow or reflection of their own (outer effects extending beyond the front face).</summary>
    static bool CastsOuter(IEnumerable<SceneItem> items) =>
        items.Any(i => i is ReflectionItem || i switch
        {
            FilterItem f => Outer(f.Effects),
            SvgGroupItem g => Outer(g.Effects),
            GroupBoxItem g => Outer(g.Effects),
            ShapePathItem p => Outer(p.Effects),
            SvgTextItem t => Outer(t.Effects),
            _ => false,
        } || i is IHoldsItems holder && CastsOuter(holder.Items));

    static bool Outer(EffectModel? effects) => effects is { Shadow: not null } or { Glow: not null };

    /// <summary>
    /// 3D text (catalog: text.threeD): the glyphs' body in the text body's own scene (a:bodyPr/a:scene3d, a:sp3d), drawn
    /// like a 3D shape's along the glyph outlines (extrusion, bevels, back, contour; the extrusion in the text's colors
    /// unless it has one of its own), and the text itself projected as the front face, inside the top bevel and lit
    /// like it. The scene turns about the center of the text, not of the shape (measured). A bevel wider than half the
    /// glyph's strokes meets the opposite one in a ridge: it is cut there, with its height in proportion.
    /// </summary>
    string Text3D(Camera camera, Lighting lighting, XElement? shape3d, List<(List<List<(double X, double Y)>> Contours, RgbColor Color, bool Textured, EdgeColors? Edges)> glyphs,
        string textMarkup, double pw, double ph, bool castsOuter = false)
    {
        // The scene's center: the center of the glyphs' box; Solid and Projection turn about the middle of the box given.
        var points = glyphs.SelectMany(g => g.Contours).SelectMany(c => c).ToList();
        var (cx, cy) = points.Count > 0 ? ((points.Min(p => p.X) + points.Max(p => p.X)) / 2, (points.Min(p => p.Y) + points.Max(p => p.Y)) / 2) : (pw / 2, ph / 2);
        var (sceneWidth, sceneHeight) = (2 * cx, 2 * cy);
        var solid = new Solid(camera, lighting, sceneWidth, sceneHeight, 0, false, false);
        var (topWidth, topHeight, topProfile) = Bevel3D(shape3d?.Element(Ns.A + "bevelT"), pw, ph);
        var (bottomWidth, bottomHeight, bottomProfile) = Bevel3D(shape3d?.Element(Ns.A + "bevelB"), pw, ph);
        var depth = Units.ToPx(shape3d.Long("extrusionH") ?? 0);
        var contourWidth = Units.ToPx(shape3d.Long("contourW") ?? 0);
        var extrusionColor = shape3d?.Element(Ns.A + "extrusionClr") is { } extrusionClr ? slide.Colors.ResolveChild(extrusionClr) : null;
        var (front, back) = (-topHeight, -topHeight - depth);
        var face = new List<List<(double X, double Y)>>();
        foreach (var (contours, color, textured, edges) in glyphs)
        {
            var outlines = contours.Where(c => c.Count >= 3).ToList();
            if (outlines.Count == 0)
                continue;
            // Bevels wider than half a stroke run across it to a crest along its middle (see Solid.Bevel; found by an
            // agent in Word's picture of LibreOffice's extras-ooxmlexport/TextEffects_Props3d_Ligatures_NumForm_NumSpacing:
            // Calibri 48 with a relaxed inset bevel of 3 pt over strokes of 3 to 4 pt, no flat front face left; Word's
            // text-3d "Metal" M of Arial Black 48: crests 2.2 and 2.66 pt inside its stem's edges under a bevel of 5 pt).
            // Text filled with a gradient or a picture shows it on its bevels too, as shapes do; tilted it keeps them within its
            // strokes' mean thickness, twice its area over its perimeter, their height as much lower.
            var shows = textured && camera.Flat;
            var limit = double.PositiveInfinity;
            if (textured && !shows)
            {
                var area = Math.Abs(outlines.Sum(Area));
                var perimeter = outlines.Sum(o => o.Select((p, i) => Math.Sqrt(Math.Pow(o[(i + 1) % o.Count].X - p.X, 2) + Math.Pow(o[(i + 1) % o.Count].Y - p.Y, 2))).Sum());
                limit = perimeter > 0 ? area / perimeter : 0;
            }
            var (top, bottom) = (Math.Min(topWidth, limit), Math.Min(bottomWidth, limit));
            var topRise = topWidth > 0.01 ? topHeight * top / topWidth : 0;
            var bottomRise = bottomWidth > 0.01 ? bottomHeight * bottom / bottomWidth : 0;
            if (depth > 0.01)
            {
                IReadOnlyList<(double At, RgbColor Color)> plain = [(0, extrusionColor ?? color)];
                solid.Extrusion(outlines, front, back, extrusionColor == null && edges != null ? edges : (_, _) => plain,
                    through: extrusionColor is { } own && Math.Min(own.A, color.A) < 1);
            }
            if (bottom > 0.01)
                solid.Bevel(outlines, bottom, bottomRise, bottomProfile, color, back, bottom: true);
            if (depth > 0.01 || top > 0.01 || bottom > 0.01)
                solid.Back(bottom > 0.01 ? Solid.Inside(outlines, bottom) : outlines, back - bottomRise, color, null, 0);
            if (top > 0.01)
                solid.Bevel(outlines, top, topRise, topProfile, shows ? null : color, tone: color);
            if (contourWidth > 0.01)
                solid.Contour(outlines, front, back, contourWidth, ContourColor(shape3d), (top, topRise, topProfile), (bottom, bottomRise, bottomProfile));
            face.AddRange(top > 0.01 && !shows ? Solid.Inside(outlines, top + (color.A < 1 ? 0.25 : 0)) : outlines);
        }
        var (sw, sh) = (Units.Css(Math.Max(pw, 1)), Units.Css(Math.Max(ph, 1)));
        var result = new StringBuilder();
        // The text's own shadow and glow fall from its whole glyphs, not from the front face the bevels leave: a copy of
        // the text lies behind the body, which covers all of it but its effects (measured: tika's testWordArt, a
        // shadow under red text with a bevel and a contour).
        if (castsOuter)
            result.Append($"<div class=\"sp\" style=\"width:{Units.Css(pw)}px;height:{Units.Css(ph)}px;transform:{Projection(camera, sceneWidth, sceneHeight, 0, false, false)}\">" +
                          $"<svg width=\"{sw}\" height=\"{sh}\" style=\"overflow:visible\">{textMarkup}</svg></div>");
        var markup = solid.Markup();
        if (markup.Length > 0)
            result.Append($"<svg class=\"sp\" width=\"{sw}\" height=\"{sh}\" style=\"overflow:visible\">{markup}</svg>");
        // The front face: the text inside its top bevel, projected by the camera, behind the crest of its bevel as a shape's.
        var sunk = camera.Flat || topWidth <= 0.01 ? 0 : Solid.Sunk(topHeight, topProfile);
        var clip = "";
        if (topWidth > 0.01)
        {
            var id = $"t3{++litFilters}";
            clip = $"<defs><clipPath id=\"{id}\"><path d=\"{Solid.PathData(face)}\" fill-rule=\"evenodd\"/></clipPath></defs>";
            textMarkup = $"{clip}<g clip-path=\"url(#{id})\">{textMarkup}</g>";
        }
        // The front face is lit like the rest of the body (its normal faces the front), translucent with a translucent
        // material like a shape's.
        var frontView = camera.View((0, 0, 0));
        var opacity = lighting.OpacityAt((0, 0, 1), frontView);
        var textDefs = new StringBuilder();
        var lit = LitFilter(Lighting.Through(lighting.Shade((0, 0, 1), frontView), opacity), textDefs, glyphs.Count > 0 ? glyphs.Average(g => g.Color.A) : 1);
        textMarkup = $"<defs>{textDefs}</defs><g filter=\"url(#{lit})\"{(opacity < 1 ? $" opacity=\"{Units.Css4(opacity)}\"" : "")}>{textMarkup}</g>";
        result.Append($"<div class=\"sp\" style=\"width:{Units.Css(pw)}px;height:{Units.Css(ph)}px;transform:{Projection(camera with { Offset = camera.Offset - sunk }, sceneWidth, sceneHeight, 0, false, false)}\">" +
                      $"<svg width=\"{sw}\" height=\"{sh}\" style=\"overflow:visible\">{textMarkup}</svg></div>");
        if (solid.OverlayMarkup() is { Length: > 0 } overlay)
            result.Append($"<svg class=\"sp\" width=\"{sw}\" height=\"{sh}\" style=\"overflow:visible\">{overlay}</svg>");
        return result.ToString();

        static double Area(List<(double X, double Y)> outline)
        {
            var sum = 0.0;
            for (var i = 0; i < outline.Count; i++)
            {
                var (a, b) = (outline[i], outline[(i + 1) % outline.Count]);
                sum += a.X * b.Y - b.X * a.Y;
            }
            return sum / 2;
        }
    }

    /// <summary>The color of a body's contour (a:contourClr), black without one.</summary>
    RgbColor ContourColor(XElement? shape3d) => (shape3d?.Element(Ns.A + "contourClr") is { } color ? slide.Colors.ResolveChild(color) : null) ?? RgbColor.Black;

    /// <summary>A bevel's width, height and profile in pixels: at most half the shape's smaller side wide (measured).</summary>
    static (double Width, double Height, double[] Profile) Bevel3D(XElement? bevel, double w, double h)
    {
        var profile = BevelProfiles.Get(bevel?.Str("prst"));
        if (bevel == null)
            return (0, 0, profile);
        var width = Math.Min(Units.ToPx(bevel.Long("w") ?? 76200), Math.Min(w, h) / 2);
        var height = Units.ToPx(bevel.Long("h") ?? 76200);
        return width > 0.01 && height > 0.01 ? (width, height, profile) : (0, 0, profile);
    }

    /// <summary>The 3D shape properties: its own a:sp3d, else the ones of the theme effect style it refers to.</summary>
    XElement? Shape3D(List<PartElement> chain, XElement? style)
    {
        foreach (var s in chain)
        {
            if (SpPr(s.Element)?.Element(Ns.A + "sp3d") is { } own)
                return own;
        }
        var index = style?.Element(Ns.A + "effectRef").Int("idx") ?? 0;
        return index >= 1 && index <= slide.Theme.EffectStyles.Count ? slide.Theme.EffectStyles[index - 1].Element(Ns.A + "sp3d") : null;
    }

    /// <summary>The 3D scene of a shape: its own a:scene3d, else the one of the theme effect style it refers to.</summary>
    XElement? Scene3D(List<PartElement> chain, XElement? style)
    {
        foreach (var s in chain)
        {
            if (SpPr(s.Element)?.Element(Ns.A + "scene3d") is { } own)
                return own;
        }
        var index = style?.Element(Ns.A + "effectRef").Int("idx") ?? 0;
        return index >= 1 && index <= slide.Theme.EffectStyles.Count ? slide.Theme.EffectStyles[index - 1].Element(Ns.A + "scene3d") : null;
    }

    static readonly XNamespace P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";

    /// <summary>Extensions of media files a linked video or sound may point to; other web addresses are web players.</summary>
    static readonly HashSet<string> MediaExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".mp4", ".m4v", ".mov", ".webm", ".ogv", ".ogg", ".mkv", ".avi", ".wmv", ".mpg", ".mpeg", ".mp3", ".m4a", ".aac", ".wav", ".wma", ".flac", ".opus",
    };

    /// <summary>
    /// The sign over a picture of <paramref name="width"/> × <paramref name="height"/> pixels without its picture (an
    /// a:blip naming none, or a part the package lacks; in Word also a linked file it does not find), or null:
    /// PowerPoint's see PowerPointSign, worded in Office's language by PowerPoint and in the viewer's by the player;
    /// Word's see MissingPictureItem. <paramref name="grid"/> is where the picture stands on the slide's pixels (Grid).
    /// LibreOffice prints none for a linked one (fs:unsigned), nor for any in a sheet.
    /// </summary>
    MissingPictureItem? MissingPicture(XElement pic, string part, double width, double height, (double X, double Y)? grid)
    {
        var blip = pic.Element(Ns.P + "blipFill")?.Element(Ns.A + "blip");
        if (blip?.Attribute(Docx.Wml.Own + "unsigned") != null || slide.Presentation is { Excel: true, OpenDocument: true })
            return null;
        var id = blip?.Descendants(Ns.Asvg + "svgBlip").FirstOrDefault()?.Attribute(Ns.R + "embed")?.Value
                 ?? blip?.Attribute(Ns.R + "embed")?.Value ?? blip?.Attribute(Ns.R + "link")?.Value;
        var package = slide.Presentation.Package;
        var german = System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName == "de";
        if (id != null && package.Relationship(part, id) is { } rel && (rel.External || package.Exists(rel.Target)))
        {
            // Word's sign for a linked picture it does not find, a path on a disk of another machine: on white in a
            // 0.14 pt black frame its icon and the message in 1.2 pt Tahoma, in Office's language (docx/external/
            // libreoffice/extras-ooxmlexport/FileWithInvalidImageLink: a GIF linked on F:, the message in three lines).
            if (slide.Presentation.Word && rel.External && blip?.Attribute(Ns.R + "embed") == null
                && !(Uri.TryCreate(rel.Target, UriKind.Absolute, out var linked) && linked.Scheme is "http" or "https"))
                return new MissingPictureItem(width, height, german
                    ? "Das verknüpfte Bild kann nicht angezeigt werden. Möglicherweise wurde die Datei verschoben, umbenannt oder gelöscht. Stellen Sie sicher, dass die Verknüpfung auf die korrekte Datei und den korrekten Speicherort zeigt."
                    : "The linked image cannot be displayed. The file may have been moved, renamed, or deleted. Verify that the link points to the correct file and location.");
            return null;
        }
        // Word's sign for an embedded picture whose part the package lacks, or whose a:blip names none: the same frame
        // and icon, its own message (docx/external/libreoffice/extras-ooxmlimport/tdf115883: media/image1.png missing;
        // extras-ooxmlexport/fdo83057, tdf148671: an empty a:blip).
        if (slide.Presentation.Word && (id != null && package.Relationship(part, id) is { External: false } || id == null && blip != null))
            return new MissingPictureItem(width, height, german
                ? "Das Bild kann nicht angezeigt werden. Dieser Computer verfügt möglicherweise über zu wenig Arbeitsspeicher, um das Bild zu öffnen, oder das Bild ist beschädigt. Starten Sie den Computer neu, und öffnen Sie dann erneut die Datei. Wenn weiterhin das rote x angezeigt wird, müssen Sie das Bild möglicherweise löschen und dann erneut einfügen."
                : "The image cannot be displayed. Your computer may not have enough memory to open the image, or the image may have been corrupted. Restart your computer, and then open the file again. If the red x still appears, you may have to delete the image and then insert it again.");
        // A picture of imported content (an RTF chunk's) comes as a data URI.
        if (id != null && id.StartsWith("data:", StringComparison.Ordinal))
            return null;
        // Media have content of their own.
        var nvPr = pic.Element(Ns.P + "nvPicPr")?.Element(Ns.P + "nvPr");
        if (nvPr != null && (nvPr.Elements().Any(e => e.Name.LocalName is "videoFile" or "audioFile" or "wavAudioFile" or "quickTimeFile")
                             || nvPr.Descendants(P14 + "media").Any()))
            return null;
        return PowerPointSign(width, height, grid);
    }

    /// <summary>
    /// PowerPoint's sign over a picture it cannot show, drawn on the slide's pixels at their size whatever the picture's
    /// (measured at 96 dpi on Apache POI's missing-blip-fill and on the two pictures of LibreOffice's tdf147586, 95 to
    /// 1186 pixels wide and 25 to 249 high): on white a 1-pixel #6D6D6D frame on the outermost pixels of the picture's
    /// box rounded to whole pixels; in a clip 7 pixels in from them the 14 × 16 broken-picture icon at its top left and
    /// the message on one line in 1-bit Tahoma, its baseline 17 pixels below the frame's top, cut with an ellipsis
    /// where it does not fit ("Das Bild k…" in 95 pixels). The text is GDI+'s, which reproduces all three, glyph for
    /// glyph, with an em of 10.11 to 10.21 pixels: its first stroke on the column that the picture's unrounded left
    /// edge plus 28.25 rounds to (28 or 29 pixels right of the frame); the browser's text begins three quarters of a
    /// pixel before it, where its unhinted glyphs fall best on GDI+'s.
    /// </summary>
    MissingPictureItem PowerPointSign(double width, double height, (double X, double Y)? grid)
    {
        if (grid is not var (x, y))
            return new MissingPictureItem(width, height, null);
        var device = slide.Presentation.Pixels;
        var (left, top) = (device.OnX(x, Math.Round), device.OnY(y, Math.Round));
        var (right, bottom) = (device.OnX(x + width, Math.Round), device.OnY(y + height, Math.Round));
        return new MissingPictureItem(width, height, null)
        {
            Box = (left - x, top - y, right - left, bottom - top),
            TextLeft = device.OnX(x + 28.25, Math.Round) - left - 0.75,
        };
    }

    /// <summary>
    /// The audio or video of a picture (catalog: picture.media): an HTML media element over the poster picture,
    /// hidden until the player plays it. The p14:media part is preferred; trimming and fades travel as data
    /// attributes.
    /// </summary>
    string Media(XElement pic, string part)
    {
        var nvPr = pic.Element(Ns.P + "nvPicPr")?.Element(Ns.P + "nvPr");
        if (nvPr == null)
            return "";
        var file = nvPr.Elements().FirstOrDefault(e => e.Name.LocalName is "videoFile" or "audioFile" or "wavAudioFile" or "quickTimeFile");
        var media = nvPr.Descendants(P14 + "media").FirstOrDefault();
        if (file == null && media == null)
            return "";
        var video = file?.Name.LocalName is "videoFile" or "quickTimeFile";
        var package = slide.Presentation.Package;
        string? source = null;
        foreach (var id in new[] { media?.Attribute(Ns.R + "embed")?.Value, file?.Attribute(Ns.R + "link")?.Value, file?.Attribute(Ns.R + "embed")?.Value })
        {
            if (string.IsNullOrEmpty(id) || package.Relationship(part, id) is not { } rel)
                continue;
            if (rel.External)
            {
                if (Uri.TryCreate(rel.Target, UriKind.Absolute, out var uri) && uri.Scheme is "http" or "https")
                {
                    // An online video (Insert > Online video: a link to a web player such as YouTube's embed page)
                    // plays in a frame, loaded only when it plays.
                    if (video && !MediaExtensions.Contains(Path.GetExtension(uri.AbsolutePath)))
                        return $"<iframe class=\"fs-media\" data-src=\"{System.Net.WebUtility.HtmlEncode(rel.Target)}\" " +
                               "allow=\"autoplay; encrypted-media; picture-in-picture; fullscreen\" allowfullscreen referrerpolicy=\"strict-origin-when-cross-origin\"></iframe>";
                    source = rel.Target;
                }
            }
            else if (package.Exists(rel.Target))
            {
                // The file's own media type (a:videoFile/a:audioFile contentType), else the package's.
                var type = file?.Str("contentType") is { Length: > 0 } declared ? declared : package.ContentType(rel.Target);
                if (string.IsNullOrEmpty(type) || type == "application/octet-stream")
                    type = video ? "video/mp4" : "audio/mpeg";
                source = $"data:{type};base64,{Convert.ToBase64String(package.ReadBytes(rel.Target))}";
            }
            if (source != null)
                break;
        }
        if (source == null)
            return "";
        var attributes = new StringBuilder();
        if (media?.Element(P14 + "trim") is { } trim)
        {
            if (trim.Str("st") is { } st) attributes.Append($" data-trim-start=\"{System.Net.WebUtility.HtmlEncode(st)}\"");
            if (trim.Str("end") is { } end) attributes.Append($" data-trim-end=\"{System.Net.WebUtility.HtmlEncode(end)}\"");
        }
        if (media?.Element(P14 + "fade") is { } fade)
        {
            if (fade.Str("in") is { } fadeIn) attributes.Append($" data-fade-in=\"{System.Net.WebUtility.HtmlEncode(fadeIn)}\"");
            if (fade.Str("out") is { } fadeOut) attributes.Append($" data-fade-out=\"{System.Net.WebUtility.HtmlEncode(fadeOut)}\"");
        }
        // Bookmarks (p14:bmkLst): named times that start animations (catalog: animation.media).
        var bookmarks = media?.Element(P14 + "bmkLst")?.Elements(P14 + "bmk")
            .Select(b => new System.Text.Json.Nodes.JsonObject { ["n"] = b.Str("name") ?? "", ["t"] = double.TryParse(b.Str("time"), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var t) ? t : 0 })
            .ToList();
        if (bookmarks is { Count: > 0 })
            attributes.Append($" data-bookmarks=\"{System.Net.WebUtility.HtmlEncode(new System.Text.Json.Nodes.JsonArray(bookmarks.ToArray<System.Text.Json.Nodes.JsonNode?>()).ToJsonString())}\"");
        // Caption and subtitle tracks (p173:tracksInfo): WebVTT files the video shows over itself.
        var tracks = new StringBuilder();
        foreach (var track in nvPr.Descendants().Where(e => e.Name.LocalName == "track" && e.Parent?.Name.LocalName == "trackLst"))
        {
            if (track.Attribute(Ns.R + "id")?.Value is not { Length: > 0 } trackId || package.Relationship(part, trackId) is not { External: false } trackRel
                || !package.Exists(trackRel.Target))
                continue;
            var kind = track.Str("type") is "subtitles" ? "subtitles" : "captions";
            var language = track.Str("lang") is { Length: > 0 } lang ? $" srclang=\"{System.Net.WebUtility.HtmlEncode(lang)}\"" : "";
            var label = track.Str("label") is { Length: > 0 } name ? $" label=\"{System.Net.WebUtility.HtmlEncode(name)}\"" : "";
            tracks.Append($"<track kind=\"{kind}\" src=\"data:text/vtt;base64,{Convert.ToBase64String(package.ReadBytes(trackRel.Target))}\"{language}{label}{(tracks.Length == 0 ? " default" : "")}>");
        }
        var tag = video ? "video" : "audio";
        return $"<{tag} class=\"fs-media\" src=\"{System.Net.WebUtility.HtmlEncode(source)}\" preload=\"metadata\" playsinline{attributes}>{(video ? tracks.ToString() : "")}</{tag}>";
    }

    /// <summary>What draws the chart of a part.</summary>
    internal Charts.ChartRenderer Chart(string part, bool marks = false) => new(slide, paint, text, part) { Marked = marks };

    /// <summary>Graphic frames: SmartArt, charts and tables (OLE objects follow).</summary>
    void RenderGraphicFrame(XElement frame, string part, List<SceneItem> items, Placement placement, bool isSlide)
    {
        var xfrm = frame.Element(Ns.P + "xfrm");
        var data = frame.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData");
        if (xfrm?.Element(Ns.A + "ext") == null || data == null)
            return;

        // A group's effects leave charts, diagrams and tables in it alone (measured: a chart and a diagram beside a rectangle,
        // which has the group's glow and shadow by itself).
        if ((gathered != null || copy != Copy.None) && data.Elements().Any(e => e.Name.LocalName is "relIds" or "chart" or "tbl"))
        {
            if (copy is Copy.Picture or Copy.Caster)
                return;
            var (group, shown) = (gathered, copy);
            (gathered, copy) = (null, Copy.None);
            RenderGraphicFrame(frame, part, items, placement, isSlide);
            (gathered, copy) = (group, shown);
            return;
        }

        if (data.Elements().FirstOrDefault(e => e.Name.LocalName == "relIds") is { } relIds)
        {
            RenderDiagram(relIds, frame, part, items, placement, isSlide);
            return;
        }

        // A locked canvas (lc:lockedCanvas, catalog: shape.group): its DrawingML shapes drawn like a picture of
        // them, the box around them stretched over the frame with their lines and text (measured: shapes, lines and
        // text grow and shrink with the frame; the canvas's own group transform is not used).
        if (data.Elements().FirstOrDefault(e => e.Name.LocalName == "lockedCanvas") is { } canvas)
        {
            var group = FromCanvas(canvas);
            // The shapes' own boxes, a turned shape's its geometry's as turned (flipped first); those in groups mapped
            // through their groups (docx/external/libreoffice/extras-ooxmlimport/fdo43641: a rectangle and a
            // connector in a group of the canvas reaching past them, the box around the two stretched over the frame,
            // not the group's; docx/local/lcv-*, lcw-*: two shapes stretched over frames of other sizes and shapes,
            // offset, in a stretching group, the canvas's own transform unused; a rectangle turned by 30, 60, 90 and
            // 308 degrees by its turned corners, an ellipse turned by 45 by its curve, a text box's text not counted).
            static List<(double X, double Y, double W, double H)> Boxes(XElement container)
            {
                var result = new List<(double X, double Y, double W, double H)>();
                foreach (var e in container.Elements())
                {
                    var x = (e.Element(Ns.P + "spPr") ?? e.Element(Ns.P + "grpSpPr"))?.Element(Ns.A + "xfrm") ?? e.Element(Ns.P + "xfrm");
                    if (x?.Element(Ns.A + "ext") == null)
                        continue;
                    var (bx, by, bw, bh, turn, flipH, flipV) = ReadTransform(x);
                    if (e.Name.LocalName != "grpSp")
                    {
                        result.Add(Math.Abs(Math.IEEERemainder(turn, 360)) < 1e-9 ? (bx, by, bw, bh) : TurnedBounds(SpPr(e), bx, by, bw, bh, turn, flipH, flipV));
                        continue;
                    }
                    var (chOff, chExt) = (x.Element(Ns.A + "chOff"), x.Element(Ns.A + "chExt"));
                    var (cw, ch) = (chExt.Long("cx") ?? 0, chExt.Long("cy") ?? 0);
                    var (ox, oy) = cw > 0 && ch > 0 ? (chOff.Long("x") ?? 0, chOff.Long("y") ?? 0) : (0L, 0L);
                    var (sx, sy) = (cw > 0 ? bw / cw : 1, ch > 0 ? bh / ch : 1);
                    result.AddRange(Boxes(e).Select(b => (bx + (b.X - ox) * sx, by + (b.Y - oy) * sy, b.W * sx, b.H * sy)));
                }
                return result;
            }
            var boxes = Boxes(group);
            if (boxes.Count == 0)
                return;
            var (cx0, cy0) = (boxes.Min(b => b.X), boxes.Min(b => b.Y));
            var (cw, ch) = (Math.Max(1, boxes.Max(b => b.X + b.W) - cx0), Math.Max(1, boxes.Max(b => b.Y + b.H) - cy0));
            var (fx, fy, fw, fh, _, _, _) = ReadTransform(xfrm);
            group.Element(Ns.P + "grpSpPr")?.Remove();
            group.AddFirst(new XElement(Ns.P + "grpSpPr", new XElement(Ns.A + "xfrm",
                new XElement(Ns.A + "off", new XAttribute("x", (long)fx), new XAttribute("y", (long)fy)),
                new XElement(Ns.A + "ext", new XAttribute("cx", (long)cw), new XAttribute("cy", (long)ch)),
                new XElement(Ns.A + "chOff", new XAttribute("x", (long)cx0), new XAttribute("y", (long)cy0)),
                new XElement(Ns.A + "chExt", new XAttribute("cx", (long)cw), new XAttribute("cy", (long)ch)))));
            var content = new List<SceneItem>();
            RenderGroup(group, part, content, placement, isSlide: false);
            var (sx, sy) = (fw / cw, fh / ch);
            var (px, py, _, _) = placement.Map(fx, fy, fw, fh);
            var origin = ToPx(placement.Transform.Then(Matrix.Translate(px, py)));
            var (ox, oy) = (origin.E, origin.F);
            items.Add(new BoxItem(null, new Matrix(sx, 0, 0, sy, ox * (1 - sx), oy * (1 - sy)), "", content));
            return;
        }

        // OLE objects (catalog: picture.ole): PowerPoint stores a picture of the object, usually an EMF; PowerPoint 2007
        // only in the slide's VML drawing (catalog: legacy.vml).
        if (data.Element(Ns.P + "oleObj") is { } ole)
        {
            if (ole.Element(Ns.P + "pic") is { } preview)
                RenderShape(WithFrameTransform(preview, xfrm), part, items, placement, isSlide: true);
            else if (LegacyDrawing.Find(slide.Presentation, part, ole.Str("spid")) is { } legacy)
            {
                var (x, y, w, h, _, _, _) = ReadTransform(xfrm);
                var frameId = NonVisual(frame)?.Str("id") ?? "0";
                RenderShape(LegacyDrawing.Element(legacy, frameId, NonVisual(frame)?.Str("name") ?? "", (x, y, w, h)), legacy.Part, items, placement, isSlide);
            }
            return;
        }

        // A legacy drawing (com:legacyDrawing, catalog: legacy.vml): the organization charts and diagrams of PowerPoint
        // 2002 and 2003, kept in the slide's VML drawing, converted as Word's VML, in the frame's box (POI's
        // PPTWithAttachments: an org chart of rounded boxes, elbow connectors and a node's text that was left out).
        if (data.Elements().FirstOrDefault(e => e.Name.LocalName == "legacyDrawing") is { } legacyDrawing
            && LegacyDrawing.Shape(slide.Presentation, part, legacyDrawing.Str("spid")) is var (vmlPart, container))
        {
            var (x, y, w, h, _, _, _) = ReadTransform(xfrm);
            if (Docx.Drawings.FromVml(container, x / Units.EmuPerPoint, y / Units.EmuPerPoint, w / Units.EmuPerPoint, h / Units.EmuPerPoint, slide.Presentation.FontLocator) is { } converted)
                RenderTree(new XElement(Ns.P + "spTree", converted), vmlPart, items, placement, isSlide: false);
            return;
        }

        if ((data.Element(Ns.C + "chart") ?? data.Element(Charts.ChartExModel.Cx + "chart"))?.Attribute(Ns.R + "id") is { } chartId
            && slide.Presentation.Package.Relationship(part, chartId.Value) is { External: false } chartRel)
        {
            var (x, y, w, h, _, _, _) = ReadTransform(xfrm);
            var (bx, by, bw, bh) = placement.Map(x, y, w, h);
            var matrix = placement.Transform.Then(LocalMatrix(bx, by, bw, bh, 0, false, false));
            var (pw, ph) = (Units.ToPx(bw), Units.ToPx(bh));
            var svg = Chart(chartRel.Target).Render(bw / Units.EmuPerPoint, bh / Units.EmuPerPoint, Units.ToPx(matrix.E), Units.ToPx(matrix.F));
            items.Add(Framed(pw, ph, ToPx(matrix), Accessibility(frame, isSlide, part), svg));
            // Shapes drawn on the chart (c:userShapes, catalog: chart.userShapes), placed by their anchors.
            var package = slide.Presentation.Package;
            if (package.FirstRelationship(chartRel.Target, "chartUserShapes")?.Target is { } shapesPart && package.Exists(shapesPart))
            {
                var outside = textDefaults;
                textDefaults = ElevenPoints();
                // They are cut at the chart's frame (measured in PowerPoint: libreoffice/chart2/tdf106217, an ellipse whose
                // 6 pt line and shadow reach 4 px below the frame end at its bottom edge, the pixel row it starts in drawn;
                // Excel and Word do the same with turned shapes and groups that stand out).
                var onChart = new List<SceneItem>();
                RenderUserShapes(slide.Presentation.Load(shapesPart).Root, shapesPart, onChart, placement, (x, y, w, h));
                if (matrix.B == 0 && matrix.C == 0 && matrix.A > 0 && matrix.D > 0)
                    items.Add(new ClipItem(matrix.E / Units.EmuPerPoint, matrix.F / Units.EmuPerPoint,
                        bw * matrix.A / Units.EmuPerPoint, bh * matrix.D / Units.EmuPerPoint, onChart));
                else
                    items.AddRange(onChart);
                textDefaults = outside;
            }
            return;
        }

        if (data.Element(Ns.A + "tbl") is { } table)
        {
            var (x, y, w, h, rotation, flipH, flipV) = ReadTransform(xfrm);
            var (bx, by, bw, bh) = placement.Map(x, y, w, h, rotation);
            text.Grid = Grid(placement.OnSlide(placement.Transform.Then(LocalMatrix(bx, by, bw, bh, rotation, flipH, flipV)))) is var (left, top) ? new FramePlace(left, top) : null;
            text.StandIn(part);
            text.Lowered = slide.Presentation.Pixels.Letters;
            var (drawn, width, height) = Tables.Render(table);
            (text.Grid, text.Lowered) = (null, 1);
            var matrix = placement.Transform.Then(LocalMatrix(bx, by, Math.Max(bw, width * Units.EmuPerPixel), Math.Max(bh, height * Units.EmuPerPixel), rotation, flipH, flipV));
            // On device pixels that map text and tables apart from shapes (PixelGrid.Text), scaled about the slide's corner.
            var scale = slide.Presentation.Pixels.Text;
            if (scale != 1)
                matrix = matrix with { A = matrix.A * scale, B = matrix.B * scale, C = matrix.C * scale, D = matrix.D * scale, E = matrix.E * scale, F = matrix.F * scale };
            items.Add(Framed(width, height, ToPx(matrix), Accessibility(frame, isSlide, part), drawn));
        }
    }

    /// <summary>
    /// Where a box with this transform (EMU) stands on the slide in pixels, where it is only moved; null where it is turned, scaled
    /// or flipped, or lies on a Word page.
    /// </summary>
    (double X, double Y)? Grid(Matrix m) =>
        !slide.Presentation.Word && Math.Abs(m.A - 1) < 1e-9 && Math.Abs(m.B) < 1e-9 && Math.Abs(m.C) < 1e-9 && Math.Abs(m.D - 1) < 1e-9
            ? (Units.ToPx(m.E), Units.ToPx(m.F)) : null;

    /// <summary>The transform keeps horizontal and vertical lines horizontal and vertical (rotations by multiples of 90°).</summary>
    static bool IsAxisAligned(Matrix m) =>
        (Math.Abs(m.B) < 1e-9 && Math.Abs(m.C) < 1e-9) || (Math.Abs(m.A) < 1e-9 && Math.Abs(m.D) < 1e-9);

    /// <summary>All corners of a path of horizontal and vertical lines lie on the sides of its shape's box.</summary>
    static bool OnBox(EvaluatedPath path, double w, double h)
    {
        const double near = 1e-6;
        return path.Segments.All(s => s.Values.Length < 2
            || (Math.Abs(s.Values[0]) < near || Math.Abs(s.Values[0] - w) < near) && (Math.Abs(s.Values[1]) < near || Math.Abs(s.Values[1] - h) < near));
    }

    /// <summary>The path consists of horizontal and vertical straight segments only.</summary>
    static bool IsRectilinear(EvaluatedPath path)
    {
        (double X, double Y)? last = null;
        foreach (var segment in path.Segments)
        {
            switch (segment.Command)
            {
                case 'M':
                    last = (segment.Values[0], segment.Values[1]);
                    break;
                case 'L':
                    var point = (X: segment.Values[0], Y: segment.Values[1]);
                    if (last is { } p && Math.Abs(p.X - point.X) > 1e-6 && Math.Abs(p.Y - point.Y) > 1e-6)
                        return false;
                    last = point;
                    break;
                case 'Z':
                    break;
                default:
                    return false;
            }
        }
        return path.Segments.Count > 1;
    }

    /// <summary>
    /// The width PowerPoint draws an outline with: whole pixels, at least one (measured with local/lw-probe at the
    /// references' 96 dpi: 0.25 to 1 pt draw 1 px, 1.25 and 1.5 pt 2 px, 2 and 2.25 pt 3 px, 3 pt 4 px; rectangles,
    /// lines, ellipses and rounded rectangles alike).
    /// </summary>
    static double PixelWidth(Outline outline) => Math.Max(1, Math.Floor(Units.ToPx(outline.WidthEmu) + 0.5));

    /// <summary>
    /// How much of its first pixel the outline of a curved path (OnPixels) two pixels wide or more leaves out on its
    /// low sides, its left and top ones: PowerPoint's antialiasing misses one sample there, 1/8 along a row and 1/4
    /// down a column (measured with rounded rectangles of 1 to 3 px at eighth-pixel offsets, any line cap: their sides
    /// cover 7/8 and 3/4 of that pixel, the pixel at the high side wholly, 1 px outlines and rectangles every pixel
    /// wholly); drawn as the outline that much thinner, moved by half of it.
    /// </summary>
    const double CurvedLowSide = 3 / 16.0;

    static bool Curved(EvaluatedPath path) => path.Segments.Any(s => s.Command is 'A' or 'C' or 'Q');

    /// <summary>
    /// The paths of a shape that is not turned as PowerPoint draws them, laid out in its box of whole pixels (OnPixels), in the coordinates of the
    /// box it has: guides that depend on the shorter side then follow the rounded one (measured with plus, corner and frame: their inner edges lie on
    /// whole pixels where the rounded side's share is whole).
    /// </summary>
    static List<EvaluatedPath> InPixelBox(GeometryDefinition definition, IEnumerable<Guide>? adjustments, EvaluatedGeometry geometry, double width, double height, Matrix toSlide)
    {
        if (definition.Guides.Count == 0 || width <= 0 || height <= 0)
            return geometry.Paths;
        double Side(double start, double along) => Math.Abs(Math.Floor(start + along + 0.5) - Math.Floor(start + 0.5));
        var (w, h) = (Units.ToPx(width), Units.ToPx(height));
        var upright = Math.Abs(toSlide.B) < 1e-9;
        var (seenW, seenH) = upright ? (Side(toSlide.E, toSlide.A * w), Side(toSlide.F, toSlide.D * h)) : (Side(toSlide.F, toSlide.B * w), Side(toSlide.E, toSlide.C * h));
        (seenW, seenH) = (Math.Max(seenW, 1), Math.Max(seenH, 1));
        if (Math.Abs(seenW - w) < 1e-6 && Math.Abs(seenH - h) < 1e-6)
            return geometry.Paths;
        var (kx, ky) = (w / seenW, h / seenH);
        return GeometryEvaluator.Evaluate(definition, seenW * Units.EmuPerPixel, seenH * Units.EmuPerPixel, adjustments).Paths.Select(path => path with
        {
            Segments = path.Segments.Select(s => s.Command == 'A'
                ? new PathSegment('A', [s.Values[0] * kx, s.Values[1] * ky, s.Values[2], s.Values[3], s.Values[4], s.Values[5] * kx, s.Values[6] * ky])
                : new PathSegment(s.Command, s.Values.Select((v, i) => v * (i % 2 == 0 ? kx : ky)).ToArray())).ToList(),
        }).ToList();
    }

    /// <summary>
    /// The outline of a shape that is not turned on PowerPoint's pixels: every edge rounded to the nearest pixel
    /// boundary (half up) on its own, the right and bottom ones too, a stroke of <paramref name="width"/> whole pixels
    /// then covering floor(width / 2) pixels before the boundary and the rest after it (measured with local/lw-probe:
    /// a 1 px line on the row after the rounded edge, 2 px on both sides, 3 px one before and two after). The edges rounded so are
    /// those of the shape's box (<paramref name="box"/>, its width and height), a side that is not nothing at least a pixel long (measured with lines,
    /// rectangles and ellipses 0.01 to 1.6 px high: a line then slopes by the whole pixel, a filled rectangle covers one row); the path is
    /// stretched with it (measured: the sides of a rounded rectangle are as sharp as a rectangle's,
    /// LibreOffice's oox/theme even on its right and bottom; an ellipse sits where its box does). Level and upright pieces that do not lie on the box are then
    /// drawn where its antialiasing samples see them, an eighth of a pixel across and a quarter down (measured with
    /// 64 bent lines in all 16 positions, turned and mirrored, and with twelve presets of such lines, outlined and filled). A
    /// <paramref name="connector"/>, an element of its own beside the shapes (p:cxnSp), is never stretched, only moved so that the left and the top of
    /// its box lie on whole pixels (measured with 96 bent ones at four widths, with arrowheads and without, each segment within a sample; the
    /// same lines as shapes are stretched; LibreOffice's fdo47434, connectors sloping by 0.02 px over 210 px, keep their slope). A curved path's outline of two pixels or more moves by half of what it
    /// leaves out on its low sides (CurvedLowSide). On device pixels of their own (<paramref name="device"/>, PixelGrid)
    /// PowerPoint places the outline so on the slide's pixels first and then maps it onto the device's, where its
    /// band's edges lie on the next of its antialiasing samples, a quarter's top down a column and an eighth's left along
    /// a row (measured with probe decks of rectangles at 1058.33 by 793.67 px, drawn at 1058 by 794: an outline at 60.3 px
    /// on row 60 covers 3/4 of it and 1/4 of the next, at 380.3 px half of each; LibreOffice's tdf149551_TextRot and
    /// trailing-paragraphs). A width of 0 places the edges of a fill so.
    /// </summary>
    static EvaluatedPath OnPixels(EvaluatedPath path, Matrix toSlide, double width, (double W, double H) box, PixelGrid device = default, bool connector = false)
    {
        var fromSlide = toSlide.Invert();
        var shift = width % 2 == 1 ? 0.5 : 0;
        double SnapX(double v) => device.SampledX(Math.Floor(v + 0.5) + shift, width);
        double SnapY(double v) => device.SampledY(Math.Floor(v + 0.5) + shift, width);
        (double X, double Y) Map(Matrix m, double x, double y) => (m.A * x + m.C * y + m.E, m.B * x + m.D * y + m.F);
        // The box on the slide, its edges rounded, and the stretch that takes the path along (per axis: the shape is not
        // turned); a side that would round to nothing keeps its length and moves.
        var (x0, y0) = Map(toSlide, 0, 0);
        var (x1, y1) = Map(toSlide, box.W, box.H);
        (double Edge, double Rounded, double Scale) Axis(double a, double b, Func<double, double> snap)
        {
            var (low, high) = (Math.Min(a, b), Math.Max(a, b));
            var size = snap(high) - snap(low);
            return (low, snap(low), high - low > 1e-9 && !connector ? Math.Max(size, 1) / (high - low) : 1);
        }
        var (edgeX, roundedX, kx) = Axis(x0, x1, SnapX);
        var (edgeY, roundedY, ky) = Axis(y0, y1, SnapY);
        var (dx, dy) = (0.0, 0.0);
        // A straight line that slopes by less than a sample is antialiased where PowerPoint's samples see its band, as a
        // table's border is (TableRenderer.Sampled): the band moves to them as a whole (measured: LibreOffice's fdo47434,
        // connectors sloping by 0.02 px cover 3/4 of one row and 1/4 of the next).
        if (path.Segments is [{ Command: 'M' } from, { Command: 'L' } to])
        {
            var (ax, ay) = Map(toSlide, from.Values[0], from.Values[1]);
            var (bx, by) = Map(toSlide, to.Values[0], to.Values[1]);
            var (mx, my) = (roundedX + ((ax + bx) / 2 - edgeX) * kx, roundedY + ((ay + by) / 2 - edgeY) * ky);
            var (sx, sy) = (device.X is 0 ? 1 : device.X, device.Y is 0 ? 1 : device.Y);
            if (Math.Abs(by - ay) < 0.25 && Math.Abs(bx - ax) > 1 && (my - width / 2) * sy is var top)
                dy = (Math.Ceiling(top * 4 - 1e-9) / 4 - top) / sy;
            else if (Math.Abs(bx - ax) < 0.125 && Math.Abs(by - ay) > 1 && (mx - width / 2) * sx is var start)
                dx = (Math.Ceiling(start * 8 - 1e-9) / 8 - start) / sx;
        }
        else if (width >= 2 && Curved(path))
            (dx, dy) = (CurvedLowSide / 2, CurvedLowSide / 2);
        var sampled = IsRectilinear(path) && (connector || !OnBox(path, box.W, box.H));
        (double X, double Y) Moved(double x, double y)
        {
            var (sx, sy) = Map(toSlide, x, y);
            var (px, py) = (roundedX + (sx - edgeX) * kx + dx, roundedY + (sy - edgeY) * ky + dy);
            return sampled ? Map(fromSlide, Seen(px, 8 * (device.X is 0 ? 1 : device.X)), Seen(py, 4 * (device.Y is 0 ? 1 : device.Y))) : Map(fromSlide, px, py);
        }
        // A band's or an edge's start on the next of so many samples a pixel.
        double Seen(double center, double samples) => Math.Ceiling((center - width / 2) * samples - 1e-6) / samples + width / 2;
        // Arc radii stretch with the axis they lie along in the shape (swapped where it is turned by 90°).
        var (rx, ry) = Math.Abs(toSlide.B) < 1e-9 ? (kx, ky) : (ky, kx);
        return path with
        {
            Segments = path.Segments.Select(segment =>
            {
                var v = segment.Values;
                switch (segment.Command)
                {
                    case 'A':
                        var (ex, ey) = Moved(v[5], v[6]);
                        return new PathSegment('A', [v[0] * rx, v[1] * ry, v[2], v[3], v[4], ex, ey]);
                    case 'Z':
                        return segment;
                    default:
                        var moved = new double[v.Length];
                        for (var i = 0; i + 1 < v.Length; i += 2)
                            (moved[i], moved[i + 1]) = Moved(v[i], v[i + 1]);
                        return new PathSegment(segment.Command, moved);
                }
            }).ToList(),
        };
    }

    /// <summary>A picture that takes the frame's position when it has none of its own (OLE and control previews).</summary>
    internal static XElement WithFrameTransform(XElement pic, XElement frameXfrm)
    {
        if (pic.Element(Ns.P + "spPr")?.Element(Ns.A + "xfrm")?.Element(Ns.A + "ext") != null)
            return pic;
        var copy = new XElement(pic);
        var spPr = copy.Element(Ns.P + "spPr");
        if (spPr == null)
        {
            spPr = new XElement(Ns.P + "spPr");
            copy.Add(spPr);
        }
        spPr.Element(Ns.A + "xfrm")?.Remove();
        spPr.AddFirst(new XElement(Ns.A + "xfrm", frameXfrm.Attributes(), frameXfrm.Elements()));
        return copy;
    }

    static readonly XNamespace Dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";

    /// <summary>
    /// SmartArt (catalog: smartart.drawing): PowerPoint saves the laid-out shapes in a drawing part, linked from
    /// the data model's dsp:dataModelExt. Its shapes are drawn like slide shapes into the frame, an element of its
    /// own that animations of the whole diagram change; each shape carries its model id, which animations of single
    /// shapes target (catalog: smartart.data). The data model's background (dgm:bg: fill and effects) lies behind
    /// the shapes, its outline (dgm:whole: line and effects) on top of them (measured).
    /// </summary>
    void RenderDiagram(XElement relIds, XElement frame, string part, List<SceneItem> items, Placement placement, bool isSlide)
    {
        var (x, y, w, h, _, _, _) = ReadTransform(frame.Element(Ns.P + "xfrm")!);
        var (bx, by, bw, bh) = placement.Map(x, y, w, h);
        if (DiagramShapes(relIds, part, bw, bh) is not var (shapes, shapesPart, dataModel, dataPart, styling))
            return;
        var box = placement.Transform.Then(Matrix.Translate(bx, by));
        var flat = new Placement(Matrix.Identity, 0, 0, 1, 1, 0, 0, placement.GroupFill) { Container = placement.OnSlide(box) };
        var diagramBox = new BoxItem((Units.ToPx(bw), Units.ToPx(bh)), ToPx(box), Accessibility(frame, isSlide, part), []);
        items.Add(diagramBox);

        // The diagram's own background and outline: a rectangle over the frame, each an element of its own, which
        // the animation of the diagram's background targets (a:dgm bldStep="bg").
        void Whole(bool outline)
        {
            if (DiagramGround(dataModel, bw, bh, outline) is not { } shape)
                return;
            var backgroundBox = new BoxItem((Units.ToPx(bw), Units.ToPx(bh)), null, " data-dgm-bg=\"\"", []);
            diagramBox.Items.Add(backgroundBox);
            RenderShape(shape, dataPart, backgroundBox.Items, flat, isSlide: false);
        }
        Whole(outline: false);
        // The quick style's 3D scene holds the whole diagram (measured: 3D styles turn the diagram as one).
        var inner = styling.DiagramScene is { } diagramScene && Camera.Read(diagramScene) is { Flat: false }
            ? flat with { Scene = (diagramScene, bw / 2, bh / 2) }
            : flat;
        text.InDiagram = true;
        RenderTree(shapes, shapesPart, diagramBox.Items, inner, isSlide: false);
        text.InDiagram = false;
        Whole(outline: true);
    }

    /// <summary>A diagram's own background, or its outline, as a rectangle over its frame; null where it has none.</summary>
    static XElement? DiagramGround(XElement dataModel, double width, double height, bool outline)
    {
        var formatting = dataModel.Element(dataModel.Name.Namespace + (outline ? "whole" : "bg"));
        if (formatting == null || !formatting.HasElements)
            return null;
        var spPr = new XElement(Ns.P + "spPr",
            new XElement(Ns.A + "xfrm", new XElement(Ns.A + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                new XElement(Ns.A + "ext", new XAttribute("cx", (long)Math.Round(width)), new XAttribute("cy", (long)Math.Round(height)))),
            new XElement(Ns.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ns.A + "avLst")),
            outline ? new XElement(Ns.A + "noFill") : formatting.Elements().Where(e => e.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal)),
            outline ? formatting.Element(Ns.A + "ln") : new XElement(Ns.A + "ln", new XElement(Ns.A + "noFill")),
            formatting.Element(Ns.A + "effectLst"), formatting.Element(Ns.A + "effectDag"));
        return new XElement(Ns.P + "sp",
            new XElement(Ns.P + "nvSpPr", new XElement(Ns.P + "cNvPr", new XAttribute("id", 0), new XAttribute("name", "")),
                new XElement(Ns.P + "cNvSpPr"), new XElement(Ns.P + "nvPr")), spPr);
    }

    /// <summary>
    /// The shapes a diagram is drawn with, those saved with it or, without any, laid out anew in the size given (EMU); the
    /// parts they and its data stand in, and its data and styles. Null where there is nothing to draw it by.
    /// </summary>
    (XElement Shapes, string Part, XElement DataModel, string DataPart, SmartArt.Styling Styling)? DiagramShapes(XElement relIds, string part, double width, double height)
    {
        var package = slide.Presentation.Package;
        var dataPart = relIds.Attribute(Ns.R + "dm") is { } dm ? package.Relationship(part, dm.Value)?.Target : null;
        if (dataPart == null || !package.Exists(dataPart))
            return null;
        var dataModel = slide.Presentation.Load(dataPart).Root;
        if (dataModel == null)
            return null;
        var drawingId = dataModel.Descendants(Dsp + "dataModelExt").FirstOrDefault()?.Str("relId");
        var drawingPart = drawingId != null ? package.Relationship(part, drawingId)?.Target : null;
        var tree = drawingPart != null && package.Exists(drawingPart) ? slide.Presentation.Load(drawingPart).Root?.Element(Dsp + "spTree") : null;
        // A drawing without shapes (written so by other programs) counts as none: PowerPoint lays the diagram out
        // anew (measured with LibreOffice's test decks, whose drawings are emptied).
        if (tree != null && !tree.Elements().Any(e => e.Name.LocalName is "sp" or "grpSp" or "cxnSp" or "pic" or "graphicFrame"))
            tree = null;
        XElement? DiagramPart(string attribute) =>
            relIds.Attribute(Ns.R + attribute) is { } id && package.Relationship(part, id.Value)?.Target is { } target && package.Exists(target)
                ? slide.Presentation.Load(target).Root
                : null;
        var layoutDef = DiagramPart("lo");
        // Without a saved drawing the layout engine lays the diagram out (catalog: smartart.layout).
        if (tree == null && layoutDef == null)
            return null;
        var styling = new SmartArt.Styling(DiagramPart("cs"), DiagramPart("qs"), slide.Colors);
        var model = new SmartArt.DataModel(dataModel);
        var listStyle = SmartArt.Styling.ListStyle(layoutDef);
        if (tree == null)
        {
            var root = SmartArt.Engine.Layout(layoutDef!, model, width / Units.EmuPerPoint, height / Units.EmuPerPoint, (body, room) => text.LayoutCell(body, [], room));
            return (SmartArt.Output.Shapes(root, styling, listStyle), dataPart, dataModel, dataPart, styling);
        }
        var shapes = ToPresentationMl(tree);
        Narrow(shapes);
        SmartArt.LayoutTree? layoutTree = null;
        Dictionary<string, SmartArt.LayoutNode>? bySaved = null;
        void EnsureLayoutTree()
        {
            if (layoutTree != null || layoutDef == null)
                return;
            layoutTree = new SmartArt.LayoutTree(layoutDef, model);
            bySaved = layoutTree.Root.Descendants().Prepend(layoutTree.Root).Where(n => n.Saved != null)
                .GroupBy(n => n.Saved!.Id).ToDictionary(g => g.Key, g => g.First());
        }
        // The drawing keeps the style's text color in fontRef; PowerPoint and Word draw the text in the color the color
        // definition gives the shape's style label (txFillClrLst), or the merged hidden text node's style label (e.g.
        // pyramid1/pyramid3's levelTx revTx), when it gives one (catalog: smartart.styles).
        foreach (var sp in shapes.Descendants(Ns.P + "sp"))
        {
            if (sp.Attribute("modelId") is not { } modelId || !model.Points.TryGetValue(modelId.Value, out var pres)
                || sp.Element(Ns.P + "style")?.Element(Ns.A + "fontRef") is not { } fontRef)
                continue;
            var (index, count) = (int.TryParse(pres.Prop("presStyleIdx"), out var i) ? i : 0, int.TryParse(pres.Prop("presStyleCnt"), out var c) ? c : 1);
            var textColor = styling.Color(pres.Prop("presStyleLbl"), "txFillClrLst", index, count);
            if (textColor == null && sp.Element(Ns.P + "txBody") != null && layoutDef != null)
            {
                EnsureLayoutTree();
                if (bySaved != null && bySaved.TryGetValue(modelId.Value, out var node)
                    && SmartArt.Output.TextSource(layoutTree!.Root, node) is { } textNode && textNode != node)
                {
                    var textLabel = textNode.Saved?.Prop("presStyleLbl") ?? textNode.StyleLabel;
                    var (ti, tc) = textNode.Saved is { } tp
                        ? (int.TryParse(tp.Prop("presStyleIdx"), out var ti0) ? ti0 : 0, int.TryParse(tp.Prop("presStyleCnt"), out var tc0) && tc0 > 0 ? tc0 : 1)
                        : (0, 1);
                    textColor = styling.Color(textLabel, "txFillClrLst", ti, tc);
                }
            }
            if (textColor != null)
            {
                fontRef.RemoveNodes();
                fontRef.Add(textColor);
            }
        }
        // The layout's list style formats the text by the depth of its data points, which the drawing does not keep:
        // the layout tree tells which points each shape shows.
        if (layoutDef != null && listStyle != null)
        {
            EnsureLayoutTree();
            foreach (var sp in shapes.Descendants(Ns.P + "sp"))
            {
                if (sp.Attribute("modelId") is { } modelId && bySaved != null && bySaved.TryGetValue(modelId.Value, out var node) && node.Text.Count > 0
                    && sp.Element(Ns.P + "txBody") is { } body)
                    SmartArt.Styling.ApplyListStyle(body, node.Text, listStyle);
            }
        }
        return (shapes, drawingPart!, dataModel, dataPart, styling);
    }

    /// <summary>
    /// Gives text the room its shape's preset leaves it where a diagram's saved drawing says the shape's whole box, as PowerPoint
    /// 2007 and other programs write it. PowerPoint never draws a diagram from its saved drawing but lays it out anew (measured
    /// with drawings of five versions that say other texts than their data), and that is the room it gives the text. The levels
    /// of a pyramid (trapezoids) keep theirs: the topmost one's is its whole box there, too (SmartArt.Output).
    /// </summary>
    static void Narrow(XElement shapes)
    {
        foreach (var sp in shapes.Descendants(Ns.P + "sp"))
        {
            if (sp.Element(Ns.P + "txXfrm") is not { } room || sp.Element(Ns.P + "spPr") is not { } spPr || spPr.Element(Ns.A + "xfrm") is not { } xfrm
                || spPr.Element(Ns.A + "prstGeom") is not { } preset || preset.Str("prst") is not { } name || name is "rect" or "trapezoid"
                || PresetGeometries.Get(name) is not { } definition)
                continue;
            var (x, y, w, h, turn, flipH, flipV) = ReadTransform(xfrm);
            var (tx, ty, tw, th, own, _, _) = ReadTransform(room);
            if ((tx, ty, tw, th) != (x, y, w, h) || w <= 0 || h <= 0)
                continue;
            var guides = preset.Element(Ns.A + "avLst")?.Elements(Ns.A + "gd").Select(g => new Guide(g.Str("name") ?? "", g.Str("fmla") ?? "")).ToList() ?? [];
            var geometry = GeometryEvaluator.Evaluate(definition, w, h, guides);
            var (left, top, right, bottom) = (geometry.TextLeft * Units.EmuPerPixel, geometry.TextTop * Units.EmuPerPixel, geometry.TextRight * Units.EmuPerPixel, geometry.TextBottom * Units.EmuPerPixel);
            // Its middle turns with the shape about the shape's; text turned by a quarter against the shape runs along the other side.
            var (dx, dy) = ((left + right - w) / 2 * (flipH ? -1 : 1), (top + bottom - h) / 2 * (flipV ? -1 : 1));
            var angle = turn * Math.PI / 180;
            var (cx, cy) = (x + w / 2 + dx * Math.Cos(angle) - dy * Math.Sin(angle), y + h / 2 + dx * Math.Sin(angle) + dy * Math.Cos(angle));
            var (width, height) = (Math.Max(0, right - left), Math.Max(0, bottom - top));
            if (Math.Abs(Math.IEEERemainder(own, 180)) is > 45 and <= 135)
                (width, height) = (height, width);
            room.Element(Ns.A + "off")!.ReplaceAttributes(new XAttribute("x", (long)Math.Round(cx - width / 2)), new XAttribute("y", (long)Math.Round(cy - height / 2)));
            room.Element(Ns.A + "ext")!.ReplaceAttributes(new XAttribute("cx", (long)Math.Round(width)), new XAttribute("cy", (long)Math.Round(height)));
        }
    }

    /// <summary>The diagram drawing uses its own namespace for sp, spPr, style and txBody; map it to PresentationML.</summary>
    static XElement ToPresentationMl(XElement element) =>
        new(element.Name.Namespace == Dsp ? Ns.P + element.Name.LocalName : element.Name,
            element.Attributes(),
            element.Nodes().Select(n => n is XElement e ? ToPresentationMl(e) : n));

    /// <summary>Ink (p:contentPart with an InkML part, catalog: picture.ink) drawn into the part's box.</summary>
    void RenderContentPart(XElement element, string part, List<SceneItem> items, Placement placement, bool isSlide)
    {
        var xfrm = element.Element(P14 + "xfrm") ?? element.Element(Ns.P + "xfrm");
        if (xfrm?.Element(Ns.A + "ext") == null || element.Attribute(Ns.R + "id") is not { } id)
            return;
        var package = slide.Presentation.Package;
        if (package.Relationship(part, id.Value) is not { External: false } rel || !package.Exists(rel.Target))
            return;
        var ink = slide.Presentation.Load(rel.Target);
        if (!Ink.IsInk(ink))
            return;
        var (x, y, w, h, rotation, flipH, flipV) = ReadTransform(xfrm);
        var (bx, by, bw, bh) = placement.Map(x, y, w, h, rotation);
        var matrix = placement.Transform.Then(LocalMatrix(bx, by, bw, bh, rotation, flipH, flipV));
        var (pw, ph) = (Units.ToPx(bw), Units.ToPx(bh));
        var drawn = Ink.Render(ink, pw, ph, slide.Presentation.Excel, slide.Presentation.Blends);
        if (drawn.Count == 0)
            return;
        gathered?.Points.AddRange(new[] { (0.0, 0.0), (pw, 0.0), (0.0, ph), (pw, ph) }.Select(ToPx(placement.OnSlide(matrix)).Map).Select(p => (p.X, p.Y, 0.0)));
        // The id lets animations reach the ink (p:inkTgt, or p:spTgt of the content part).
        items.Add(new BoxItem((pw, ph), ToPx(matrix), Accessibility(element, isSlide, part),
            [new WrappedItem($"<svg width=\"{Units.Css(Math.Max(pw, 1))}\" height=\"{Units.Css(Math.Max(ph, 1))}\" style=\"overflow:visible\">", drawn, "</svg>")]));
    }

    static readonly XNamespace Cdr = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing";

    /// <summary>Text defaults of the shapes being drawn, where they stand on a sheet or in a chart.</summary>
    XElement? textDefaults = slide.Presentation.Excel ? ElevenPoints() : null;

    /// <summary>
    /// Text that says no size has 11 pt in the shapes of a chart (measured in Excel, PowerPoint and Word: the letters of the
    /// chart, its c:txPr, are not passed on to it, with charts of 7, 9 and 14 pt, the last bold, slanted and red), and in those
    /// of a sheet, whatever the workbook's own font (measured with one of 14 pt).
    /// </summary>
    static XElement ElevenPoints() =>
        new(Ns.A + "lstStyle", Enumerable.Range(1, 9).Select(level => new XElement(Ns.A + $"lvl{level}pPr", new XElement(Ns.A + "defRPr", new XAttribute("sz", "1100")))));

    /// <summary>
    /// The shapes of a chart's drawing part: each anchor (relSizeAnchor: corners as fractions of the chart frame,
    /// absSizeAnchor: a corner and a size in EMU) puts its shape into the frame <paramref name="frame"/> (slide EMU);
    /// the shapes are drawn like slide shapes. An anchor holds the box a shape stands in: of one turned by 45° to 135°
    /// or by 225° to 315° its height is the width of the shape (measured in Excel, PowerPoint and Word with twenty shapes
    /// of 60 by 24 pt turned from 0° to 330°). Word goes by a group's own place and size instead, in points from the
    /// chart's corner, however large the chart is (measured with a chart of 230 by 160 pt shown at 229 by 202.5).
    /// </summary>
    void RenderUserShapes(XElement? root, string part, List<SceneItem> items, Placement placement, (double X, double Y, double W, double H) frame) =>
        RenderTree(PlacedOnChart(root, frame), part, items, placement, isSlide: false);

    /// <summary>The shapes that lie on a chart as those of a slide, each in its place.</summary>
    XElement PlacedOnChart(XElement? root, (double X, double Y, double W, double H) frame)
    {
        var tree = new XElement(Ns.P + "spTree");
        foreach (var anchor in root?.Elements() ?? [])
        {
            double Fraction(XElement? corner, string axis) => double.TryParse(corner?.Element(Cdr + axis)?.Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var v) ? v : 0;
            var from = anchor.Element(Cdr + "from");
            var (x, y) = (frame.X + Fraction(from, "x") * frame.W, frame.Y + Fraction(from, "y") * frame.H);
            double w, h;
            if (anchor.Name == Cdr + "relSizeAnchor")
            {
                var to = anchor.Element(Cdr + "to");
                (w, h) = (frame.X + Fraction(to, "x") * frame.W - x, frame.Y + Fraction(to, "y") * frame.H - y);
            }
            else if (anchor.Name == Cdr + "absSizeAnchor")
            {
                var ext = anchor.Element(Cdr + "ext");
                (w, h) = (ext.Long("cx") ?? 0, ext.Long("cy") ?? 0);
            }
            else
            {
                continue;
            }
            var shape = anchor.Elements().FirstOrDefault(e => e.Name.Namespace == Cdr && e.Name.LocalName is "sp" or "grpSp" or "pic" or "cxnSp" or "graphicFrame");
            if (shape == null)
                continue;
            var converted = FromChartDrawing(shape);
            // The anchor places the shape; its own xfrm only keeps the turn, the flips and a group's child space.
            var properties = converted.Element(Ns.P + "spPr") ?? converted.Element(Ns.P + "grpSpPr");
            var xfrm = properties?.Element(Ns.A + "xfrm") ?? converted.Element(Ns.P + "xfrm");
            if (xfrm == null && properties != null)
            {
                xfrm = new XElement(Ns.A + "xfrm");
                properties.AddFirst(xfrm);
            }
            if (xfrm == null)
                continue;
            var (off, own) = (xfrm.Element(Ns.A + "off"), xfrm.Element(Ns.A + "ext"));
            if (slide.Presentation is { Word: true, Excel: false } && shape.Name.LocalName == "grpSp" && off != null && own != null)
                (x, y, w, h) = (frame.X + (off.Long("x") ?? 0), frame.Y + (off.Long("y") ?? 0), own.Long("cx") ?? 0, own.Long("cy") ?? 0);
            else if ((((xfrm.Long("rot") ?? 0) / 60000d % 180 + 180) % 180) is >= 45 and < 135)
                (x, y, w, h) = (x + (w - h) / 2, y + (h - w) / 2, h, w);
            off?.Remove();
            own?.Remove();
            xfrm.AddFirst(new XElement(Ns.A + "off", new XAttribute("x", (long)Math.Round(x)), new XAttribute("y", (long)Math.Round(y))),
                new XElement(Ns.A + "ext", new XAttribute("cx", (long)Math.Round(w)), new XAttribute("cy", (long)Math.Round(h))));
            tree.Add(converted);
        }
        return tree;
    }

    /// <summary>
    /// A locked canvas in PresentationML names: the canvas a group (p:grpSp), its DrawingML shapes (a:sp, a:pic,
    /// a:cxnSp, a:grpSp, a:graphicFrame) and their properties as p: elements, the shape text (a:txSp/a:txBody) as
    /// p:txBody (catalog: text.body; useSpRect, the shape's own rectangle for the text, is what the shapes have anyway).
    /// </summary>
    static XElement FromCanvas(XElement element)
    {
        static XName Name(XElement e) => e.Name.LocalName switch
        {
            "lockedCanvas" => Ns.P + "grpSp",
            "sp" or "pic" or "cxnSp" or "grpSp" or "graphicFrame" or "nvSpPr" or "cNvSpPr" or "nvPicPr" or "cNvPicPr" or "nvCxnSpPr" or "cNvCxnSpPr"
                or "nvGrpSpPr" or "cNvGrpSpPr" or "nvGraphicFramePr" or "cNvGraphicFramePr" or "cNvPr" or "nvPr" or "spPr" or "grpSpPr" or "style"
                or "blipFill" when e.Name.Namespace == Ns.A || e.Name.LocalName == "lockedCanvas" => Ns.P + e.Name.LocalName,
            _ => e.Name,
        };
        var converted = new XElement(Name(element), element.Attributes());
        foreach (var node in element.Nodes())
        {
            if (node is not XElement child)
            {
                converted.Add(node);
                continue;
            }
            if (child.Name == Ns.A + "txSp")
            {
                // The text of a DrawingML shape: its body becomes the shape's p:txBody. It inherits no text styles:
                // runs without a Latin font are Arial (measured).
                if (child.Element(Ns.A + "txBody") is { } body)
                {
                    var text = new XElement(Ns.P + "txBody", body.Attributes(), body.Nodes().Select(n => n is XElement e ? new XElement(e) : n));
                    foreach (var properties in text.Descendants().Where(e => e.Name == Ns.A + "rPr" || e.Name == Ns.A + "endParaRPr"))
                    {
                        if (properties.Element(Ns.A + "latin") == null)
                            properties.Add(new XElement(Ns.A + "latin", new XAttribute("typeface", "Arial")));
                    }
                    converted.Add(text);
                }
                continue;
            }
            // Graphic frames keep their graphic in a: names; their transform is p:xfrm.
            if (child.Name == Ns.A + "xfrm" && element.Name.LocalName == "graphicFrame")
            {
                converted.Add(new XElement(Ns.P + "xfrm", child.Attributes(), child.Nodes()));
                continue;
            }
            converted.Add(child.Name == Ns.A + "graphic" ? new XElement(child) : FromCanvas(child));
        }
        return converted;
    }

    /// <summary>A shape of a chart drawing (cdr:) in PresentationML (p:) names.</summary>
    static XElement FromChartDrawing(XElement element) =>
        new(element.Name.Namespace == Cdr ? Ns.P + element.Name.LocalName : element.Name,
            element.Attributes(),
            element.Nodes().Select(n => n is XElement e ? FromChartDrawing(e) : n));

    static readonly XNamespace Adec = "http://schemas.microsoft.com/office/drawing/2017/decorative";

    /// <summary>Text markup without its run links (inside a linked shape).</summary>
    /// <summary>Marks where a backdrop's shadow takes the shape's text once it is laid out.</summary>
    const string BackdropTextToken = "\u0001backdrop-text\u0001";

    /// <summary>Marks where the reflection of a 3D body takes the shape's text once it is laid out.</summary>
    const string MirroredTextToken = "\u0001mirrored-text\u0001";

    /// <summary>A shape's items without the light on them, as its reflection shows them (measured).</summary>
    static List<SceneItem> Unlit(List<SceneItem> items) =>
        [.. items.SelectMany(IEnumerable<SceneItem> (item) => item switch
        {
            SvgGroupItem { ColorMatrix: not null } lit => Unlit(lit.Items),
            SvgGroupItem { Attributes: " data-bg=\"\"" } drawing => Unlit(drawing.Items),
            FilterItem filtered => [filtered with { Items = Unlit(filtered.Items) }],
            TransformItem moved => [moved with { Items = Unlit(moved.Items) }],
            _ => [item],
        })];

    /// <summary>Text markup as a silhouette for a shadow: without ids (the text itself keeps them), links and filters.</summary>
    static string Silhouette(string markup) =>
        System.Text.RegularExpressions.Regex.Replace(UnlinkText(markup), " (?:id|filter)=\"[^\"]*\"", "");

    static string UnlinkText(string markup) =>
        System.Text.RegularExpressions.Regex.Replace(markup, "<a(?: [^>]*)?>(?:<title>[^<]*</title>)?|</a>", "");

    /// <summary>Items without their links (see UnlinkText): a link's items stand in its place.</summary>
    static List<SceneItem> Unlinked(List<SceneItem> items)
    {
        var result = new List<SceneItem>(items.Count);
        foreach (var item in items)
        {
            if (item is WrappedItem { After: "</a>" } link && link.Before.StartsWith("<a", StringComparison.Ordinal))
            {
                result.AddRange(Unlinked(link.Items));
                continue;
            }
            if (item is MarkupItem markup)
            {
                result.Add(new MarkupItem(UnlinkText(markup.Html)));
                continue;
            }
            if (item switch
                {
                    SvgGroupItem group => group.Items, TransformItem transformed => transformed.Items, FilterItem filtered => filtered.Items,
                    FilterCopyItem copied => copied.Items, ReflectionItem reflected => reflected.Items, RotatedItem rotated => rotated.Items,
                    WrappedItem wrapped => wrapped.Items, _ => null,
                } is { } children)
            {
                var inner = Unlinked(children);
                children.Clear();
                children.AddRange(inner);
            }
            result.Add(item);
        }
        return result;
    }

    static XElement? NonVisual(XElement shape) =>
        shape.Elements().FirstOrDefault(e => e.Name.LocalName.StartsWith("nv", StringComparison.Ordinal))?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvPr");

    static bool IsHidden(XElement shape) => NonVisual(shape).Bool("hidden") == true;

    /// <summary>
    /// Shape id for the player (slide shapes only; ids repeat across master and layout) and accessibility
    /// attributes: alt text, title, decorative shapes hidden from assistive technology (catalog: shape.accessibility).
    /// </summary>
    string Accessibility(XElement shape, bool isSlide, string part)
    {
        // A copy for what a group's effects draw is nothing to find or to read.
        if (copy is Copy.Picture or Copy.Caster)
            return "";
        // SmartArt shapes carry their model id, which animations of single diagram shapes target (catalog: smartart.data).
        var model = shape.Str("modelId") is { } modelId ? $" data-mid=\"{System.Net.WebUtility.HtmlEncode(modelId)}\"" : "";
        var c = NonVisual(shape);
        if (c == null)
            return model;
        var sb = new StringBuilder(model);
        if (isSlide && c.Str("id") is { } id)
            sb.Append($" data-id=\"{System.Net.WebUtility.HtmlEncode(id)}\"");
        if (isSlide && Morph != null && c.Str("name") is { Length: > 0 } name)
        {
            sb.Append($" data-name=\"{System.Net.WebUtility.HtmlEncode(name)}\"");
            // The geometry, so that morph knows when to turn one outline into another.
            var spPr = shape.Element(Ns.P + "spPr");
            var geometry = spPr?.Element(Ns.A + "prstGeom")?.Str("prst") ?? (spPr?.Element(Ns.A + "custGeom") != null ? "custom" : null);
            if (geometry != null)
                sb.Append($" data-geom=\"{System.Net.WebUtility.HtmlEncode(geometry)}\"");
        }
        // Mouse-over actions (a:hlinkHover, catalog: interactivity.hyperlinks): the player runs them when the pointer
        // enters the shape during the show.
        if (Links.Resolve(c.Element(Ns.A + "hlinkHover"), part, slide.Presentation) is { } hover)
        {
            if (hover.Action != null) sb.Append($" data-hover-action=\"{System.Net.WebUtility.HtmlEncode(hover.Action)}\"");
            if (hover.Href != null) sb.Append($" data-hover-href=\"{System.Net.WebUtility.HtmlEncode(hover.Href)}\"");
        }
        if (c.Descendants(Adec + "decorative").Any(d => d.Bool("val") != false))
            return sb.Append(" aria-hidden=\"true\"").ToString();
        if (c.Str("descr") is { Length: > 0 } descr)
            sb.Append($" role=\"img\" aria-label=\"{System.Net.WebUtility.HtmlEncode(descr)}\"");
        if (c.Str("title") is { Length: > 0 } title)
            sb.Append($" title=\"{System.Net.WebUtility.HtmlEncode(title)}\"");
        return sb.ToString();
    }

    static (double X, double Y, double W, double H, double Rotation, bool FlipH, bool FlipV) ReadTransform(XElement xfrm)
    {
        var off = xfrm.Element(Ns.A + "off");
        var ext = xfrm.Element(Ns.A + "ext");
        return (off.Long("x") ?? 0, off.Long("y") ?? 0, ext.Long("cx") ?? 0, ext.Long("cy") ?? 0,
            (xfrm.Long("rot") ?? 0) / 60000.0, xfrm.Bool("flipH") ?? false, xfrm.Bool("flipV") ?? false);
    }

    /// <summary>Maps the shape box (0..w, 0..h) into place: flip and rotate around the center, then translate.</summary>
    static Matrix LocalMatrix(double x, double y, double w, double h, double rotation, bool flipH, bool flipV) =>
        Matrix.Translate(x + w / 2, y + h / 2)
            .Then(Matrix.Rotate(rotation))
            .Then(Matrix.Scale(flipH ? -1 : 1, flipV ? -1 : 1))
            .Then(Matrix.Translate(-w / 2, -h / 2));

    /// <summary>The matrices work in EMU; the div's local coordinates are pixels, so only the translation changes.</summary>
    static Matrix ToPx(Matrix m) => m with { E = Units.ToPx(m.E), F = Units.ToPx(m.F) };

    static (GeometryDefinition Definition, IEnumerable<Guide> Adjustments) Geometry(List<PartElement> chain)
    {
        foreach (var s in chain)
        {
            var spPr = SpPr(s.Element);
            if (Geometry(spPr) is not { } geometry)
                continue;
            // PowerPoint keeps a sketch only on a custom geometry; on a preset it draws the sketch's original
            // geometry without the sketch, and nothing if the sketch has none (catalog: shape.sketched).
            if (spPr!.Element(Ns.A + "prstGeom") != null && Sketch(spPr) is { } sketch)
                return Geometry(sketch) ?? (GeometryDefinition.Parse(new XElement(Ns.A + "custGeom")), []);
            return geometry;
        }
        return (PresetGeometries.Get("rect")!, []);
    }

    /// <summary>
    /// The box around a turned shape's geometry (its paths flattened, flipped, then turned about the box's center), its
    /// box's turned corners where it draws none; in EMU, as the box.
    /// </summary>
    static (double X, double Y, double W, double H) TurnedBounds(XElement? spPr, double x, double y, double w, double h, double turn, bool flipH, bool flipV)
    {
        var (definition, adjustments) = Geometry(spPr) ?? (PresetGeometries.Get("rect")!, Array.Empty<Guide>());
        // The evaluator takes EMU and gives pixels.
        var points = GeometryEvaluator.Evaluate(definition, w, h, adjustments).Paths
            .SelectMany(p => CompoundLines.Flatten(p.Segments)).SelectMany(f => f.Points)
            .Select(p => (p.X * Units.EmuPerPixel, p.Y * Units.EmuPerPixel)).ToList();
        if (points.Count == 0)
            points = [(0, 0), (w, 0), (w, h), (0, h)];
        var (sin, cos) = Math.SinCos(turn * Math.PI / 180);
        double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue;
        foreach (var (px, py) in points)
        {
            var (dx, dy) = ((flipH ? w - px : px) - w / 2, (flipV ? h - py : py) - h / 2);
            var (tx, ty) = (x + w / 2 + dx * cos - dy * sin, y + h / 2 + dx * sin + dy * cos);
            (minX, minY, maxX, maxY) = (Math.Min(minX, tx), Math.Min(minY, ty), Math.Max(maxX, tx), Math.Max(maxY, ty));
        }
        return (minX, minY, maxX - minX, maxY - minY);
    }

    /// <summary>The preset or custom geometry among the children of <paramref name="parent"/>, or null.</summary>
    static (GeometryDefinition Definition, IEnumerable<Guide> Adjustments)? Geometry(XElement? parent)
    {
        if (parent?.Element(Ns.A + "prstGeom") is { } preset)
        {
            var definition = PresetGeometries.Get(preset.Str("prst") ?? "rect") ?? PresetGeometries.Get("rect")!;
            var adjustments = preset.Element(Ns.A + "avLst")?.Elements(Ns.A + "gd")
                .Select(g => new Guide(g.Str("name") ?? "", g.Str("fmla") ?? "val 0")) ?? [];
            return (definition, adjustments.ToList());
        }
        return parent?.Element(Ns.A + "custGeom") is { } custom ? (GeometryDefinition.Parse(custom), []) : null;
    }

    /// <summary>
    /// The original geometry of a sketched shape (catalog: shape.sketched): PowerPoint saves the hand-drawn paths it
    /// derives from the original geometry and a seed as the shape's custom geometry and keeps the original in the
    /// sketch properties of the outline (ask:lineSketchStyleProps), and only on a custom geometry.
    /// </summary>
    static (GeometryDefinition Definition, IEnumerable<Guide> Adjustments)? SketchedGeometry(List<PartElement> chain)
    {
        foreach (var s in chain)
        {
            var spPr = SpPr(s.Element);
            if (spPr?.Element(Ns.A + "prstGeom") != null)
                return null;
            if (spPr?.Element(Ns.A + "custGeom") == null)
                continue;
            // A sketch of the style none, or without its original geometry, leaves the custom geometry as it is.
            var sketch = Sketch(spPr);
            var style = sketch?.Element(Ns.Ask + "type")?.Elements().FirstOrDefault()?.Name.LocalName;
            return style is null or "lineSketchNone" ? null : Geometry(sketch);
        }
        return null;
    }

    /// <summary>The sketch properties of a shape's outline (ask:lineSketchStyleProps), or null.</summary>
    static XElement? Sketch(XElement spPr) =>
        spPr.Element(Ns.A + "ln")?.Element(Ns.A + "extLst")?.Elements(Ns.A + "ext")
            .FirstOrDefault(e => e.Str("uri") == "{C807C97D-BFC1-408E-A445-0C87EB9F89A2}")?.Element(Ns.Ask + "lineSketchStyleProps");

    XElement? Effects(List<PartElement> chain, XElement? style) =>
        EffectContainer(chain, style) is { Name.LocalName: "effectLst" } list ? SvgEffects.Spelled(list) : null;

    /// <summary>The shape's effects, a:effectLst or a:effectDag: its own, else the theme effect style's it refers to.</summary>
    XElement? EffectContainer(List<PartElement> chain, XElement? style)
    {
        static XElement? Of(XElement? parent) => parent?.Elements().FirstOrDefault(e => e.Name == Ns.A + "effectLst" || e.Name == Ns.A + "effectDag");
        foreach (var s in chain)
        {
            if (Of(SpPr(s.Element)) is { } own)
                return own;
        }
        var index = style?.Element(Ns.A + "effectRef").Int("idx") ?? 0;
        return index >= 1 && index <= slide.Theme.EffectStyles.Count ? Of(slide.Theme.EffectStyles[index - 1]) : null;
    }

    /// <summary>
    /// The shape's fill, level by level from the shape up through its layout and master placeholders: a level's own
    /// fill, else its style's fillRef (measured: a slide title's own style fill beats the master title's explicit
    /// noFill).
    /// </summary>
    Fill ResolveFill(List<PartElement> chain, Fill? groupFill)
    {
        for (var level = 0; level < chain.Count; level++)
        {
            if (FillReader.FindFill(SpPr(chain[level].Element)) is { } f)
            {
                // A gradient without stops takes the stops of the style's gradient, in its own direction (measured with
                // an ellipse whose gradFill has only a:lin: PowerPoint draws the theme's gradient in accent 1).
                if (f.Name.LocalName == "gradFill" && f.Element(Ns.A + "gsLst") == null
                    && chain.Skip(level).Select(s => StyleFill(s.Element)).FirstOrDefault(t => t != null) is { Style.Name.LocalName: "gradFill" } gradient
                    && gradient.Style.Element(Ns.A + "gsLst") is { } stops)
                {
                    var merged = new XElement(f);
                    merged.AddFirst(new XElement(stops));
                    return FillReader.Read(merged, gradient.Colors);
                }
                var fill = FillReader.Read(f, slide.Colors, slide.Images(chain[level].Part), slide.ImageSizes(chain[level].Part));
                return fill is GroupFill ? groupFill ?? Fill.None : fill;
            }
            if (StyleFill(chain[level].Element) is { } themed)
                return slide.ThemedFill(themed.Style, themed.Colors);
        }
        return Fill.None;
    }

    /// <summary>The fill a shape's own style refers to (p:style/a:fillRef) in the style's color, or null.</summary>
    (XElement Style, ColorContext Colors)? StyleFill(XElement shape) =>
        shape.Element(Ns.P + "style")?.Element(Ns.A + "fillRef") is { } fillRef && (fillRef.Int("idx") ?? 0) > 0
        && slide.Theme.FillStyle(fillRef.Int("idx")!.Value) is { } styleFill
            ? (styleFill, slide.Colors.WithPlaceholder(slide.Colors.ResolveChild(fillRef)))
            : null;

    /// <summary>
    /// The shape's outline: the levels' lines from the master placeholder down to the shape, each level's style line
    /// under its own line (as for fills, a slide title's style line beats the master's explicit a:ln noFill).
    /// </summary>
    Outline? ResolveOutline(List<PartElement> chain)
    {
        var layers = new List<(XElement, ColorContext)>();
        for (var i = chain.Count - 1; i >= 0; i--)
        {
            if (chain[i].Element.Element(Ns.P + "style")?.Element(Ns.A + "lnRef") is { } lnRef && (lnRef.Int("idx") ?? 0) > 0
                && slide.Theme.LineStyle(lnRef.Int("idx")!.Value) is { } themed)
            {
                layers.Add((themed, slide.Colors.WithPlaceholder(slide.Colors.ResolveChild(lnRef))));
            }
            if (SpPr(chain[i].Element)?.Element(Ns.A + "ln") is { } ln)
                layers.Add((ln, slide.Colors));
        }
        return OutlineReader.Merge(layers);
    }

    /// <summary>
    /// Where a picture lies on the slide's pixels, which a metafile's pattern and hatch brushes lie on (Metafiles.PixelBox):
    /// for a picture neither turned, scaled, flipped, cropped nor tiled, on a slide drawn on its own pixels.
    /// </summary>
    Metafiles.PixelBox? PictureBox(XElement pic, Matrix onSlide, double bw, double bh)
    {
        if (!slide.Presentation.Pixels.IsCss || Grid(onSlide) is not { } corner || pic.Element(Ns.P + "blipFill") is not { } blipFill)
            return null;
        static bool Inset(XElement? rect) => rect?.Attributes().Any(a => a.Name.LocalName is "l" or "t" or "r" or "b" && a.Value != "0") == true;
        if (blipFill.Element(Ns.A + "tile") != null || Inset(blipFill.Element(Ns.A + "srcRect")) || Inset(blipFill.Element(Ns.A + "stretch")?.Element(Ns.A + "fillRect")))
            return null;
        return new Metafiles.PixelBox(corner.X, corner.Y, Units.ToPx(bw), Units.ToPx(bh), slide.Presentation.Pixels.Picture);
    }

    Fill PictureFill(XElement pic, string part, double displayWidth, Metafiles.PixelBox? box)
    {
        var blipFill = pic.Element(Ns.P + "blipFill");
        var blip = blipFill?.Element(Ns.A + "blip");
        var svg = blip?.Descendants(Ns.Asvg + "svgBlip").FirstOrDefault()?.Attribute(Ns.R + "embed")?.Value;
        var embed = blip?.Attribute(Ns.R + "embed")?.Value;
        var placed = false;
        var image = (svg != null ? slide.Presentation.Image(part, svg) : null)
                    ?? (embed != null ? slide.Presentation.Image(part, embed, displayWidth, box, out placed) : null);
        if (image == null || blipFill == null)
            return Fill.None;
        // The blip's color effects and tiling come with the fill; the picture itself is the SVG or the bitmap.
        if (FillReader.Read(blipFill, slide.Colors, _ => image, slide.ImageSizes(part)) is not PictureFill fill)
            return Fill.None;
        // A metafile's 1-pixel dithers stay on the slide's pixels only drawn as they are (PictureFill.Direct; measured:
        // libreoffice/sd/activex_scrollbar 27 -> 92 %, activex_togglebutton 36 -> 91 % in Chrome).
        fill = fill with { Direct = placed, Placed = box != null && svg == null && slide.Presentation.Metafile(part, embed) };
        // Word's PDF holds a cropped TIFF's own pixels (see PresentationContext.CroppedImage).
        if (slide.Presentation.Word && svg == null && embed != null && fill.Tiling == null && fill.SourceRect is var (l, t, r, b)
            && l >= 0 && t >= 0 && r >= 0 && b >= 0 && l + t + r + b > 0 && slide.Presentation.CroppedImage(part, embed, fill.SourceRect) is { } cut)
            fill = fill with { Image = cut, SourceRect = (0, 0, 0, 0) };
        return fill;
    }

    /// <summary>Path fill modes of preset geometries that shade the fill (e.g. the top of a cylinder).</summary>
    internal static Fill Shade(Fill fill, string mode)
    {
        if (mode == "norm")
            return fill;
        RgbColor Modify(RgbColor c) => mode switch
        {
            "darken" => new RgbColor(c.R * 0.6, c.G * 0.6, c.B * 0.6, c.A),
            "darkenLess" => new RgbColor(c.R * 0.8, c.G * 0.8, c.B * 0.8, c.A),
            "lighten" => RgbColor.Mix(c, RgbColor.White.WithAlpha(c.A), 0.4),
            "lightenLess" => RgbColor.Mix(c, RgbColor.White.WithAlpha(c.A), 0.2),
            _ => c,
        };
        // Gradients and patterns are shaded color by color (measured: the lit top of a can with a gradient), pictures pixel by pixel.
        return fill switch
        {
            Drawing.PictureFill picture => picture with
            {
                Filter = picture.Filter + mode switch
                {
                    "darken" => BlipEffects.Scaled(0.6, 0),
                    "darkenLess" => BlipEffects.Scaled(0.8, 0),
                    "lighten" => BlipEffects.Scaled(0.6, 0.4),
                    "lightenLess" => BlipEffects.Scaled(0.8, 0.2),
                    _ => "",
                },
            },
            SolidFill solid => new SolidFill(Modify(solid.Color)),
            GradientFill gradient => gradient with { Stops = gradient.Stops.Select(s => s with { Color = Modify(s.Color) }).ToList() },
            PatternFill pattern => pattern with { Foreground = Modify(pattern.Foreground), Background = Modify(pattern.Background) },
            _ => fill,
        };
    }

    /// <summary>The bounds of an evaluated path (pixels, shape-local), or null for an empty one.</summary>
    static (double X, double Y, double W, double H)? PathBounds(EvaluatedPath path)
    {
        var points = CompoundLines.Flatten(path.Segments).SelectMany(f => f.Points).ToList();
        if (points.Count == 0)
            return null;
        var (minX, minY) = (points.Min(p => p.X), points.Min(p => p.Y));
        var (maxX, maxY) = (points.Max(p => p.X), points.Max(p => p.Y));
        return maxX - minX > 1e-6 && maxY - minY > 1e-6 ? (minX, minY, maxX - minX, maxY - minY) : null;
    }

    BackgroundItem Background(double width, double height)
    {
        var fill = SlideBackground();
        var defs = new StringBuilder();
        var paintAttributes = paint.Fill(fill, width, height, defs);
        return new BackgroundItem(width, height, fill, defs.ToString(), paintAttributes);
    }

    /// <summary>
    /// The slide's background fill: its own, else the layout's, else the master's; without any the color bg1 maps to
    /// (measured: a layout mapping bg1 to dk1 gives its slides a black background).
    /// </summary>
    Fill SlideBackground()
    {
        var fill = Fill.None as Fill;
        foreach (var (document, part) in new[] { (slide.Slide, slide.SlidePart), (slide.Layout, slide.LayoutPart), (slide.Master, slide.MasterPart) })
        {
            var bg = document?.Root?.Element(Ns.P + "cSld")?.Element(Ns.P + "bg");
            if (bg == null)
                continue;
            if (bg.Element(Ns.P + "bgPr") is { } bgPr && FillReader.FindFill(bgPr) is { } f)
            {
                fill = FillReader.Read(f, slide.Colors, slide.Images(part!), slide.ImageSizes(part!));
                // A background shaded to the title has its path gradient's focus on the title's box (measured:
                // LibreOffice's sd/tdf114848 slide 5, white under the master's title, D1C39F at the slide's edges).
                if (bgPr.Bool("shadeToTitle") == true && fill is GradientFill { Path: not null } gradient && TitleBox() is var (tx, ty, tw, th))
                {
                    var (sw, sh) = ((double)slide.Presentation.SlideWidth, (double)slide.Presentation.SlideHeight);
                    fill = gradient with { FocusRect = (tx / sw, ty / sh, 1 - (tx + tw) / sw, 1 - (ty + th) / sh) };
                }
            }
            else if (bg.Element(Ns.P + "bgRef") is { } bgRef && slide.Theme.FillStyle(bgRef.Int("idx") ?? 0) is { } themed)
                fill = slide.ThemedFill(themed, slide.Colors.WithPlaceholder(slide.Colors.ResolveChild(bgRef)));
            break;
        }
        return fill is NoFill ? new SolidFill(slide.Colors.Resolve(new XElement(Ns.A + "schemeClr", new XAttribute("val", "bg1")))) : fill;
    }

    /// <summary>The box of the slide's title placeholder (EMU), as the slide, its layout or its master place it.</summary>
    (double X, double Y, double W, double H)? TitleBox()
    {
        static bool IsTitle(XElement shape) => Placeholders.Ph(shape) is { } ph && Placeholders.Type(ph) is "title" or "ctrTitle";
        foreach (var (document, part, isSlide) in new[] { (slide.Slide, slide.SlidePart, true), (slide.Layout, slide.LayoutPart, false), (slide.Master, slide.MasterPart, false) })
        {
            if (document?.Root?.Element(Ns.P + "cSld")?.Element(Ns.P + "spTree")?.Elements(Ns.P + "sp").FirstOrDefault(IsTitle) is not { } title)
                continue;
            var chain = Chain(title, part!, isSlide);
            if (chain.Select(s => SpPr(s.Element)?.Element(Ns.A + "xfrm")).FirstOrDefault(x => x?.Element(Ns.A + "ext") != null) is { } xfrm)
            {
                var (x, y, w, h, _, _, _) = ReadTransform(xfrm);
                return (x, y, w, h);
            }
        }
        return null;
    }
}
