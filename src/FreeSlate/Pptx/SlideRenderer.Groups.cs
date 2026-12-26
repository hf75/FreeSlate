using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pptx;

/// <summary>
/// Groups of shapes, with the effects a group has as a whole (its grpSpPr's a:effectLst; catalog: shape.group; measured in
/// PowerPoint with probe decks). They work on the picture of all its shapes together: a glow and a shadow from the
/// union of them, soft edges, a blur, a reflection; an inner shadow, a preset shadow and a fill overlay draw nothing. What a
/// shape's own shadow and reflection draw is not part of that picture, nor are charts, diagrams and tables, so a group of
/// those alone has no effects (external/poi/60810, slide 22); what the letters of a text cast is.
/// </summary>
public sealed partial class SlideRenderer
{
    /// <summary>What the group being drawn holds, for its effects; null where no group asks.</summary>
    Gathered? gathered;

    /// <summary>What of the shapes is drawn: they themselves, or a copy of them for what their group's effects draw.</summary>
    Copy copy;

    enum Copy
    {
        /// <summary>The shapes themselves.</summary>
        None,

        /// <summary>The shapes themselves without what they draw beside themselves: blurred, or with soft edges, a group shows no shadow or reflection of theirs.</summary>
        Bare,

        /// <summary>A copy, without their shadows and reflections, their ids, links and hidden text.</summary>
        Picture,

        /// <summary>Such a copy that casts a shadow and a glow, a 3D body in it the outline of its back.</summary>
        Caster,
    }

    /// <summary>
    /// The points of the shapes drawn (on the slide, in pixels) and how far each reaches: together they are the box a group's
    /// shadow and reflection are aligned with, which its own box is not (measured: outlines as they are drawn, a turned
    /// ellipse's its own, half their lines round them, a glow and a blur of a shape by their radius).
    /// </summary>
    sealed class Gathered
    {
        public List<(double X, double Y, double Reach)> Points { get; } = [];

        /// <summary>Whether a camera sees one of them turned or in perspective: the glow is as wide then as that of a shape in a 3D scene, else as a flat shape's (measured).</summary>
        public bool Turned { get; set; }

        /// <summary>How far words draw beyond the points: letters and glows a little, reflections and scaled shadows by the height of their lines.</summary>
        public double Beyond { get; set; } = 8;

        public (double X, double Y, double W, double H) Box(Matrix frame)
        {
            var (minX, minY, maxX, maxY) = (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
            foreach (var (x, y, reach) in Points)
            {
                var (fx, fy) = frame.Map((x, y));
                (minX, minY, maxX, maxY) = (Math.Min(minX, fx - reach), Math.Min(minY, fy - reach), Math.Max(maxX, fx + reach), Math.Max(maxY, fy + reach));
            }
            return (minX, minY, maxX - minX, maxY - minY);
        }
    }

    /// <summary>
    /// A line of text counts with its box and, in sizes of its largest letters, 0.6 more below and at its sides and 0.3 more
    /// above (measured in nine fonts, 10 to 60 pt, alike in all of them: PowerPoint takes a line to be 1.2 sizes high here).
    /// </summary>
    const double AboveText = 0.3, AroundText = 0.6;

    /// <summary>
    /// The corners of a line of text's box on what <paramref name="toSlide"/> maps to, with <paramref name="around"/> times what
    /// counts round it, and with the glows and shadows of its words (<paramref name="lit"/>).
    /// </summary>
    static IEnumerable<(double X, double Y)> Corners(TextRenderer.LineBox line, Matrix toSlide, double around, bool lit = false)
    {
        var (x, y, w, h) = line.Box;
        var (above, beside) = (AboveText * line.Size * around, AroundText * line.Size * around);
        var box = (x - beside, y - above, w + 2 * beside, h + above + beside);
        var corners = lit && line.Effects.Count > 0 ? line.Effects.SelectMany(e => SvgEffects.Reached(e, box, scale: line.Scale)) : SvgEffects.Corners(box);
        return corners.Select(toSlide.Then(line.Placed).Map);
    }

    /// <summary>The box round all lines of a text (see <see cref="Corners"/>).</summary>
    static (double X, double Y, double W, double H) BoxOf(List<TextRenderer.LineBox> lines, Matrix toShape, double around) =>
        SvgEffects.Around(lines.SelectMany(l => Corners(l, toShape, around)));

    static bool Within((double X, double Y, double W, double H) inner, (double X, double Y, double W, double H) outer) =>
        inner.X >= outer.X - 0.5 && inner.Y >= outer.Y - 0.5 && inner.X + inner.W <= outer.X + outer.W + 0.5 && inner.Y + inner.H <= outer.Y + outer.H + 0.5;

    /// <summary>Whether what lies behind a fill shows, as far as its colors tell (a picture's do not).</summary>
    static bool LetsThrough(Fill fill) => fill switch
    {
        NoFill => true,
        SolidFill solid => solid.Color.A < 0.999,
        GradientFill gradient => gradient.Stops.Any(s => s.Color.A < 0.999),
        PatternFill pattern => pattern.Foreground.A < 0.999 || pattern.Background.A < 0.999,
        _ => false,
    };

    /// <summary>
    /// The effects a shape has something to draw with (measured): without a fill no inner shadow, and without a line too, a text
    /// box, only the shadow and the reflection of its text, no glow, blur, soft edges or preset shadow.
    /// </summary>
    static XElement? Drawable(XElement? effects, Fill fill, bool opaque)
    {
        bool Draws(XElement e) => fill is not NoFill || e.Name.LocalName is "outerShdw" or "reflection" || opaque && e.Name.LocalName != "innerShdw";
        return effects == null || effects.Elements().All(Draws) ? effects : new XElement(effects.Name, effects.Attributes(), effects.Elements().Where(Draws));
    }

    /// <summary>Notes the outline of a shape and the lines of its text for the group around it.</summary>
    void Gather(EvaluatedGeometry geometry, Outline? outline, bool outside, XElement? effects, Matrix toSlide, bool turned)
    {
        gathered!.Turned |= turned;
        // The line lies half on each side of the outline, a picture's border outside of it; a line's end counts whole on both
        // sides (measured: the arrowhead of a 12 px line, 60 px long and wide, reaches 60 px below it).
        var width = outline is { Visible: true } ? Units.ToPx(outline.WidthEmu) : 0;
        var reach = outside ? width : width / 2;
        if (width > 0 && geometry.Paths.Any(p => p.Stroke && !Dashes.Closed(p)))
            reach = Math.Max(reach, width * Math.Max(LineEnds.Reach(outline!.Head), LineEnds.Reach(outline.Tail)));
        reach += Radius(effects, "glow") + Radius(effects, "blur");
        foreach (var (points, _) in geometry.Paths.SelectMany(p => CompoundLines.Flatten(p.Segments)))
            gathered.Points.AddRange(points.Select(toSlide.Map).Select(p => (p.X, p.Y, reach)));
    }

    /// <summary>
    /// Notes the lines of a shape's text for the group around it: with the glows and shadows of their words (measured: at 40 pt with
    /// glows of 5 to 30 px and shadows up and down), which do not count for the shape's own effects.
    /// </summary>
    void Gather(List<TextRenderer.LineBox> lines, Matrix toSlide)
    {
        gathered!.Points.AddRange(lines.SelectMany(l => Corners(l, toSlide, 1, lit: true)).Select(p => (p.X, p.Y, 0.0)));
        foreach (var line in lines.Where(l => l.Effects.Any(e => e.Element(Ns.A + "reflection") != null || e.Element(Ns.A + "outerShdw") != null)))
            gathered.Beyond = Math.Max(gathered.Beyond, 8 + 2 * line.Box.H + line.Effects.Max(e => Units.ToPx(e.Element(Ns.A + "reflection").Long("dist") ?? 0)));
    }

    /// <summary>A text's items without what is not to be seen: the text to select over letters drawn as outlines, and its places.</summary>
    static List<SceneItem> Shown(List<SceneItem> items)
    {
        items.RemoveAll(i => i is SvgTextItem { Hidden: true } or HiddenSpanItem or HiddenTextItem or PlacesItem);
        foreach (var holder in items.OfType<IHoldsItems>())
            Shown(holder.Items);
        return items;
    }

    static double Radius(XElement? effects, string name) =>
        effects?.Element(Ns.A + name) is { } effect && effect.Bool("grow") != false ? Units.ToPx(effect.Long("rad") ?? 0) : 0;

    /// <summary>A shape's effects without what it draws beside itself (see Copy).</summary>
    static XElement? Bare(XElement? effects)
    {
        if (effects?.Elements().Any(IsBeside) != true)
            return effects;
        var bare = new XElement(effects);
        bare.Elements().Where(IsBeside).Remove();
        return bare;
        static bool IsBeside(XElement e) => e.Name.LocalName is "outerShdw" or "prstShdw" or "reflection";
    }

    void RenderGroup(XElement group, string part, List<SceneItem> items, Placement placement, bool isSlide)
    {
        var spPr = group.Element(Ns.P + "grpSpPr");
        var xfrm = spPr?.Element(Ns.A + "xfrm");
        if (xfrm?.Element(Ns.A + "ext") == null)
        {
            RenderTree(group, part, items, placement, isSlide);
            return;
        }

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

        var child = new Placement(
            placement.Transform.Then(rotFlip),
            bx, by,
            chW != 0 ? bw / chW : 1,
            chH != 0 ? bh / chH : 1,
            chOff.Long("x") ?? x,
            chOff.Long("y") ?? y,
            groupFill ?? placement.GroupFill);
        var effects = GroupEffects(spPr);
        if (effects == null)
        {
            var plain = new GroupBoxItem(Accessibility(group, isSlide, part), []);
            items.Add(plain);
            RenderTree(group, part, plain.Items, child, isSlide);
            return;
        }

        List<SceneItem> Drawn(Copy what)
        {
            var (outer, outerCopy) = (gathered, copy);
            var drawn = new List<SceneItem>();
            // A copy of a copy stays one, and what a blurred group shows bare a group in it does too; the shapes are gathered once.
            copy = outerCopy is Copy.Picture or Copy.Caster || what == Copy.None ? outerCopy : what;
            if (what is Copy.Picture or Copy.Caster)
                gathered = null;
            RenderTree(group, part, drawn, child, isSlide);
            (gathered, copy) = (outer, outerCopy);
            return drawn;
        }

        var around = gathered;
        var own = gathered = new Gathered();
        var formed = effects.Element(Ns.A + "softEdge") != null || effects.Element(Ns.A + "blur") != null;
        var shapes = Drawn(formed ? Copy.Bare : Copy.None);
        gathered = around;
        // The group around this one goes by its shapes too, and by its glow and blur as by a shape's.
        var beside = Radius(effects, "glow") + Radius(effects, "blur");
        around?.Points.AddRange(own.Points.Select(p => (p.X, p.Y, p.Reach + beside)));
        if (around != null)
            (around.Turned, around.Beyond) = (around.Turned | own.Turned, Math.Max(around.Beyond, own.Beyond));
        var whole = new GroupBoxItem(Accessibility(group, isSlide, part), []);
        items.Add(whole);
        if (own.Points.Count == 0)
        {
            whole.Items.AddRange(shapes);
            return;
        }
        whole.Items.AddRange(Layers(copy == Copy.None ? effects : Bare(effects)!, own, ToPx(placement.OnSlide(placement.Transform.Then(rotFlip))), shapes, Drawn));
    }

    /// <summary>The effects a group draws, or null for none.</summary>
    static XElement? GroupEffects(XElement? spPr)
    {
        var drawn = spPr?.Element(Ns.A + "effectLst")?.Elements().Where(e => e.Name.LocalName is "blur" or "glow" or "outerShdw" or "reflection" or "softEdge").ToList();
        return drawn is { Count: > 0 } ? new XElement(Ns.A + "effectLst", drawn) : null;
    }

    /// <summary>
    /// A group's shapes over what its effects draw behind them, from the back: its reflection, its shadow, its glow.
    /// <paramref name="turned"/> is the group's turn and flips on the slide.
    /// </summary>
    List<SceneItem> Layers(XElement effects, Gathered own, Matrix turned, List<SceneItem> shapes, Func<Copy, List<SceneItem>> drawn)
    {
        var defs = new StringBuilder();
        // A shadow and a reflection that turn with the group (they do unless they say otherwise) are made as it stands
        // unturned, the others on the slide, where the shapes are drawn.
        var box = own.Box(Matrix.Identity);
        var onSlide = new XElement(effects);
        if (onSlide.Element(Ns.A + "outerShdw") is { } shadow && shadow.Bool("rotWithShape") != false)
        {
            var (sin, cos) = Math.SinCos((shadow.Long("dir") ?? 0) / 60000.0 * Math.PI / 180);
            var (dx, dy) = (turned with { E = 0, F = 0 }).Map((cos, sin));
            shadow.SetAttributeValue("dir", (long)Math.Round((Math.Atan2(dy, dx) * 180 / Math.PI + 360) % 360 * 60000));
        }
        var region = (box.X - own.Beyond, box.Y - own.Beyond, box.W + 2 * own.Beyond, box.H + 2 * own.Beyond);
        GroupBoxItem? Through(SvgEffects.Parts parts, Copy what) =>
            SvgEffects.FilterOf(onSlide, slide.Colors, box.W, box.H, defs, parts: parts, region: region, flat: true, scene: own.Turned) is { } filter
                ? new GroupBoxItem($" style=\"filter:url(#{filter.Id})\"", drawn(what)) { Effects = filter.Model } : null;
        static GroupBoxItem Placed(string style, List<SceneItem> held) => new($" style=\"{style}\"", held);

        // A scaled or skewed shadow: a copy of the shapes with their glow, moved there and made a shadow of.
        GroupBoxItem? Cast()
        {
            var turns = effects.Element(Ns.A + "outerShdw").Bool("rotWithShape") != false;
            var from = turns ? turned.Invert() : Matrix.Identity;
            if (SvgEffects.Shadow(effects, slide.Colors, own.Box(from), defs, reach: own.Beyond, held: turns ? turned : null) is not { } cast)
                return null;
            List<SceneItem> casting = Through(SvgEffects.Parts.Shape | SvgEffects.Parts.SoftEdge | SvgEffects.Parts.Glow, Copy.Caster) is { } glowing ? [glowing] : drawn(Copy.Caster);
            return Placed($"filter:url(#{cast.Filter})", [Placed($"transform:{cast.Transform.Css()}", casting) with { Transform = cast.Transform }]) with { Effects = cast.Model };
        }

        // What lies behind the shapes and what is reflected with them.
        List<GroupBoxItem> Behind() => [.. new[] { Cast(), Through(SvgEffects.Parts.Outer, Copy.Caster) }.OfType<GroupBoxItem>()];

        var layers = new List<SceneItem>();
        if (effects.Element(Ns.A + "reflection") is { } reflection)
        {
            var turns = reflection.Bool("rotWithShape") != false;
            var (to, from) = turns ? (turned, turned.Invert()) : (Matrix.Identity, Matrix.Identity);
            var held = own.Box(from);
            var said = turns ? effects : onSlide;
            var (mirrored, margin) = SvgEffects.Mirrored(said, held, reached: SvgEffects.Reached(said, held, turns ? turned : null))!.Value;
            var standing = mirrored with { Transform = to.Then(mirrored.Transform).Then(from), From = to.Map(mirrored.From), To = to.Map(mirrored.To) };
            List<SceneItem> reflected = [.. Behind(), .. Through(SvgEffects.Parts.Shape | SvgEffects.Parts.SoftEdge, Copy.Picture) is { } itself ? [itself] : drawn(Copy.Picture)];
            layers.Add(Mirror(standing, SvgEffects.Reached(onSlide, box), margin, reflected));
        }
        layers.AddRange(Behind());
        // The copies are for the eye alone.
        if (layers.Count > 0)
            layers = [new GroupBoxItem(" aria-hidden=\"true\" style=\"pointer-events:none;user-select:none\"", layers)];
        if (SvgEffects.FilterOf(onSlide, slide.Colors, box.W, box.H, defs, parts: SvgEffects.Parts.Shape | SvgEffects.Parts.SoftEdge, region: region) is { } forming)
            layers.Add(new GroupBoxItem($" style=\"filter:url(#{forming.Id})\"", shapes) { Effects = forming.Model });
        else
            layers.AddRange(shapes);
        if (defs.Length > 0)
            layers.Insert(0, new WrappedItem("<svg width=\"0\" height=\"0\" style=\"position:absolute\" aria-hidden=\"true\">", [new DefsItem(defs.ToString())], "</svg>"));
        return layers;
    }

    /// <summary>
    /// The reflection of a drawing on the slide and the window it falls into: <paramref name="reached"/>, the corners of the
    /// drawing's box, mirrored, with room for its blur; <paramref name="margin"/> is how far round the drawing it may lie.
    /// </summary>
    static MirroredBoxItem Mirror(ReflectionModel reflection, (double X, double Y)[] reached, double margin, List<SceneItem> drawing)
    {
        var spread = 3 * reflection.Sigma + 8;
        var (x, y, w, h) = SvgEffects.Around(reached.Select(reflection.Transform.Map), spread);
        return new MirroredBoxItem(reflection, (x, y, Math.Min(w, 4 * margin), Math.Min(h, 4 * margin)), drawing);
    }
}
