using System.Runtime.CompilerServices;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Html;

/// <summary>
/// Builds SVG filters for DrawingML effect lists (catalog: effect.outerShadow, effect.innerShadow,
/// effect.presetShadow, effect.glow, effect.softEdge) and reflections (catalog: effect.reflection).
/// The constants come from radial profiles measured in PowerPoint renderings (generated/objects, slide 4):
/// shadow σ = 0.35 × blurRad; glow = dilate r/2 then σ = r/6, r/3 in a 3D scene (measured from 4 to 64 px: 0.32 to 0.39 r);
/// soft edge = erode 0.91 r then σ = r/3 (measured from 6 to 40 px); blur σ = r/3 (generated/outlines).
/// </summary>
public static class SvgEffects
{
    static int nextId;

    /// <summary>Which effects a filter draws.</summary>
    [Flags]
    public enum Parts
    {
        /// <summary>The shadow of the shape, without the shape itself.</summary>
        Shadow = 1,

        /// <summary>The glow around the shape, without the shape itself.</summary>
        Glow = 2,

        /// <summary>The shadow and glow around the shape, without the shape itself.</summary>
        Outer = Shadow | Glow,

        /// <summary>The shape with its blur.</summary>
        Blur = 4,

        /// <summary>The shape with its inner shadow.</summary>
        Inner = 16,

        /// <summary>The shape with what happens on it: blur and inner shadow.</summary>
        Shape = Blur | Inner,

        /// <summary>The soft edges of the shape.</summary>
        SoftEdge = 8,

        All = Outer | Shape | SoftEdge,
    }

    /// <summary>
    /// How PowerPoint sizes the effects of text: unlike a shape's, they grow with the largest font size of the line
    /// (measured with lines of 8 to 240 pt in Aptos and other fonts, in exported slides and in the slide show alike):
    /// outer shadows and glow by (size / 78 pt)^0.695, inner shadows by size / 117 pt, a reflection's blur by
    /// size / 79 pt and its distance by size / 14.5 pt.
    /// </summary>
    public readonly record struct TextScale(double Outer, double Inner, double ReflectionBlur, double ReflectionDistance)
    {
        /// <summary>The scales for a line whose largest font is <paramref name="size"/> points.</summary>
        public static TextScale Of(double size) => new(Math.Pow(Math.Max(size, 0.01) / 78, 0.695), size / 117, size / 79, size / 14.5);
    }

    /// <summary>Appends a filter for the effects of <paramref name="effectLst"/> to <paramref name="defs"/> and returns its id, or null.</summary>
    /// <param name="stroke">Twice what the outline reaches beyond the drawing's box, in pixels: a blur that does not grow stays within its outer edge.</param>
    /// <param name="parts">The effects drawn; a 3D body casts its shadow and glow from its back and has no soft edges.</param>
    /// <param name="region">The area the shape covers when it is not the box (0, 0, width, height).</param>
    /// <param name="frame">The turn and flips of the shape on the slide: a shadow that does not rotate with the shape
    /// (rotWithShape 0, as PowerPoint writes its shadows) keeps its direction on the slide (measured).</param>
    /// <param name="text">Effects of a line of text: sized with its font (see <see cref="TextScale"/>); the glow is
    /// dilated by 0.46 r and blurred by r / 6 at the outer scale (measured).</param>
    /// <param name="flat">Outer effects of the flat shape (a 3D scene's backdrop), with a flat shape's glow.</param>
    /// <param name="scene">Whether the drawing stands in a 3D scene, where its glow is narrower also without a body (measured).</param>
    public static string? Filter(XElement? effectLst, ColorContext colors, double width, double height, StringBuilder defs, bool boundingBox = false, double stroke = 0,
        Parts parts = Parts.All, (double X, double Y, double W, double H)? region = null, Matrix? frame = null, TextScale? text = null, bool flat = false, bool scene = false) =>
        FilterOf(effectLst, colors, width, height, defs, boundingBox, stroke, parts, region, frame, text, flat, scene)?.Id;

    /// <summary>Like <see cref="Filter"/>: the filter's id and what it draws.</summary>
    public static (string Id, EffectModel Model)? FilterOf(XElement? effectLst, ColorContext colors, double width, double height, StringBuilder defs,
        bool boundingBox = false, double stroke = 0, Parts parts = Parts.All, (double X, double Y, double W, double H)? region = null, Matrix? frame = null,
        TextScale? text = null, bool flat = false, bool scene = false)
    {
        if (Model(effectLst, colors, stroke, parts, frame, text, flat, scene) is not { } built)
            return null;
        var (model, extent) = built;
        var id = $"e{Interlocked.Increment(ref nextId)}";
        var (rx, ry, rw, rh) = region ?? (0, 0, width, height);
        if (model.Blur != null && effectLst!.Element(Ns.A + "blur").Bool("grow") == false && !boundingBox)
            model = model with { BlurWithin = (rx - stroke / 2, ry - stroke / 2, rw + stroke, rh + stroke) };
        var steps = new StringBuilder();
        var merge = new List<string>();
        // The drawing as far as the effects have come, and what of it says where it is (the others take its alpha).
        var (source, covered) = ("SourceGraphic", "SourceAlpha");
        void Inner()
        {
            if (model.InnerShadow is not { } inner)
                return;
            steps.Append("<feComponentTransfer in=\"SourceAlpha\" result=\"io\"><feFuncA type=\"table\" tableValues=\"1 0\"/></feComponentTransfer>");
            steps.Append($"<feGaussianBlur in=\"io\" stdDeviation=\"{Units.Css(inner.Sigma)}\"/>");
            steps.Append($"<feOffset dx=\"{Units.Css(inner.Dx)}\" dy=\"{Units.Css(inner.Dy)}\" result=\"ib\"/>");
            steps.Append($"<feFlood flood-color=\"{inner.Color.ToHex()}\" flood-opacity=\"{Units.Css4(inner.Color.A)}\"/>");
            steps.Append("<feComposite in2=\"ib\" operator=\"in\"/>");
            steps.Append("<feComposite in2=\"SourceAlpha\" operator=\"in\" result=\"inner\"/>");
        }
        var formed = model.Blur != null || model.SoftEdge != null;
        if (formed && model.InnerShadow != null)
        {
            Inner();
            steps.Append("<feMerge result=\"lit\"><feMergeNode in=\"SourceGraphic\"/><feMergeNode in=\"inner\"/></feMerge>");
            source = "lit";
        }
        if (model.SoftEdge is { } soft)
        {
            // What is left of the whole silhouette fades the drawing, which keeps its own transparency (measured: a fill that
            // fades out, a picture whose rim lets light through), shrunk round: what all four rectangles leave (see the glow).
            steps.Append("<feComponentTransfer in=\"SourceAlpha\" result=\"sa\"><feFuncA type=\"linear\" slope=\"255\"/></feComponentTransfer>");
            var left = "";
            foreach (var (k, half) in Disc(soft.Erode).Index())
            {
                steps.Append($"<feMorphology in=\"sa\" operator=\"erode\" radius=\"{Units.Css(half.X)} {Units.Css(half.Y)}\" result=\"se{k}\"/>");
                if (k > 0)
                    steps.Append($"<feComposite in=\"se{k}\" in2=\"{left}\" operator=\"in\" result=\"sc{k}\"/>");
                left = k > 0 ? $"sc{k}" : "se0";
            }
            steps.Append($"<feGaussianBlur in=\"{left}\" stdDeviation=\"{Units.Css(soft.Sigma)}\" result=\"sb\"/>");
            steps.Append($"<feComposite in=\"{source}\" in2=\"sb\" operator=\"in\" result=\"soft\"/>");
            source = covered = "soft";
        }
        if (model.Blur is { } blur)
        {
            var within = model.BlurWithin is var (wx, wy, ww, wh) ? $" x=\"{Units.Css(wx)}\" y=\"{Units.Css(wy)}\" width=\"{Units.Css(ww)}\" height=\"{Units.Css(wh)}\"" : "";
            steps.Append($"<feGaussianBlur in=\"{source}\" stdDeviation=\"{Units.Css(blur)}\" result=\"blur\"{within}/>");
            source = covered = "blur";
        }
        if (model.Glow is { } glow)
        {
            steps.Append($"<feComponentTransfer in=\"{covered}\" result=\"ga\"><feFuncA type=\"linear\" slope=\"255\"/></feComponentTransfer>");
            // Grown round, as a disc grows it (see Model).
            foreach (var (k, half) in Disc(glow.Dilate).Index())
                steps.Append($"<feMorphology in=\"ga\" operator=\"dilate\" radius=\"{Units.Css(half.X)} {Units.Css(half.Y)}\" result=\"gd{k}\"/>");
            steps.Append("<feMerge result=\"gd\"><feMergeNode in=\"gd0\"/><feMergeNode in=\"gd1\"/><feMergeNode in=\"gd2\"/><feMergeNode in=\"gd3\"/></feMerge>");
            steps.Append($"<feGaussianBlur in=\"gd\" stdDeviation=\"{Units.Css(glow.Sigma)}\" result=\"gb\"/>");
            steps.Append($"<feFlood flood-color=\"{glow.Color.ToHex()}\" flood-opacity=\"{Units.Css4(glow.Color.A)}\"/>");
            steps.Append("<feComposite in2=\"gb\" operator=\"in\" result=\"glow\"/>");
            if (model.GlowDrawn)
                merge.Add("glow");
        }
        if (model.Shadow is { } shadow)
        {
            if (model.Glow != null)
            {
                steps.Append($"<feMerge result=\"cast\"><feMergeNode in=\"glow\"/><feMergeNode in=\"{covered}\"/></feMerge>");
                covered = "cast";
            }
            steps.Append($"<feGaussianBlur in=\"{covered}\" stdDeviation=\"{Units.Css(shadow.Sigma)}\"/>");
            steps.Append($"<feOffset dx=\"{Units.Css(shadow.Dx)}\" dy=\"{Units.Css(shadow.Dy)}\" result=\"so\"/>");
            steps.Append($"<feFlood flood-color=\"{shadow.Color.ToHex()}\" flood-opacity=\"{Units.Css4(shadow.Color.A)}\"/>");
            steps.Append("<feComposite in2=\"so\" operator=\"in\" result=\"shadow\"/>");
            merge.Insert(0, "shadow");
        }
        if (model.Source)
            merge.Add(source);
        if (!formed && model.InnerShadow != null)
        {
            Inner();
            merge.Add("inner");
        }

        defs.Append(boundingBox
            ? $"<filter id=\"{id}\" x=\"-0.5\" y=\"-1\" width=\"2\" height=\"3\" color-interpolation-filters=\"sRGB\">"
            : $"<filter id=\"{id}\" filterUnits=\"userSpaceOnUse\" x=\"{Units.Css(rx - extent)}\" y=\"{Units.Css(ry - extent)}\" " +
              $"width=\"{Units.Css(rw + 2 * extent)}\" height=\"{Units.Css(rh + 2 * extent)}\" color-interpolation-filters=\"sRGB\">");
        defs.Append(steps);
        defs.Append("<feMerge>").Append(string.Concat(merge.Select(m => $"<feMergeNode in=\"{m}\"/>"))).Append("</feMerge></filter>");
        return (id, model);
    }

    /// <summary>
    /// Half the sides of four rectangles that together make a disc: their corners lie on its circle (SVG's feMorphology and
    /// Skia's filters grow and shrink by rectangles only).
    /// </summary>
    public static (double X, double Y)[] Disc(double radius) =>
        [.. Enumerable.Range(0, 4).Select(k => Math.SinCos((11.25 + 22.5 * k) * Math.PI / 180)).Select(a => (radius * a.Cos, radius * a.Sin))];

    /// <summary>
    /// What the effects of <paramref name="effectLst"/> draw (see <see cref="Filter"/> for the parameters), and how far
    /// beyond the drawing they reach (pixels), or null where they draw nothing.
    /// </summary>
    static (EffectModel Model, double Extent)? Model(XElement? effectLst, ColorContext colors, double stroke, Parts parts, Matrix? frame, TextScale? text, bool flat, bool scene)
    {
        if (effectLst == null)
            return null;
        effectLst = Spelled(effectLst)!;
        var own = (parts & Parts.Shape) != 0;
        var shadow = parts.HasFlag(Parts.Shadow) ? effectLst.Element(Ns.A + "outerShdw") : null;
        // Scaled, skewed or flipped shadows are drawn as a transformed copy of the shape (see Shadow).
        if (shadow != null && Transformed(shadow))
            shadow = null;
        // Each effect works on what the one before leaves (see EffectModel): a glow is in the shadow too, and a drawing that
        // is blurred or has soft edges glows and casts its shadow as it is then; a 3D body has neither.
        var glow = parts.HasFlag(Parts.Glow) || shadow != null ? effectLst.Element(Ns.A + "glow") : null;
        var glows = glow != null && parts.HasFlag(Parts.Glow);
        var soft = own && parts.HasFlag(Parts.SoftEdge) || flat ? effectLst.Element(Ns.A + "softEdge") : null;
        var inner = parts.HasFlag(Parts.Inner) ? effectLst.Element(Ns.A + "innerShdw") : null;
        var blurEffect = parts.HasFlag(Parts.Blur) || flat ? effectLst.Element(Ns.A + "blur") : null;
        if (shadow == null && !glows && (!own || soft == null && inner == null && blurEffect == null))
            return null;

        var model = new EffectModel { Source = own, GlowDrawn = glows };
        // How far what the effects make so far reaches beyond the drawing's box, as the outer half of its outline does (measured: soft
        // edges of a shape with a 6 pt line begin at the outer edge of that).
        var extent = stroke / 2;
        if (blurEffect != null)
        {
            // Blur (a:blur, catalog: effect.blur): without grow the result is cut at the shape's outer edge.
            var r = Units.ToPx(blurEffect.Long("rad") ?? 0);
            model = model with { Blur = r / 3 };
            if (blurEffect.Bool("grow") ?? true)
                extent += r * 1.5;
        }
        if (soft != null)
        {
            var r = Units.ToPx(soft.Long("rad") ?? 0);
            // The four rectangles reach 0.98 of their circle's radius straight across. In a 3D scene the edges are two thirds as wide, as
            // the glow is (measured on a tilted square).
            model = model with { SoftEdge = (r * (scene ? 0.61 : 0.91) / Math.Cos(Math.PI / 16), r / (scene ? 4.2 : 3)) };
        }
        if (glow != null)
        {
            var r = Units.ToPx(glow.Long("rad") ?? 0);
            var color = colors.ResolveChild(glow) ?? RgbColor.Black;
            // Around a 3D body (outer effects only) and a flat drawing in a 3D scene the glow is narrower.
            var (dilate, sigma) = text is { } scale ? (0.46 * r * scale.Outer, r * scale.Outer / 6) : (own || flat) && !scene ? (r / 2, r / 6) : (r / 3, r / 6);
            // The glow grows from the shape's whole silhouette, also where its fill is mostly transparent (Word's PDF of
            // docx/external/libreoffice/extras-ooxmlexport/fdo66688: a 5 pt glow around a white fill of 20 % alpha as
            // strong as around an opaque one), grown round, as a disc grows it: corners and slanted edges no further
            // than straight ones (Word's PDFs of LibreOffice's extras-ooxmlexport/tdf143219ContourWrap_glow_rotate:
            // around a turned rectangle the glow's half alpha 17.9 pt out, a square kernel's 23.2; docx/local/ggl-*:
            // round corners).
            model = model with { Glow = (dilate, sigma, color) };
            extent += r * 1.5;
        }
        if (shadow != null)
        {
            var blur = Units.ToPx(shadow.Long("blurRad") ?? 0) * (text?.Outer ?? 1);
            var distance = Units.ToPx(shadow.Long("dist") ?? 0) * (text?.Outer ?? 1);
            var direction = (shadow.Long("dir") ?? 0) / 60000.0 * Math.PI / 180;
            var color = colors.ResolveChild(shadow) ?? RgbColor.Black;
            var (dx, dy) = (distance * Math.Cos(direction), distance * Math.Sin(direction));
            if (frame is { } turn && shadow.Bool("rotWithShape") == false)
            {
                var back = turn with { E = 0, F = 0 };
                back = back.Invert();
                (dx, dy) = (back.A * dx + back.C * dy, back.B * dx + back.D * dy);
            }
            model = model with { Shadow = (dx, dy, blur * 0.35, color) };
            // The outline's outer half casts its shadow too (docx/external/libreoffice/extras-ooxmlexport/n705956-2: a
            // 3 pt outline's shadow 1 pt off was cut at the box).
            extent += distance + blur * 2;
        }
        if (inner != null)
        {
            // Inner shadow: the shape's outside, blurred and moved against the direction, colored and kept inside
            // the shape (measured: at 45° the shadow lies along the inner right and bottom edges).
            var blur = Units.ToPx(inner.Long("blurRad") ?? 0) * (text?.Inner ?? 1);
            var distance = Units.ToPx(inner.Long("dist") ?? 0) * (text?.Inner ?? 1);
            var direction = (inner.Long("dir") ?? 0) / 60000.0 * Math.PI / 180;
            var color = colors.ResolveChild(inner) ?? RgbColor.Black;
            model = model with { InnerShadow = (-distance * Math.Cos(direction), -distance * Math.Sin(direction), blur * 0.35, color) };
            // The outside that casts the shadow must lie within the filter's region.
            extent = Math.Max(extent, stroke / 2 + distance + blur * 1.2 + 1);
        }
        return (model, extent);
    }

    /// <summary>A shadow drawn as a copy of the shape: the filter that blurs and colors it, the copy's transform and what the filter draws.</summary>
    public sealed record ShadowCopy(string Filter, Matrix Transform, EffectModel Model);

    /// <summary>Marks the second of the two shadows some preset ones cast.</summary>
    static readonly XName Second = XNamespace.Get("urn:freeslate:effects") + "second";

    /// <summary>Marks a shadow the text on a shape has no part in.</summary>
    static readonly XName Textless = XNamespace.Get("urn:freeslate:effects") + "textless";

    static readonly ConditionalWeakTable<XElement, XElement> ofShapes = new(), ofText = new();

    /// <summary>
    /// An effect list with the outer shadows its preset one stands for (a:prstShdw, the shadows of Office up to 2003; catalog:
    /// effect.presetShadow), other lists as they are. Measured in PowerPoint, each of the twenty beside the outer shadow it looks like, to
    /// the pixel, under shapes, turned and flipped ones, pictures and text: most are only moved; the others are half as high and lean,
    /// upright or upside down, by 45 degrees under text, a little less under shapes, are three quarters or five quarters the size, half as
    /// high, or upside down. Three have a second one behind, lighter by two fifths of white, twice as far off (13) or on the other side
    /// (17, 18). None turns with its shape.
    /// </summary>
    public static XElement? Spelled(XElement? effectLst, bool text = false)
    {
        if (effectLst?.Element(Ns.A + "prstShdw") == null)
            return effectLst;
        return (text ? ofText : ofShapes).GetValue(effectLst, list =>
        {
            var spelled = new XElement(list);
            var preset = spelled.Element(Ns.A + "prstShdw")!;
            if (spelled.Element(Ns.A + "outerShdw") != null)
            {
                preset.Remove();
                return spelled;
            }
            var number = preset.Str("prst") is { Length: > 4 } name && int.TryParse(name.AsSpan(4), out var parsed) ? parsed : 1;
            var lean = text ? 2700000 : 2453604;
            var (point, wide, high, skew) = number switch
            {
                3 or 11 => ("b", 100000, 50000, lean),
                4 or 12 => ("b", 100000, 50000, -lean),
                7 or 15 => ("b", 100000, -50000, lean),
                8 or 16 => ("b", 100000, -50000, -lean),
                9 => ("tl", 75000, 75000, 0),
                10 => ("br", 125000, 125000, 0),
                19 => ("b", 100000, 50000, 0),
                20 => ("b", 100000, -100000, 0),
                _ => ("ctr", 100000, 100000, 0),
            };
            var (distance, direction) = (preset.Long("dist") ?? 0, preset.Long("dir") ?? 0);
            XElement Cast(long away, long towards) => new(Ns.A + "outerShdw", new XAttribute("dist", away), new XAttribute("dir", towards), new XAttribute("sx", wide),
                new XAttribute("sy", high), new XAttribute("kx", skew), new XAttribute("algn", point), new XAttribute("rotWithShape", 0),
                number is 13 or 14 or 17 or 18 ? new XAttribute(Textless, 1) : null, preset.Elements());
            var first = Cast(distance, direction);
            var second = number switch
            {
                13 => Cast(2 * distance, direction),
                17 or 18 => Cast(distance, (direction + 180 * 60000) % (360 * 60000)),
                _ => null,
            };
            second?.SetAttributeValue(Second, 1);
            preset.ReplaceWith(first, second);
            return spelled;
        });
    }

    /// <summary>Whether the text on a shape without a filling has a part in the shape's shadow.</summary>
    public static bool CastsText(XElement shadow) => shadow.Attribute(Textless) == null;

    /// <summary>Whether an outer shadow scales, skews or flips the shape.</summary>
    static bool Transformed(XElement shadow) =>
        (shadow.Long("sx") ?? 100000) != 100000 || (shadow.Long("sy") ?? 100000) != 100000 || (shadow.Long("kx") ?? 0) != 0 || (shadow.Long("ky") ?? 0) != 0;

    /// <summary>
    /// The shadows drawn as changed copies of the shape, the hindmost first: an outer shadow that scales, skews or flips the shape
    /// (outerShdw sx, sy, kx, ky, the perspective shadows): about its alignment point (algn, bottom center by default) the shape is
    /// scaled and skewed, then moved by dist in direction dir; the blur comes last (measured, generated/effects); and the second one of a
    /// preset shadow (see <see cref="Spelled"/>). Text passes the outer scale of its line for dist and blur (see
    /// <see cref="TextScale"/>). With <paramref name="moved"/> any outer shadow is such a copy, one that is only moved too (a table's: it
    /// lands between pixels, which the browser's feOffset rounds to whole ones); <paramref name="reach"/> is how far (pixels) what casts
    /// it reaches beyond the box.
    /// </summary>
    public static List<ShadowCopy> Shadows(XElement? effectLst, ColorContext colors, double width, double height, StringBuilder defs, Matrix? frame = null,
        double scale = 1, bool moved = false, double reach = 0) =>
        Shadows(effectLst, colors, (0, 0, width, height), defs, frame, scale, moved, reach);

    /// <summary>
    /// Like the other <see cref="Shadows(XElement?, ColorContext, double, double, StringBuilder, Matrix?, double, bool, double)"/>,
    /// about the room of what casts them; <paramref name="held"/> turns that where the copies are drawn outside of it (the shapes of a
    /// turned group, which lie on the slide).
    /// </summary>
    public static List<ShadowCopy> Shadows(XElement? effectLst, ColorContext colors, Extent extent, StringBuilder defs, Matrix? frame = null,
        double scale = 1, bool moved = false, double reach = 0, Matrix? held = null)
    {
        effectLst = Spelled(effectLst);
        return effectLst?.Element(Ns.A + "outerShdw") == null ? []
            : [.. effectLst.Elements(Ns.A + "outerShdw").Where(s => moved || s.Attribute(Second) != null || Transformed(s)).Reverse()
                .Select(s => Copied(s, effectLst, colors, extent, defs, frame, scale, reach, held))];
    }

    static ShadowCopy Copied(XElement shadow, XElement effectLst, ColorContext colors, Extent extent, StringBuilder defs, Matrix? frame, double scale, double reach, Matrix? held)
    {
        var transform = Cast(shadow, extent, frame, scale);
        if (held is { } turned)
            transform = turned.Then(transform).Then(turned.Invert());
        var blur = Units.ToPx(shadow.Long("blurRad") ?? 0) * scale;
        var color = colors.ResolveChild(shadow) ?? RgbColor.Black;
        if (shadow.Attribute(Second) != null)
            color = new RgbColor(Math.Min(1, color.R + 0.4), Math.Min(1, color.G + 0.4), Math.Min(1, color.B + 0.4), color.A);
        // The filter covers the transformed box, with its glow and its own blur, and room for the shadow's.
        var box = extent.Box;
        var lit = (Units.ToPx(effectLst.Element(Ns.A + "glow").Long("rad") ?? 0) + Units.ToPx(effectLst.Element(Ns.A + "blur").Long("rad") ?? 0)) * 1.5 * Math.Max(1, scale);
        var mapped = Corners((box.X - lit, box.Y - lit, box.W + 2 * lit, box.H + 2 * lit)).Select(c => transform.Map(held is { } corner ? corner.Map(c) : c)).ToList();
        var margin = blur * 2 + 2 + reach;
        var (minX, minY) = (mapped.Min(c => c.X) - margin, mapped.Min(c => c.Y) - margin);
        var (maxX, maxY) = (mapped.Max(c => c.X) + margin, mapped.Max(c => c.Y) + margin);
        var id = $"e{Interlocked.Increment(ref nextId)}";
        defs.Append($"<filter id=\"{id}\" filterUnits=\"userSpaceOnUse\" x=\"{Units.Css(minX)}\" y=\"{Units.Css(minY)}\" width=\"{Units.Css(maxX - minX)}\" height=\"{Units.Css(maxY - minY)}\" color-interpolation-filters=\"sRGB\">" +
                    $"<feGaussianBlur in=\"SourceAlpha\" stdDeviation=\"{Units.Css(blur * 0.35)}\" result=\"sb\"/>" +
                    $"<feFlood flood-color=\"{color.ToHex()}\" flood-opacity=\"{Units.Css4(color.A)}\"/>" +
                    "<feComposite in2=\"sb\" operator=\"in\"/></filter>");
        return new ShadowCopy(id, transform, new EffectModel { Shadow = (0, 0, blur * 0.35, color), Source = false });
    }

    public static (double X, double Y)[] Corners((double X, double Y, double W, double H) box) =>
        [(box.X, box.Y), (box.X + box.W, box.Y), (box.X, box.Y + box.H), (box.X + box.W, box.Y + box.H)];

    /// <summary>
    /// The room a drawing takes: the points of its outline, or its box's corners, and how far it reaches round them. What keeps
    /// still while a shape turns goes by the box round its outline as that is turned, not by its box turned (measured: shadows
    /// and reflections of triangles and ellipses at 30 to 300 degrees).
    /// </summary>
    public readonly record struct Extent(IReadOnlyList<(double X, double Y)> Outline, double Reach = 0)
    {
        public static implicit operator Extent((double X, double Y, double W, double H) box) => new(Corners(box));

        public (double X, double Y, double W, double H) Box => Turned(Matrix.Identity);

        /// <summary>The box round the drawing where <paramref name="turn"/> puts it.</summary>
        public (double X, double Y, double W, double H) Turned(Matrix turn) => Around(Outline.Select(turn.Map), Reach);
    }

    /// <summary>The point of a box that an effect's algn names: a side, a corner or the middle, the middle of the lower edge by default.</summary>
    static (double X, double Y) Anchor(XElement effect, (double X, double Y, double W, double H) box)
    {
        var (x, y) = (effect.Str("algn") ?? "b") switch
        {
            "tl" => (0.0, 0.0), "t" => (0.5, 0), "tr" => (1, 0),
            "l" => (0, 0.5), "ctr" => (0.5, 0.5), "r" => (1, 0.5),
            "bl" => (0, 1), "br" => (1, 1), _ => (0.5, 1),
        };
        return (box.X + x * box.W, box.Y + y * box.H);
    }

    /// <summary>Where an outer shadow puts what casts it (see <see cref="Shadow(XElement?, ColorContext, double, double, StringBuilder, Matrix?, double, bool, double)"/>).</summary>
    static Matrix Cast(XElement shadow, Extent extent, Matrix? frame, double scale)
    {
        var sx = (shadow.Long("sx") ?? 100000) / 100000.0;
        var sy = (shadow.Long("sy") ?? 100000) / 100000.0;
        var kx = Math.Tan((shadow.Long("kx") ?? 0) / 60000.0 * Math.PI / 180);
        var ky = Math.Tan((shadow.Long("ky") ?? 0) / 60000.0 * Math.PI / 180);
        // A shadow that does not rotate with the shape is made on the slide, about the box around the turned shape.
        var turn = Standing(shadow, extent, frame);
        var (ax, ay) = Anchor(shadow, extent.Turned(turn));
        var distance = Units.ToPx(shadow.Long("dist") ?? 0) * scale;
        var direction = (shadow.Long("dir") ?? 0) / 60000.0 * Math.PI / 180;
        // About the box's anchor on the slide: p' = A + M·(p − A) + offset with M = [sx, tan kx; tan ky, sy], the skew
        // not scaled (measured: a flipped shadow keeps its skew's direction); then back into the shape's coordinates.
        var m = new Matrix(sx, ky, kx, sy, 0, 0);
        var onSlide = Matrix.Translate(ax + distance * Math.Cos(direction), ay + distance * Math.Sin(direction)).Then(m).Then(Matrix.Translate(-ax, -ay));
        return turn.Invert().Then(onSlide).Then(turn);
    }

    /// <summary>
    /// How an effect stands to the shape it belongs to: turned about the shape's middle as on the slide (<paramref name="frame"/>)
    /// where it keeps still while the shape turns, else as the shape.
    /// </summary>
    static Matrix Standing(XElement? effect, Extent extent, Matrix? frame) =>
        frame is { } turned && effect.Bool("rotWithShape") == false ? OnSlide(extent, turned) : Matrix.Identity;

    /// <summary>A shape's turn and flips on the slide about the middle of its room.</summary>
    static Matrix OnSlide(Extent extent, Matrix frame)
    {
        var box = extent.Box;
        return (frame with { E = 0, F = 0 }).Then(Matrix.Translate(-(box.X + box.W / 2), -(box.Y + box.H / 2)));
    }

    /// <summary>The box round points, <paramref name="reach"/> larger on every side.</summary>
    public static (double X, double Y, double W, double H) Around(IEnumerable<(double X, double Y)> points, double reach = 0)
    {
        var (left, top, right, bottom) = (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
        foreach (var (x, y) in points)
            (left, top, right, bottom) = (Math.Min(left, x), Math.Min(top, y), Math.Max(right, x), Math.Max(bottom, y));
        return (left - reach, top - reach, right - left + 2 * reach, bottom - top + 2 * reach);
    }

    /// <summary>
    /// The box of a drawing with its glow, its shadow and its reflection, which a perspective camera looks at the middle of (see
    /// Camera.Aim). A turned shape's shadow is boxed on the slide and that box boxed again in the
    /// shape's coordinates, so it is larger than itself (measured: shadows that turn with a shape and that keep still, at 30
    /// degrees).
    /// </summary>
    public static (double X, double Y, double W, double H) Covered(XElement? effectLst, Extent extent, Matrix? frame)
    {
        var points = new List<(double X, double Y)>(Corners(Lit(effectLst, extent.Box)));
        var onSlide = OnSlide(extent, frame ?? Matrix.Identity);
        var turned = Lit(effectLst, extent.Turned(onSlide));
        foreach (var effect in new[] { Spelled(effectLst)?.Element(Ns.A + "outerShdw"), effectLst?.Element(Ns.A + "reflection") })
        {
            if (effect == null)
                continue;
            var cast = Around(Corners(turned).Select(onSlide.Then(Cast(effect, extent, frame, 1)).Then(onSlide.Invert()).Map), Units.ToPx(effect.Long("blurRad") ?? 0));
            points.AddRange(Corners(cast).Select(onSlide.Invert().Map));
        }
        return Around(points);
    }

    /// <summary>The box of a drawing with the glow and the blur round it.</summary>
    static (double X, double Y, double W, double H) Lit(XElement? effectLst, (double X, double Y, double W, double H) box, double scale = 1)
    {
        double Radius(string effect) => effectLst?.Element(Ns.A + effect) is { } e && e.Bool("grow") != false ? Units.ToPx(e.Long("rad") ?? 0) * scale : 0;
        var light = Radius("glow") + Radius("blur");
        return light > 0 ? Around(Corners(box), light) : box;
    }

    /// <summary>
    /// The corners of the box of a drawing with what its effects draw round it, all of which its reflection mirrors and fades
    /// over (measured: a glow and a blur reach their radius beyond it, a shadow its blur's round where it falls). The box is as
    /// upright as the reflection is made: on the slide where that keeps still while the shape turns (<paramref name="frame"/>), a
    /// glow's radius added to the box round the turned shape (measured: reflections of glowing shapes turned by 20 to 90
    /// degrees). <paramref name="letters"/> is the box of the text on it, which casts a shadow too, one that is only moved.
    /// The effects of words pass the outer scale of their line (see <see cref="TextScale"/>).
    /// </summary>
    public static (double X, double Y)[] Reached(XElement? effectLst, Extent extent, Matrix? frame = null, (double X, double Y, double W, double H)? letters = null,
        double scale = 1)
    {
        var upright = Standing(effectLst?.Element(Ns.A + "reflection"), extent, frame);
        var lit = Lit(effectLst, extent.Turned(upright), scale);
        var whole = letters is { } text ? Around([.. Corners(lit), .. Corners(text).Select(upright.Map)]) : lit;
        if (Spelled(effectLst)?.Element(Ns.A + "outerShdw") is { } shadow)
        {
            // Glow and all, it falls where its transform puts it.
            var transform = upright.Then(Cast(shadow, extent, frame, scale)).Then(upright.Invert());
            var cast = Around(Corners(Transformed(shadow) ? lit : whole).Select(transform.Map), Units.ToPx(shadow.Long("blurRad") ?? 0) * scale);
            whole = Around([.. Corners(whole), .. Corners(cast)]);
        }
        return [.. Corners(whole).Select(upright.Invert().Map)];
    }

    /// <summary>
    /// The markup over its reflection (a:reflection): a copy scaled by sx/sy and skewed by kx/ky about the alignment
    /// point of <paramref name="extent"/> (bl with sy = -100 % mirrors it about the bottom edge), moved by dist in
    /// direction dir, faded along fadeDir (90° by default, top to bottom of the copy) from stA at stPos to endA at
    /// endPos (fractions of the copy's extent) and blurred by blurRad. A reflection that does not rotate with its
    /// shape (rotWithShape 0, given the shape's turn in <paramref name="frame"/>) mirrors the turned shape on the
    /// slide (measured). Without a reflection the markup is returned unchanged; without the original
    /// (<paramref name="original"/> false, effect graphs) only the reflection is returned. Text has its distance in
    /// the box and passes <paramref name="distanceScale"/> 0, and its blur scale (see <see cref="TextScale"/>).
    /// </summary>
    public static string Reflection(XElement? effectLst, string markup, Extent extent, StringBuilder defs, Matrix? frame = null,
        bool original = true, double distanceScale = 1, double blurScale = 1, (double X, double Y)[]? reached = null)
    {
        if (effectLst?.Element(Ns.A + "reflection") == null || markup.Length == 0)
            return markup;
        var reflection = ReflectionOf(effectLst, extent, defs, frame, distanceScale, blurScale, reached)!;
        var reflected = Reflected(reflection);
        if (original)
            return $"{reflected}{Mirroring(reflection)}{markup}</g>";
        defs.Append($"{Mirroring(reflection)}{markup}</g>");
        return reflected;
    }

    /// <summary>
    /// A reflection's definitions (see <see cref="Reflection"/>), appended to <paramref name="defs"/>: its fade as a
    /// mask and its blur; returns the reflection with their number, or null without a reflection. What is reflected
    /// is the group rf + number (see <see cref="Reflected"/>). The fade runs over all that is reflected,
    /// <paramref name="reached"/> where more is than the box (see <see cref="Reached"/>). A text's
    /// (<paramref name="letters"/>) fades over its box whatever it casts, and mirrors only what stands above the box's bottom
    /// (measured: of a glow round letters what lies below it is left out, a sharp edge there).
    /// </summary>
    public static ReflectionModel? ReflectionOf(XElement? effectLst, Extent extent, StringBuilder defs,
        Matrix? frame = null, double distanceScale = 1, double blurScale = 1, (double X, double Y)[]? reached = null, bool letters = false)
    {
        if (Mirrored(effectLst, extent, frame, distanceScale, blurScale, reached) is not { } mirrored)
            return null;
        var (reflection, margin) = mirrored;
        var box = extent.Box;
        var n = Interlocked.Increment(ref nextId);
        var all = reached != null ? Around(reached) : box;
        var region = $"x=\"{Units.Css(all.X - margin)}\" y=\"{Units.Css(all.Y - margin)}\" width=\"{Units.Css(all.W + 2 * margin)}\" height=\"{Units.Css(all.H + 2 * margin)}\"";
        defs.Append($"<linearGradient id=\"rg{n}\" gradientUnits=\"userSpaceOnUse\" x1=\"{Units.Css(reflection.From.X)}\" y1=\"{Units.Css(reflection.From.Y)}\" x2=\"{Units.Css(reflection.To.X)}\" y2=\"{Units.Css(reflection.To.Y)}\">" +
                    $"<stop offset=\"0\" stop-color=\"#fff\" stop-opacity=\"{Units.Css4(reflection.FromAlpha)}\"/><stop offset=\"1\" stop-color=\"#fff\" stop-opacity=\"{Units.Css4(reflection.ToAlpha)}\"/></linearGradient>");
        defs.Append($"<mask id=\"rm{n}\" maskUnits=\"userSpaceOnUse\" {region}><rect {region} fill=\"url(#rg{n})\"/></mask>");
        if (reflection.Blurred)
            defs.Append($"<filter id=\"rb{n}\" {(all == box ? "x=\"-0.2\" y=\"-0.2\" width=\"1.4\" height=\"1.4\"" : $"filterUnits=\"userSpaceOnUse\" {region}")}>" +
                        $"<feGaussianBlur stdDeviation=\"{Units.Css(reflection.Sigma)}\"/></filter>");
        (double X, double Y, double W, double H)? cut = letters ? (box.X - margin, box.Y - margin, box.W + 2 * margin, box.H + margin) : null;
        if (cut is var (x, y, w, h))
            defs.Append($"<clipPath id=\"rc{n}\"><rect x=\"{Units.Css(x)}\" y=\"{Units.Css(y)}\" width=\"{Units.Css(w)}\" height=\"{Units.Css(h)}\"/></clipPath>");
        return reflection with { Id = n, Cut = cut };
    }

    /// <summary>What <see cref="ReflectionOf"/> defines, without a number, and how far (pixels) round what is reflected its reflection may lie.</summary>
    public static (ReflectionModel Reflection, double Margin)? Mirrored(XElement? effectLst, Extent extent, Matrix? frame = null,
        double distanceScale = 1, double blurScale = 1, (double X, double Y)[]? reached = null)
    {
        var reflection = effectLst?.Element(Ns.A + "reflection");
        if (reflection == null)
            return null;
        double Fraction(string name, double fallback) => (reflection.Long(name) ?? fallback * 100000) / 100000.0;
        double Angle(string name, double fallback) => (reflection.Long(name) ?? fallback * 60000) / 60000.0 * Math.PI / 180;
        var (sx, sy) = (Fraction("sx", 1), Fraction("sy", 1));
        var (kx, ky) = (Math.Tan(Angle("kx", 0)), Math.Tan(Angle("ky", 0)));
        var distance = Units.ToPx(reflection.Long("dist") ?? 0) * distanceScale;
        var direction = Angle("dir", 0);
        var blur = Units.ToPx(reflection.Long("blurRad") ?? 0) * blurScale;

        // On the slide for reflections that keep still (about the box around the turned shape), else in the shape.
        var turn = Standing(reflection, extent, frame);
        var (ax, ay) = Anchor(reflection, extent.Turned(turn));
        var m = new Matrix(sx, ky, kx, sy, 0, 0);
        var onSlide = Matrix.Translate(ax + distance * Math.Cos(direction), ay + distance * Math.Sin(direction)).Then(m).Then(Matrix.Translate(-ax, -ay));
        var transform = turn.Invert().Then(onSlide).Then(turn);

        // The fade runs along fadeDir across the copy (on the slide when the reflection keeps still).
        var fade = Angle("fadeDir", 90);
        var back = turn.Invert();
        var (fx, fy) = (back.A * Math.Cos(fade) + back.C * Math.Sin(fade), back.B * Math.Cos(fade) + back.D * Math.Sin(fade));
        var length = Math.Sqrt(fx * fx + fy * fy);
        (fx, fy) = length > 1e-9 ? (fx / length, fy / length) : (0, 1);
        var all = reached != null ? Around(reached) : extent.Box;
        var along = (reached ?? Corners(extent.Box)).Select(transform.Map).Select(c => c.X * fx + c.Y * fy).ToList();
        var (low, span) = (along.Min(), Math.Max(1e-6, along.Max() - along.Min()));
        var (start, end) = (low + Fraction("stPos", 0) * span, low + Fraction("endPos", 1) * span);
        var (stA, endA) = (Fraction("stA", 1), Fraction("endA", 0));
        return (new ReflectionModel(0, transform, blur > 0, blur * 0.35, (fx * start, fy * start), (fx * end, fy * end), stA, endA), all.W + all.H + blur * 3 + distance);
    }

    /// <summary>
    /// The start of the group a reflection copies. In the copy the browser finds the rules of the page's styles only by what the
    /// group holds itself: its class stands for the page around it.
    /// </summary>
    public static string Mirroring(ReflectionModel reflection) => $"<g id=\"rf{reflection.Id}\" class=\"rf\">";

    /// <summary>The reflected copy of the group rf + number, through its definitions (see <see cref="ReflectionOf"/>).</summary>
    public static string Reflected(ReflectionModel reflection)
    {
        var n = reflection.Id;
        return $"<g mask=\"url(#rm{n})\"><g{(reflection.Blurred ? $" filter=\"url(#rb{n})\"" : "")}><g transform=\"{reflection.Transform.Css()}\"" +
               $"{(reflection.Cut != null ? $" clip-path=\"url(#rc{n})\"" : "")}><use href=\"#rf{n}\"/></g></g></g>";
    }

    /// <summary>
    /// The reflection of what stands in divs of its own (a group's shapes): a window over where it falls that fades it, in it
    /// the drawing blurred and mirrored. Three divs, which <see cref="WindowEnd"/> closes after the drawing.
    /// </summary>
    public static string Window(ReflectionModel reflection, (double X, double Y, double W, double H) window)
    {
        // A CSS gradient's line runs through the middle of its box, as long as the box is across it.
        var (x, y, w, h) = window;
        var (dx, dy) = (reflection.To.X - reflection.From.X, reflection.To.Y - reflection.From.Y);
        var length = Math.Sqrt(dx * dx + dy * dy);
        (dx, dy) = length > 1e-6 ? (dx / length, dy / length) : (0, 1);
        double Along((double X, double Y) p) => (p.X - x - w / 2) * dx + (p.Y - y - h / 2) * dy + (Math.Abs(w * dx) + Math.Abs(h * dy)) / 2;
        var fade = $"linear-gradient({Units.Css4(Math.Atan2(dx, -dy) * 180 / Math.PI)}deg,rgba(0,0,0,{Units.Css4(reflection.FromAlpha)}) {Units.Css(Along(reflection.From))}px," +
                   $"rgba(0,0,0,{Units.Css4(reflection.ToAlpha)}) {Units.Css(Along(reflection.To))}px)";
        var blur = reflection.Blurred ? $";filter:blur({Units.Css(reflection.Sigma)}px)" : "";
        return $"<div class=\"grp\" style=\"left:{Units.Css(x)}px;top:{Units.Css(y)}px;width:{Units.Css(w)}px;height:{Units.Css(h)}px;-webkit-mask-image:{fade};mask-image:{fade}\">" +
               $"<div class=\"grp\" style=\"left:{Units.Css(-x)}px;top:{Units.Css(-y)}px{blur}\"><div class=\"grp\" style=\"transform:{reflection.Transform.Css()}\">";
    }

    public const string WindowEnd = "</div></div></div>";
}
