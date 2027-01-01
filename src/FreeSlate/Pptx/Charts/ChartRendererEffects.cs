using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// Shadows, glow and soft edges of what a chart shows (catalog: chart.formatting). The shadows of a group lie beneath all
/// its shapes and lines, the glow of its markers there too; all other glow lies right beneath what glows, over what was
/// drawn before. The columns of a series, its area, its line and its markers each cast as one picture, a slice and a
/// bubble by itself, a scaled shadow about the middle of that picture (measured in print: xlsx/print/c-effects; that no
/// slice shades the one beside it also in PowerPoint's pictures of local/legacy-pie).
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>How far the ink of a drawing may reach beyond its box (pixels): half its outline, the tips of its corners.</summary>
    const double InkReach = 24;

    /// <summary>The filters made for effects, by what they say and which of them they draw; null for none.</summary>
    readonly Dictionary<(string Effects, SvgEffects.Parts Parts), string?> effects = [];

    /// <summary>What lies beneath all shapes and lines of the group being drawn; null outside of one.</summary>
    StringBuilder? beneath;

    /// <summary>The shapes of the series being drawn that cast as one picture; null where each casts by itself.</summary>
    List<Caster>? casters;

    /// <summary>Shapes with the same effects, and the box around them.</summary>
    sealed class Caster(XElement effects, Box box)
    {
        public XElement Effects => effects;
        public Box Box { get; set; } = box;
        public StringBuilder Shapes { get; } = new();
    }

    static Box Around((double X, double Y, double W, double H) bounds) => new(bounds.X, bounds.Y, bounds.W, bounds.H);

    static Box Around(Box one, Box other)
    {
        var (x, y) = (Math.Min(one.X, other.X), Math.Min(one.Y, other.Y));
        return new Box(x, y, Math.Max(one.Right, other.Right) - x, Math.Max(one.Bottom, other.Bottom) - y);
    }

    string? Filter(XElement effectLst, SvgEffects.Parts parts)
    {
        var key = (effectLst.ToString(SaveOptions.DisableFormatting), parts);
        if (!effects.TryGetValue(key, out var id))
            effects[key] = id = SvgEffects.Filter(effectLst, colors, width * PxPerPt, height * PxPerPt, defs, parts: parts, flat: true);
        return id;
    }

    string Filtered(XElement effectLst, SvgEffects.Parts parts, string markup) =>
        Filter(effectLst, parts) is { } filter ? $"<g filter=\"url(#{filter})\">{markup}</g>" : "";

    /// <summary>The shadow and the glow of a drawing in a box: pictures of their own, so that the drawing stays what it is.</summary>
    (string Shadow, string Glow) Cast(XElement effectLst, string markup, Box box)
    {
        var (shadow, glow) = (Filtered(effectLst, SvgEffects.Parts.Shadow, markup), Filtered(effectLst, SvgEffects.Parts.Glow, markup));
        // One that is scaled or skewed is a changed copy, made about the drawing's box, of the drawing with its glow, its blur
        // and its soft edges.
        foreach (var copy in SvgEffects.Shadows(effectLst, colors, box.W * PxPerPt, box.H * PxPerPt, defs, reach: InkReach).AsEnumerable().Reverse())
        {
            var (x, y) = (box.X * PxPerPt, box.Y * PxPerPt);
            if (effectLst.Elements().Any(e => e.Name.LocalName is "glow" or "blur" or "softEdge")
                && Filtered(effectLst, SvgEffects.Parts.Glow | SvgEffects.Parts.Shape | SvgEffects.Parts.SoftEdge, markup) is { Length: > 0 } formed)
                markup = formed;
            shadow = $"<g transform=\"translate({Units.Css(x)} {Units.Css(y)})\"><g filter=\"url(#{copy.Filter})\">" +
                     $"<g transform=\"{copy.Transform.Then(Matrix.Translate(-x, -y)).Css()}\">{markup}</g></g></g>{shadow}";
        }
        return (shadow, glow);
    }

    /// <summary>A drawing with what its effects do to itself: an inner shadow, a blur, soft edges.</summary>
    string Formed(XElement effectLst, string markup) =>
        Filtered(effectLst, SvgEffects.Parts.Shape | SvgEffects.Parts.SoftEdge, markup) is { Length: > 0 } formed ? formed : markup;

    /// <summary>What is drawn of an element outside of the series (a box, gridlines, an axis) with the effects of its c:spPr.</summary>
    string Effected(XElement? spPr, string markup, Box box)
    {
        if (markup.Length == 0 || spPr?.Element(Ns.A + "effectLst") is not { HasElements: true } effectLst)
            return markup;
        var (shadow, glow) = Cast(effectLst, markup, box);
        return shadow + glow + Formed(effectLst, markup);
    }

    /// <summary>
    /// The effects on a bar, slice, area or bubble: the point's own a:effectLst, else the series', else in a legacy style
    /// the theme's effect style 2 (level 2) or 3 (levels 3 and 5); null without any.
    /// </summary>
    XElement? PointEffects(ChartSeries series, int point) =>
        (series.Points.TryGetValue(point, out var dPt) ? dPt.Element(Ns.C + "spPr")?.Element(Ns.A + "effectLst") : null)
        ?? series.SpPr?.Element(Ns.A + "effectLst") ?? LegacyEffects();

    /// <summary>The effects on a marker: its own; those of the series are the line's.</summary>
    XElement? MarkerEffects(ChartSeries series, int point)
    {
        static XElement? Own(XElement? of) => of?.Element(Ns.C + "marker")?.Element(Ns.C + "spPr")?.Element(Ns.A + "effectLst");
        return (series.Points.TryGetValue(point, out var dPt) ? Own(dPt) : null) ?? Own(series.Element) ?? LegacyEffects();
    }

    /// <summary>The effects a legacy style gives data points, not lines: the theme's effect style 2 at level 2, 3 at levels 3 and 5.</summary>
    XElement? LegacyEffects()
    {
        var themed = legacy?.Level switch { 2 => 2, 3 or 5 => 3, _ => 0 };
        return themed >= 1 && themed <= colors.Theme.EffectStyles.Count ? colors.Theme.EffectStyles[themed - 1].Element(Ns.A + "effectLst") : null;
    }

    /// <summary>
    /// A data point's shape in its fill and outline with its effects. The outline lies over a shadow within the shape
    /// (measured in print on areas of the style 285, pies of 252 and sunbursts of 382).
    /// </summary>
    string ShapePart(ChartSeries series, int point, Box box, Fill fill, Outline? outline, Func<Fill, Outline?, string> draw) =>
        outline is { Visible: true } && PointEffects(series, point)?.Element(Ns.A + "innerShdw") != null
            ? ShapePart(series, point, box, draw(fill, null)) + Part(series, point, draw(Fill.None, outline))
            : ShapePart(series, point, box, draw(fill, outline));

    /// <summary>A data point's shape in a box as a part (see <see cref="Part"/>), with its effects.</summary>
    string ShapePart(ChartSeries series, int point, Box box, string markup, bool marker = false)
    {
        if (markup.Length == 0 || (marker ? MarkerEffects(series, point) : PointEffects(series, point)) is not { HasElements: true } effectLst)
            return Part(series, point, markup);
        var glow = "";
        if (casters == null)
        {
            (var shadow, glow) = Cast(effectLst, markup, box);
            if (beneath == null)
                glow = shadow + glow;
            else
                beneath.Append(shadow);
        }
        else
        {
            var caster = casters.Find(c => c.Effects == effectLst || XNode.DeepEquals(c.Effects, effectLst));
            if (caster == null)
                casters.Add(caster = new Caster(effectLst, box));
            caster.Box = Around(caster.Box, box);
            caster.Shapes.Append(markup);
        }
        return Part(series, point, glow + Formed(effectLst, markup));
    }

    /// <summary>The shapes of a series that cast as one picture, columns or markers.</summary>
    string Together(Func<string> draw, bool markers = false)
    {
        casters = [];
        var drawn = draw();
        var glows = new StringBuilder();
        foreach (var caster in casters)
        {
            var (shadow, glow) = Cast(caster.Effects, caster.Shapes.ToString(), caster.Box);
            (beneath ?? glows).Append(shadow);
            (markers && beneath != null ? beneath : glows).Append(glow);
        }
        casters = null;
        return glows + drawn;
    }

    /// <summary>
    /// The glow of a series' line, whose shadow goes beneath the group. Both end where the plot area does
    /// (<paramref name="plot"/>; null where the line may leave it).
    /// </summary>
    string LineGlow(ChartSeries series, string line, Box box, Box? plot)
    {
        if (line.Length == 0 || series.SpPr?.Element(Ns.A + "effectLst") is not { HasElements: true } effectLst)
            return "";
        var (shadow, glow) = Cast(effectLst, line, box);
        string Within(string markup) => markup.Length == 0 || plot == null ? markup : Cut(plot) + markup + "</g>";
        if (beneath == null)
            return Within(shadow + glow);
        beneath.Append(Within(shadow));
        return Within(glow);
    }

    /// <summary>
    /// The shapes of a group over their shadows. Those that stand on the axes end a pixel past the plot area
    /// <paramref name="clip"/> with their shadows and glow, not to be seen below the axis, in the window as well (PowerPoint's
    /// pictures of local/legacy-column show none there either); on sheets their outlines and bubbles, too (measured:
    /// xlsx/print/c-outlines).
    /// </summary>
    string Shadowed(Func<string> draw, Box? clip = null)
    {
        beneath = new StringBuilder();
        var drawn = draw();
        var under = beneath.ToString();
        beneath = null;
        bool Holds(string what) => drawn.Contains(what, StringComparison.Ordinal);
        return clip is { } plot && (under.Length > 0 || Holds(" filter=") || Classic && (Holds(" stroke=") || Holds("<circle")))
            ? Cut(plot) + under + drawn + "</g>" : under + drawn;
    }
}
