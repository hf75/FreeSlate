using System.Text;
using FreeSlate.Drawing;

namespace FreeSlate.Html;

/// <summary>Turns fills and outlines into SVG paint attributes; gradients, patterns and images go into defs.</summary>
public sealed partial class SvgPaint
{
    int nextId;

    /// <summary>A document-unique id for defs (gradients, patterns, clip paths).</summary>
    public string NewId(string prefix) => $"{prefix}{++nextId}";

    /// <summary>
    /// Whether stretched pictures are drawn as clipped images (PictureImage) rather than pattern fills: for pages that
    /// are printed (Word documents), where browsers turn picture patterns into bitmaps of 72 dpi. Slides keep the
    /// pattern, whose repeated edge pixels follow PowerPoint's picture edges on screen a little closer
    /// (tests/corpus/pptx/generated/pictures 99.6 % with it, 99.4 % with images).
    /// </summary>
    public bool PrintedPictures { get; init; }

    /// <summary>
    /// Whether dash patterns repeat in units of the line's exact width (Word: docx/local/wae-box and wae-box2 print
    /// lines of 0.25, 0.5, 0.75, 1, 1.25, 2, 2.5 and 4 pt dashed 1:0.75, 2:1.5, 3:2.25, 1:1, 3.75:1.25, 8:6, 20:7.5 and
    /// 12:4 pt) rather than of its width in whole pixels (PowerPoint, see <see cref="Dashes.Unit"/>).
    /// </summary>
    public bool ExactDashes { get; init; }

    /// <summary>
    /// Whether circle path gradients keep to the middle of their tile whatever their focus (Excel's pages: xlsx/print/c-circles;
    /// Word: its PDFs of LibreOffice's
    /// extras-ooxmlexport/fdo78957, tdf120551 and chart-data-label-char-color shade such fills along circles about the
    /// box's middle out to its corners), not shrunk towards the focus as PowerPoint draws them.
    /// </summary>
    public bool CenteredCircles { get; init; }

    /// <summary>
    /// Whether gradients along rectangles and outlines run down to a point, that about which their tile shrinks to their
    /// focus, though that is a rectangle (Excel's pages: xlsx/print/c-circles, a focus of 20/30/50/10 ends at 29 and 75 %;
    /// its windows show the rectangle).
    /// </summary>
    public bool FocusPoints { get; init; }

    /// <summary>
    /// Whether gradients of two colors run as on a shape in a 3D scene (see <see cref="PowerPointStops"/>): so Excel's window shows them on shapes and charts,
    /// those with translucent colors, too (xlsx/view/v-gradients, every channel within a level). On paper Excel mixes them as the other programs do.
    /// </summary>
    public bool Lit { get; init; }

    /// <summary>The stops of a gradient as it is drawn here.</summary>
    List<GradientStop> Mixed(GradientFill gradient) => PowerPointStops(Lit ? gradient with { Lit = true } : gradient);

    /// <summary>
    /// Where patterns lie that keep to the paper or the screen instead of the shapes they fill; null where they begin with
    /// the shape, a pixel to a bit. Excel lays them so (see <see cref="PatternGrid"/>).
    /// </summary>
    internal PatternGrid? Patterns { get; set; }

    /// <summary>The same for the patterns in charts of the newer kinds, which Excel lays from elsewhere.</summary>
    internal PatternGrid? NewerPatterns { get; set; }

    /// <summary>How many patterns there are so far.</summary>
    internal int PatternCount { get; private set; }

    /// <summary>What the dashes of a line without a width are shares of: a point, in pixels.</summary>
    public const double HairUnit = 96 / 72.0;

    /// <summary>The unit of an outline's dash pattern in pixels (see <see cref="ExactDashes"/>).</summary>
    public double DashUnit(Outline outline) =>
        outline.Hair ? HairUnit : ExactDashes && outline.WidthEmu > 0 ? Units.ToPx(outline.WidthEmu) : Dashes.Unit(Math.Max(Units.ToPx(outline.WidthEmu), 0.5));

    /// <summary>fill/fill-opacity attributes for a shape box of w × h pixels whose origin lies at <paramref name="origin"/> on the slide.</summary>
    /// <param name="outline">The shape's outline as path data in the box, for gradients that follow it (path="shape").</param>
    /// <param name="offset">Where the w × h box lies in the shape's coordinates: a gradient spans the bounds of the path
    /// it fills (see SlideRenderer).</param>
    /// <param name="place">Where the box stands on the slide's pixels, where that is known and it is not turned by another angle than a quarter: a picture's tile lies on them.</param>
    public string Fill(Fill fill, double w, double h, StringBuilder defs, double shapeRotation = 0, (double X, double Y) origin = default,
        string? outline = null, (double X, double Y) offset = default, Rendering.FramePlace place = default) => fill switch
    {
        SolidFill s => Color("fill", s.Color),
        GradientFill g => $" fill=\"url(#{Gradient(g, w, h, defs, shapeRotation, outline, offset)})\"",
        PatternFill { Hatch: { } lines } p => $" fill=\"url(#{Hatched(p, lines, w, h, defs, Placed(null, offset))})\"",
        PatternFill p => $" fill=\"url(#{Pattern(p, defs, origin)})\"",
        PictureFill p => $" fill=\"url(#{Picture(p, w, h, defs, place)})\"",
        SlideFill { Fill: SolidFill s } => Color("fill", s.Color),
        SlideFill { Fill: PatternFill { Hatch: { } lines } p } s => $" fill=\"url(#{Hatched(p, lines, s.Width, s.Height, defs, Placed(s, default))})\"",
        SlideFill { Fill: GradientFill { Path: not "shape" } g } s => $" fill=\"url(#{Gradient(g with { RotateWithShape = true }, s.Width, s.Height, defs, 0, placed: Placed(s, default))})\"",
        SlideFill s => $" fill=\"url(#{SlidePattern(s, defs)})\"",
        _ => " fill=\"none\"",
    };

    /// <summary>Where a box lies in the coordinates of what is filled, as SVG says it: that of the slide's fill, or one with an offset; empty where both begin at one place.</summary>
    static string Placed(SlideFill? slide, (double X, double Y) offset) => slide?.ToShape is var (a, b, c, d, e, f)
        ? $"matrix({Units.Css4(a)} {Units.Css4(b)} {Units.Css4(c)} {Units.Css4(d)} {Units.Css(e)} {Units.Css(f)})"
        : offset == default ? "" : $"translate({Units.Css(offset.X)} {Units.Css(offset.Y)})";

    static string Transform(string name, string transform) => transform.Length > 0 ? $" {name}=\"{transform}\"" : "";

    /// <summary>The lines of a hatch over a box of w × h pixels. On a screen they are half a pixel wide: as thin as on paper they could not be seen.</summary>
    string Hatched(PatternFill p, HatchLines lines, double w, double h, StringBuilder defs, string placed)
    {
        const double Wide = 0.5;
        var id = NewId("t");
        var apart = lines.Step * 96 / 72;
        var sides = $"width=\"{Units.Css(w)}\" height=\"{Units.Css(h)}\"";
        var layers = new StringBuilder(p.Background.A > 0 ? $"<rect {sides}{Color("fill", p.Background)}/>" : "");
        foreach (var turn in lines.Turns)
        {
            var way = NewId("t");
            defs.Append($"<pattern id=\"{way}\" patternUnits=\"userSpaceOnUse\" width=\"{Units.Css4(apart)}\" height=\"{Units.Css4(apart)}\" " +
                        $"patternTransform=\"translate({Units.Css4(lines.Start)} {Units.Css4(lines.Start)}) rotate({Units.Css4(-turn)}) translate(0 {Units.Css4(-apart / 2)})\">" +
                        $"<path d=\"M0 {Units.Css4(apart / 2)}H{Units.Css4(apart)}\"{Color("stroke", p.Foreground)} stroke-width=\"{Units.Css(Wide)}\"/></pattern>");
            layers.Append($"<rect {sides} fill=\"url(#{way})\"/>");
        }
        defs.Append($"<pattern id=\"{id}\" patternUnits=\"userSpaceOnUse\" {sides}{Transform("patternTransform", placed)}>{layers}</pattern>");
        return id;
    }

    /// <summary>The slide background as one pattern tile covering the slide, mapped into the shape's coordinates.</summary>
    string SlidePattern(SlideFill s, StringBuilder defs)
    {
        var id = NewId("sb");
        var paint = Fill(s.Fill, s.Width, s.Height, defs);
        var (a, b, c, d, e, f) = s.ToShape;
        defs.Append($"<pattern id=\"{id}\" patternUnits=\"userSpaceOnUse\" width=\"{Units.Css(s.Width)}\" height=\"{Units.Css(s.Height)}\" " +
                    $"patternTransform=\"matrix({Units.Css4(a)} {Units.Css4(b)} {Units.Css4(c)} {Units.Css4(d)} {Units.Css(e)} {Units.Css(f)})\">" +
                    $"<rect width=\"{Units.Css(s.Width)}\" height=\"{Units.Css(s.Height)}\"{paint}/></pattern>");
        return id;
    }

    /// <summary>
    /// A preset pattern as an 8×8 pixel tile. PowerPoint aligns the tiles to the slide, so the pattern is shifted
    /// by the shape's position (harvested and verified: tools/Fidelity harvest-patterns).
    /// </summary>
    string Pattern(PatternFill p, StringBuilder defs, (double X, double Y) origin)
    {
        PatternCount++;
        var id = NewId("t");
        var tile = p.Bits ?? PatternPresets.Tiles.GetValueOrDefault(p.Preset) ?? PatternPresets.Tiles["pct50"];
        var bits = new StringBuilder();
        for (var row = 0; row < 8; row++)
        {
            for (var column = 0; column < 8; column++)
            {
                if ((tile[row] & (0x80 >> column)) != 0)
                    bits.Append($"M{column} {row}h1v1h-1z");
            }
        }
        // A pattern of its own may have bits larger than a pixel (Word's VML patterns: a point).
        var period = 8 * p.Cell;
        double Phase(double v) => ((-v % period) + period) % period;
        var scale = Math.Abs(p.Cell - 1) < 1e-9 ? "" : $" scale({Units.Css4(p.Cell)})";
        var place = p.ToShape is var (a, b, c, d, e, f)
            ? $"matrix({Units.Css4(a)} {Units.Css4(b)} {Units.Css4(c)} {Units.Css4(d)} {Units.Css(e)} {Units.Css(f)})"
            : Patterns is var (x, y, across, down) && p.Bits == null ? $"matrix({Units.Css4(across)} 0 0 {Units.Css4(down)} {Units.Css4(x)} {Units.Css4(y)})"
            : $"translate({Units.Css(Phase(origin.X))} {Units.Css(Phase(origin.Y))})";
        // Bits much smaller than a pixel, a printer's in cells, have no pixels to lie on: a browser shows them mixed, not one of them for all.
        var crisp = p.Cell < 0.5 ? "" : " shape-rendering=\"crispEdges\"";
        defs.Append($"<pattern id=\"{id}\" patternUnits=\"userSpaceOnUse\" width=\"8\" height=\"8\" patternTransform=\"{place}{scale}\">" +
                    $"<rect width=\"8\" height=\"8\"{Color("fill", p.Background)}{crisp}/>" +
                    (bits.Length > 0 ? $"<path d=\"{bits}\"{Color("fill", p.Foreground)}{crisp}/>" : "") +
                    "</pattern>");
        return id;
    }

    /// <summary>
    /// The paint attributes of an outline; <paramref name="closed"/> tells whether the stroked path consists of closed
    /// figures only, where round-capped dashes start where the pattern does (see <see cref="Dashes"/>).
    /// </summary>
    /// <param name="offset">Where the w × h box lies in the stroked path's coordinates, as for <see cref="Fill"/>.</param>
    /// <param name="drawnWidth">The width the stroke is drawn with where the renderer puts it on whole pixels as
    /// PowerPoint does (the dashes keep following the outline's own width).</param>
    public string Stroke(Outline? outline, double w, double h, StringBuilder defs, (double X, double Y) origin = default, bool closed = false,
        (double X, double Y) offset = default, double? drawnWidth = null)
    {
        if (outline is not { Visible: true })
            return " stroke=\"none\"";

        var width = drawnWidth ?? Math.Max(Units.ToPx(outline.WidthEmu), 0.5);
        var sb = new StringBuilder(outline.Fill switch
        {
            SolidFill s => Color("stroke", s.Color),
            GradientFill g => $" stroke=\"url(#{Gradient(g, w, h, defs, 0, offset: offset)})\"",
            // Pattern outlines show the pattern itself, aligned to the slide like pattern fills (catalog: line.fill).
            PatternFill p => $" stroke=\"url(#{Pattern(p, defs, origin)})\"",
            _ => " stroke=\"#000\"",
        });
        sb.Append(outline.Hair ? " stroke-width=\"1\" vector-effect=\"non-scaling-stroke\"" : $" stroke-width=\"{Units.Css(width)}\"");
        var dash = Dashes.Pattern(outline);
        // PowerPoint ends dashes flat under square caps; only an open line's ends get them (Dashes.SquareEnds).
        var squareDashes = outline.Cap == "sq" && dash is { Length: > 0 };
        sb.Append(outline.Cap switch { "rnd" => " stroke-linecap=\"round\"", "sq" when !squareDashes => " stroke-linecap=\"square\"", _ => "" });
        sb.Append(outline.Join switch
        {
            "round" => " stroke-linejoin=\"round\"",
            "bevel" => " stroke-linejoin=\"bevel\"",
            _ => $" stroke-linejoin=\"miter\" stroke-miterlimit=\"{Units.Css(Math.Max(1, outline.MiterLimit))}\"",
        });
        if (dash is { Length: > 0 })
        {
            // Round caps lie within PowerPoint's dashes and a round dash is at least as long as the line is wide:
            // SVG adds the caps to every dash, so the dashes shrink by the cap and the spaces take what they lose. On
            // closed figures the dashes start where the pattern does; an open line's pattern starts half a width
            // before the line, where its cap begins (measured with generated/lines-dash: a 0.5:2 pattern on a round
            // 4 pt line repeats every 3 widths; dots on an ellipse lie on [0, 1) widths, on a line on [-½, ½)).
            var round = outline.Cap == "rnd";
            var unit = DashUnit(outline);
            var lengths = new double[dash.Length + dash.Length % 2];
            for (var i = 0; i < dash.Length; i += 2)
            {
                var (d, space) = (dash[i], i + 1 < dash.Length ? dash[i + 1] : 0);
                (lengths[i], lengths[i + 1]) = round ? (Math.Max(0, d - 1), space + 1) : (d, space);
            }
            // Four decimals: a pattern of a third of a pixel would otherwise drift by a pixel along 200 (a table's 1 pt
            // border, see TableRenderer.Draw).
            sb.Append($" stroke-dasharray=\"{string.Join(' ', lengths.Select(d => Units.Css4(d * unit)))}\"");
            if (round && closed)
                sb.Append($" stroke-dashoffset=\"{Units.Css(-unit / 2)}\"");
        }
        return sb.ToString();
    }

    static string Color(string attribute, RgbColor color) =>
        color.A < 0.999
            ? $" {attribute}=\"{color.ToHex()}\" {attribute}-opacity=\"{Units.Css4(color.A)}\""
            : $" {attribute}=\"{color.ToHex()}\"";

    /// <summary>Rough share of foreground pixels until patterns are drawn as real SVG patterns.</summary>
    static double PatternDensity(string preset) => preset switch
    {
        _ when preset.StartsWith("pct", StringComparison.Ordinal) && int.TryParse(preset[3..], out var pct) => pct / 100.0,
        _ when preset.StartsWith("lt", StringComparison.Ordinal) => 0.25,
        _ when preset.StartsWith("dk", StringComparison.Ordinal) => 0.5,
        _ => 0.35,
    };

    /// <param name="placed">Where the box lies in the coordinates of what is filled (see <see cref="Placed"/>), beyond its offset.</param>
    string Gradient(GradientFill g, double w, double h, StringBuilder defs, double shapeRotation, string? outline = null, (double X, double Y) offset = default, string placed = "")
    {
        var id = NewId("g");
        var stops = StopMarkup(Mixed(g));
        var shift = (placed.Length > 0 ? placed + " " : "") + (offset == default ? "" : $"translate({Units.Css(offset.X)} {Units.Css(offset.Y)}) ");

        var counterRotation = g.RotateWithShape ? "" : $" rotate({Units.Css(-shapeRotation)} {Units.Css(w / 2)} {Units.Css(h / 2)})";
        // A gradient that keeps the slide's directions in a shape turned by quarter turns or flipped, its groups' turns
        // and flips included: laid out over the shape's box as the slide sees it, then taken into the shape (measured:
        // the Open XML SDK's o09_Performance_typical, a band in a turned and flipped group shaded from left to right).
        if (!g.RotateWithShape && g.Unturn is var (ua, ub, uc, ud) && g.Angle != null && (Math.Abs(ua * ub) + Math.Abs(uc * ud)) < 1e-9)
        {
            var (bw, bh) = Math.Abs(ua) > 0.5 ? (w, h) : (h, w);
            counterRotation = $" translate({Units.Css(w / 2)} {Units.Css(h / 2)}) matrix({Units.Css4(ua)} {Units.Css4(ub)} {Units.Css4(uc)} {Units.Css4(ud)} 0 0) translate({Units.Css(-bw / 2)} {Units.Css(-bh / 2)})";
            (w, h) = (bw, bh);
        }
        if (g.Angle is { } angle)
        {
            var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
            string coords;
            if (g.Scaled)
            {
                // The angle applies in the unit square, which is then stretched to the shape box.
                var half = (Math.Abs(cos) + Math.Abs(sin)) / 2;
                coords = $"x1=\"{Units.Css4(0.5 - half * cos)}\" y1=\"{Units.Css4(0.5 - half * sin)}\" x2=\"{Units.Css4(0.5 + half * cos)}\" y2=\"{Units.Css4(0.5 + half * sin)}\" " +
                         $"gradientTransform=\"{shift}{counterRotation.Trim()} scale({Units.Css(w)} {Units.Css(h)})\"";
            }
            else
            {
                var half = (Math.Abs(w * cos) + Math.Abs(h * sin)) / 2;
                var transform = (shift + counterRotation.Trim()).Trim();
                coords = $"x1=\"{Units.Css(w / 2 - half * cos)}\" y1=\"{Units.Css(h / 2 - half * sin)}\" x2=\"{Units.Css(w / 2 + half * cos)}\" y2=\"{Units.Css(h / 2 + half * sin)}\"" +
                         (transform.Length > 0 ? $" gradientTransform=\"{transform}\"" : "");
            }
            defs.Append($"<linearGradient id=\"{id}\" gradientUnits=\"userSpaceOnUse\" {coords}>{stops}</linearGradient>");
            return id;
        }

        if (g.Figure is { Kind: "radial" } round)
        {
            var (middle, outer, _) = round.In(w, h);
            defs.Append($"<radialGradient id=\"{id}\" gradientUnits=\"userSpaceOnUse\" cx=\"{Units.Css(offset.X + middle.X)}\" cy=\"{Units.Css(offset.Y + middle.Y)}\" r=\"{Units.Css(outer.X)}\"{Transform("gradientTransform", placed)}>{stops}</radialGradient>");
            return id;
        }
        if (g.Figure is { Kind: "ellipsoid" } oval)
            return OvalGradient(g, oval, id, w, h, defs, offset, placed);

        var (fl, ft, fr, fb) = g.FocusRect;
        var (tl, tt, tr, tb) = g.TileRect;
        if (FocusPoints && g.Path is "rect" or "shape")
        {
            var (px, py) = (Focal(tl, 1 - tr, fl, 1 - fr), Focal(tt, 1 - tb, ft, 1 - fb));
            g = g with { FocusRect = (px, py, 1 - px, 1 - py) };
        }
        if (g.Path == "shape" && !string.IsNullOrEmpty(outline))
            return ShapeGradient(g, id, w, h, outline, defs, offset);
        if (g.Path is "rect" or "shape")
            return RectGradient(g, id, w, h, defs, offset, placed);

        var ((cx, cy), r, (fx, fy)) = Circles(g, w, h);
        var focal = (fx - cx) * (fx - cx) + (fy - cy) * (fy - cy) < 1e-12 ? "" : $" fx=\"{Units.Css(offset.X + fx)}\" fy=\"{Units.Css(offset.Y + fy)}\"";
        defs.Append($"<radialGradient id=\"{id}\" gradientUnits=\"userSpaceOnUse\" cx=\"{Units.Css(offset.X + cx)}\" cy=\"{Units.Css(offset.Y + cy)}\" r=\"{Units.Css(r)}\"{focal}{Transform("gradientTransform", placed)}>{stops}</radialGradient>");
        return id;
    }

    /// <summary>A gradient along ellipses that come in by as much across as down, in bands: no gradient of SVG runs so.</summary>
    string OvalGradient(GradientFill g, GradientFigure oval, string id, double w, double h, StringBuilder defs, (double X, double Y) offset, string placed)
    {
        const int Bands = 128;
        var stops = Mixed(g);
        var (middle, outer, inner) = oval.In(w, h);
        // One lies over the other: what they let through is said for all of them.
        var clear = stops.Average(s => s.Color.A);
        var bands = new StringBuilder($"<rect width=\"{Units.Css(w)}\" height=\"{Units.Css(h)}\"{Color("fill", stops[^1].Color.WithAlpha(1))}/>");
        for (var k = Bands; k > 0; k--)
        {
            var (rx, ry) = (inner.X + (outer.X - inner.X) * k / Bands, inner.Y + (outer.Y - inner.Y) * k / Bands);
            bands.Append($"<ellipse cx=\"{Units.Css(middle.X)}\" cy=\"{Units.Css(middle.Y)}\" rx=\"{Units.Css(rx)}\" ry=\"{Units.Css(ry)}\"{Color("fill", ColorAt(stops, (k - 0.5) / Bands).WithAlpha(1))}{(oval.Turn == 0 ? "" : $" transform=\"rotate({Units.Css4(-oval.Turn)} {Units.Css(middle.X)} {Units.Css(middle.Y)})\"")}/>");
        }
        defs.Append($"<pattern id=\"{id}\" patternUnits=\"userSpaceOnUse\"{PatternOrigin(offset)} width=\"{Units.Css(w)}\" height=\"{Units.Css(h)}\"{Transform("patternTransform", placed)}>" +
                    (clear < 0.999 ? $"<g opacity=\"{Units.Css4(clear)}\">{bands}</g>" : bands.ToString()) + "</pattern>");
        return id;
    }

    /// <summary>
    /// The circles of a circle gradient in a box of w × h: the last one's middle and radius, and the point they shrink to.
    /// </summary>
    /// <remarks>
    /// The circle through the tile rectangle's corners (offset 1), round in any box, shrunk towards one point
    /// (offset 0), the point about which the tile rectangle shrinks to the focus rectangle; the focus rectangle's own
    /// size plays no part (measured: poi/ae.ac.uaeu.faculty_nafaachbili_GeomLec1, a background whose focus
    /// l=65 % b=98 % shades from the slide's top right corner along circles about the slide's middle shrunk towards
    /// that corner; LibreOffice's tdf94238, a focus point below its shape; tdf154858, no fillToRect; local/
    /// circgrad-probe in PowerPoint: backgrounds focused at 20/30/50/10, 60/10/10/60, 65/0/0/98 and the top right
    /// corner, shapes of 1:1, 4:1 and 2:1, one turned 30° with its gradient, an ellipse and tile rectangles reaching
    /// 50 and 100 % past the shape, each within 0.1 % of the gradient's length of the rule).
    /// </remarks>
    ((double X, double Y) Middle, double Radius, (double X, double Y) Focus) Circles(GradientFill g, double w, double h)
    {
        var (fl, ft, fr, fb) = g.FocusRect;
        var (tl, tt, tr, tb) = g.TileRect;
        var tile = (L: w * tl, T: h * tt, R: w * (1 - tr), B: h * (1 - tb));
        var (cx, cy) = ((tile.L + tile.R) / 2, (tile.T + tile.B) / 2);
        var r = Math.Max(1, Math.Sqrt((tile.R - tile.L) * (tile.R - tile.L) + (tile.B - tile.T) * (tile.B - tile.T)) / 2);
        var (fx, fy) = CenteredCircles ? (cx, cy) : (Focal(tile.L, tile.R, w * fl, w * (1 - fr)), Focal(tile.T, tile.B, h * ft, h * (1 - fb)));
        // A focus on the circle (a corner of the tile) a little inside it: Chrome fills the whole gradient with its last
        // color once the focus lies outside (by 0.6 px of 250). One outside the circle PowerPoint shrinks it towards too
        // (circgrad-probe: Office 2007's background focused at 50/−80/50/180), which the browser cannot draw: moved
        // inside, the error is half that of circles about the focus.
        var away = Math.Sqrt((fx - cx) * (fx - cx) + (fy - cy) * (fy - cy));
        var inside = away < 1e-6 ? 1 : Math.Min(1, (r - Math.Max(0.001 * r, 0.02)) / away);
        return ((cx, cy), r, (cx + (fx - cx) * inside, cy + (fy - cy) * inside));
    }

    /// <summary>
    /// Along one axis, the point about which the tile's span [t0, t1] shrinks or grows to the focus span [f0, f1] (a
    /// focus point is its own); the middle of the focus where both are as long (a shift without a fixed point), the
    /// tile's middle where the focus span is turned round (measured: local/circgrad-probe, a focus of 50/50/100/100
    /// shades about the middle of the slide).
    /// </summary>
    static double Focal(double t0, double t1, double f0, double f1)
    {
        if (f1 < f0 - 1e-9)
            return (t0 + t1) / 2;
        var scale = Math.Abs(t1 - t0) < 1e-9 ? 1 : (f1 - f0) / (t1 - t0);
        return Math.Abs(1 - scale) < 1e-9 ? (f0 + f1) / 2 : (f0 - scale * t0) / (1 - scale);
    }

    /// <summary>
    /// A rectangular path gradient (path="rect"; "shape" uses the same construction): concentric rectangles from
    /// the focus rectangle (offset 0) to the tile rectangle (offset 1), drawn exactly as four trapezoids with linear
    /// gradients perpendicular to their side, inside a pattern the size of the shape.
    /// </summary>
    string RectGradient(GradientFill g, string id, double w, double h, StringBuilder defs, (double X, double Y) offset = default, string placed = "")
    {
        var (fl, ft, fr, fb) = g.FocusRect;
        var (tl, tt, tr, tb) = g.TileRect;
        var focus = (L: w * fl, T: h * ft, R: w * (1 - fr), B: h * (1 - fb));
        var tile = (L: w * tl, T: h * tt, R: w * (1 - tr), B: h * (1 - tb));
        // Where the file says the figure itself, that, and all of it turned.
        var (turned, about) = ("", Matrix.Identity);
        if (g.Figure is { } figure)
        {
            var (middle, outside, inside) = figure.In(w, h);
            focus = (middle.X - inside.X, middle.Y - inside.Y, middle.X + inside.X, middle.Y + inside.Y);
            tile = (middle.X - outside.X, middle.Y - outside.Y, middle.X + outside.X, middle.Y + outside.Y);
            if (Math.Abs(figure.Turn) > 1e-6)
            {
                turned = $" transform=\"rotate({Units.Css4(-figure.Turn)} {Units.Css(middle.X)} {Units.Css(middle.Y)})\"";
                about = Matrix.Translate(middle.X, middle.Y).Then(Matrix.Rotate(-figure.Turn)).Then(Matrix.Translate(-middle.X, -middle.Y));
            }
        }
        var stops = Mixed(g);
        var markup = StopMarkup(stops);
        var outer = stops[^1].Color;
        var inner = stops[0].Color;
        var sb = new StringBuilder();
        // Beyond the tile rectangle the last color; with translucent stops not under the sides, where it would show
        // through (LibreOffice's oox/tdf139618_ImportWordArtGradient: accent1 from transparent to opaque came out opaque).
        var opaque = stops.All(s => s.Color.A >= 0.999);
        if (opaque)
            sb.Append($"<rect x=\"-1\" y=\"-1\" width=\"{Units.Css(w + 2)}\" height=\"{Units.Css(h + 2)}\"{Color("fill", outer)}/>");
        else if (turned.Length > 0 || tile.L > -1 || tile.T > -1 || tile.R < w + 1 || tile.B < h + 1)
        {
            var corners = new[] { (tile.L, tile.T), (tile.R, tile.T), (tile.R, tile.B), (tile.L, tile.B) }.Select(about.Map);
            sb.Append($"<path d=\"M-1 -1H{Units.Css(w + 1)}V{Units.Css(h + 1)}H-1ZM{string.Join('L', corners.Select(p => $"{Units.Css(p.X)} {Units.Css(p.Y)}"))}Z\" fill-rule=\"evenodd\"{Color("fill", outer)}/>");
        }
        void Side(string sideId, (double X1, double Y1, double X2, double Y2) vector, params (double X, double Y)[] points)
        {
            if (Math.Abs(vector.X2 - vector.X1) + Math.Abs(vector.Y2 - vector.Y1) < 1e-6)
                return;
            defs.Append($"<linearGradient id=\"{sideId}\" gradientUnits=\"userSpaceOnUse\" x1=\"{Units.Css(vector.X1)}\" y1=\"{Units.Css(vector.Y1)}\" x2=\"{Units.Css(vector.X2)}\" y2=\"{Units.Css(vector.Y2)}\">{markup}</linearGradient>");
            sb.Append($"<path d=\"M{string.Join("L", points.Select(p => $"{Units.Css(p.X)} {Units.Css(p.Y)}"))}Z\" fill=\"url(#{sideId})\"/>");
        }
        if (turned.Length > 0)
            sb.Append($"<g{turned}>");
        // Opaque sides reach a pixel under those drawn after them, and under the focus: where they only met, fine lines would show what lies behind.
        var (more, shown) = (opaque ? 1 : 0, focus.R - focus.L > 1e-6 && focus.B - focus.T > 1e-6);
        Side(NewId("g"), (0, focus.T, 0, tile.T), (tile.L - more, tile.T), (tile.R + more, tile.T), (tile.R + more, tile.T + more), (focus.R + more, focus.T + more), (focus.L - more, focus.T + more), (tile.L - more, tile.T + more));
        Side(NewId("g"), (0, focus.B, 0, tile.B), (tile.R + more, tile.B), (tile.L - more, tile.B), (tile.L - more, tile.B - more), (focus.L - more, focus.B - more), (focus.R + more, focus.B - more), (tile.R + more, tile.B - more));
        Side(NewId("g"), (focus.R, 0, tile.R, 0), (tile.R, tile.T), (tile.R, tile.B), (focus.R, focus.B), (focus.R - more, focus.B), (focus.R - more, focus.T), (focus.R, focus.T));
        var under = shown ? more : 0;
        Side(NewId("g"), (focus.L, 0, tile.L, 0), (tile.L, tile.B), (tile.L, tile.T), (focus.L, focus.T), (focus.L + under, focus.T), (focus.L + under, focus.B), (focus.L, focus.B));
        if (shown)
            sb.Append($"<rect x=\"{Units.Css(focus.L)}\" y=\"{Units.Css(focus.T)}\" width=\"{Units.Css(focus.R - focus.L)}\" height=\"{Units.Css(focus.B - focus.T)}\"{Color("fill", inner)}/>");
        if (turned.Length > 0)
            sb.Append("</g>");
        defs.Append($"<pattern id=\"{id}\" patternUnits=\"userSpaceOnUse\"{PatternOrigin(offset)} width=\"{Units.Css(w)}\" height=\"{Units.Css(h)}\"{Transform("patternTransform", placed)}>{sb}</pattern>");
        return id;
    }

    /// <summary>The x and y of a pattern tile placed at <paramref name="offset"/> (its content moves along).</summary>
    static string PatternOrigin((double X, double Y) offset) =>
        offset == default ? "" : $" x=\"{Units.Css(offset.X)}\" y=\"{Units.Css(offset.Y)}\"";

    /// <summary>
    /// A path gradient that follows the shape (path="shape", catalog: fill.gradient): the shape's outline repeated in
    /// bands, each the box mapped onto a rectangle between the tile rectangle (offset 1) and the focus rectangle
    /// (offset 0) and filled with the gradient's color there (measured: concentric stars, triangles, hearts and arrows
    /// about the focus, not rectangles).
    /// </summary>
    string ShapeGradient(GradientFill g, string id, double w, double h, string outline, StringBuilder defs, (double X, double Y) offset = default)
    {
        var stops = Mixed(g);
        var (fl, ft, fr, fb) = g.FocusRect;
        var (tl, tt, tr, tb) = g.TileRect;
        var focus = (L: w * fl, T: h * ft, R: w * (1 - fr), B: h * (1 - fb));
        var tile = (L: w * tl, T: h * tt, R: w * (1 - tr), B: h * (1 - tb));
        var pathId = NewId("gp");
        defs.Append($"<path id=\"{pathId}\" d=\"{outline}\"{(offset == default ? "" : $" transform=\"translate({Units.Css(-offset.X)} {Units.Css(-offset.Y)})\"")}/>");
        var sb = new StringBuilder();
        sb.Append($"<rect x=\"-1\" y=\"-1\" width=\"{Units.Css(w + 2)}\" height=\"{Units.Css(h + 2)}\"{Color("fill", stops[^1].Color)}/>");
        const int Bands = 64;
        void Band(double t, RgbColor color)
        {
            var (l, top) = (focus.L + (tile.L - focus.L) * t, focus.T + (tile.T - focus.T) * t);
            var (r, b) = (focus.R + (tile.R - focus.R) * t, focus.B + (tile.B - focus.B) * t);
            var (sx, sy) = ((r - l) / Math.Max(w, 1e-9), (b - top) / Math.Max(h, 1e-9));
            if (sx > 1e-6 && sy > 1e-6)
                sb.Append($"<use href=\"#{pathId}\" transform=\"matrix({Units.Css4(sx)} 0 0 {Units.Css4(sy)} {Units.Css(l)} {Units.Css(top)})\"{Color("fill", color)}/>");
        }
        for (var k = Bands; k >= 1; k--)
            Band((double)k / Bands, ColorAt(stops, (k - 0.5) / Bands));
        Band(0, stops[0].Color);
        defs.Append($"<pattern id=\"{id}\" patternUnits=\"userSpaceOnUse\"{PatternOrigin(offset)} width=\"{Units.Css(w)}\" height=\"{Units.Css(h)}\">{sb}</pattern>");
        return id;
    }

    /// <summary>The color of sorted stops at a position, interpolated in sRGB between its neighbors.</summary>
    internal static RgbColor ColorAt(List<GradientStop> stops, double position)
    {
        if (position <= stops[0].Position)
            return stops[0].Color;
        for (var i = 1; i < stops.Count; i++)
        {
            if (position <= stops[i].Position)
            {
                var span = stops[i].Position - stops[i - 1].Position;
                if (span <= 1e-9)
                    return stops[i].Color;
                var (a, b, t) = (stops[i - 1].Color, stops[i].Color, (position - stops[i - 1].Position) / span);
                // Like the browser between gradient stops (measured: PowerPoint's path gradients mix in sRGB too).
                return new RgbColor(a.R + (b.R - a.R) * t, a.G + (b.G - a.G) * t, a.B + (b.B - a.B) * t, a.A + (b.A - a.A) * t);
            }
        }
        return stops[^1].Color;
    }

    static string StopMarkup(IEnumerable<GradientStop> stops)
    {
        var sb = new StringBuilder();
        foreach (var s in stops)
        {
            sb.Append($"<stop offset=\"{Units.Css4(s.Position)}\" stop-color=\"{s.Color.ToHex()}\"");
            if (s.Color.A < 0.999)
                sb.Append($" stop-opacity=\"{Units.Css4(s.Color.A)}\"");
            sb.Append("/>");
        }
        return sb.ToString();
    }

    /// <summary>
    /// The stops as the browser should interpolate them to look like PowerPoint (measured with gradient strips and
    /// PowerPoint's own EMF export, catalog: fill.gradient). A two-color gradient (stops at 0 and 1) and a symmetric
    /// three-color one (A, B, A) are drawn like a GDI+ gradient with a sigma bell blend (normal distribution,
    /// σ = 0.25, normalized to 0…1) mixed in linear light, on shapes in a 3D scene every channel by itself from its lower
    /// to its higher value. With translucent stops the alpha runs evenly and the colors as <see cref="Translucent"/> says.
    /// Every other gradient is interpolated linearly in sRGB, which is what browsers do anyway.
    /// </summary>
    public static List<GradientStop> PowerPointStops(GradientFill gradient)
    {
        var stops = gradient.Stops;
        if (!gradient.Lit && stops.Any(s => s.Color.A < 0.9995))
            return Translucent(stops);
        if (stops.Count == 0 || !gradient.Bell)
            return stops;
        var twoColor = stops.Count == 2;
        var symmetric = stops.Count == 3;
        if (!twoColor && !symmetric)
            return stops;

        // A to B over [start, end] with the bell; the second half of a symmetric gradient runs back from B to A. The steps are
        // short at the ends, where the colors next to a dark one change fastest.
        const int Steps = 32;
        var result = new List<GradientStop>();
        void Segment(RgbColor a, RgbColor b, double start, double end, bool back)
        {
            for (var k = 0; k <= Steps; k++)
            {
                var u = (1 - Math.Cos(Math.PI * k / Steps)) / 2;
                var position = start + (end - start) * u;
                result.Add(new GradientStop(position, gradient.Lit ? MixLit(a, b, back ? 1 - u : u) : Mix(a, b, Bell(back ? 1 - u : u))));
            }
        }
        if (twoColor)
        {
            Segment(stops[0].Color, stops[1].Color, 0, 1, back: false);
        }
        else
        {
            var focus = stops[1].Position;
            Segment(stops[0].Color, stops[1].Color, 0, focus, back: false);
            Segment(stops[2].Color, stops[1].Color, focus, 1, back: true);
        }
        return result;
    }

    /// <summary>
    /// The stops of a gradient with translucent ones: PowerPoint puts two more between each pair, a third and two thirds of
    /// the way, and mixes the colors between neighbors by their alphas, so that a color fades with its alpha (measured over
    /// white and black with alphas from 0 to 100 %, two to four stops, along a line and a circle).
    /// </summary>
    static List<GradientStop> Translucent(List<GradientStop> stops)
    {
        const int Steps = 4;
        var result = new List<GradientStop> { stops[0] };
        void Add(GradientStop stop)
        {
            if (result[^1] != stop)
                result.Add(stop);
        }
        for (var i = 0; i + 1 < stops.Count; i++)
        {
            var (from, to) = (stops[i], stops[i + 1]);
            static RgbColor Mixed(RgbColor x, RgbColor y, double t) =>
                new(x.R + (y.R - x.R) * t, x.G + (y.G - x.G) * t, x.B + (y.B - x.B) * t, x.A + (y.A - x.A) * t);
            if (Math.Abs(from.Color.A - to.Color.A) < 1e-6 || from.Color with { A = 1 } == to.Color with { A = 1 })
            {
                Add(to);
                continue;
            }
            for (var third = 0; third < 3; third++)
            {
                var (a, b) = (Mixed(from.Color, to.Color, third / 3.0), Mixed(from.Color, to.Color, (third + 1) / 3.0));
                for (var k = 0; k <= Steps; k++)
                {
                    var u = (double)k / Steps;
                    var alpha = a.A + (b.A - a.A) * u;
                    // How much of the second color shows; a color without any alpha does not.
                    var share = alpha > 1e-9 ? b.A * u / alpha : a.A > 0 ? 0 : 1;
                    Add(new GradientStop(from.Position + (to.Position - from.Position) * (third + u) / 3, Mixed(a, b, share) with { A = alpha }));
                }
            }
            Add(to);
        }
        return result;
    }

    /// <summary>
    /// The colors of a two-color gradient on a shape in a 3D scene: every channel runs from its lower value to its higher one as
    /// from black to its difference, a cosine's way mixed in linear light (measured on bodies, tilted and flat shapes, 16 channels
    /// between any values all within 0.01 of the way), the alpha evenly.
    /// </summary>
    static RgbColor MixLit(RgbColor a, RgbColor b, double t)
    {
        static double Way(double t) => Math.Pow((1 - Math.Cos(Math.PI * t)) / 2, 1 / 2.2);
        double M(double x, double y) => x + (y - x) * (y > x ? Way(t) : 1 - Way(1 - t));
        return new RgbColor(M(a.R, b.R), M(a.G, b.G), M(a.B, b.B), a.A + (b.A - a.A) * t);
    }

    /// <summary>GDI+ sigma bell blend: the normal distribution's CDF with σ = 0.25 around 0.5, scaled to 0…1.</summary>
    static double Bell(double t)
    {
        static double Cdf(double z) => 0.5 * (1 + Erf(z / Math.Sqrt(2)));
        var low = Cdf(-2);
        return Math.Clamp((Cdf((t - 0.5) / 0.25) - low) / (1 - 2 * low), 0, 1);
    }

    /// <summary>The error function (Abramowitz and Stegun 7.1.26, error below 1.5e-7).</summary>
    internal static double Erf(double x)
    {
        var sign = Math.Sign(x);
        x = Math.Abs(x);
        var t = 1 / (1 + 0.3275911 * x);
        var y = 1 - ((((1.061405429 * t - 1.453152027) * t + 1.421413741) * t - 0.284496736) * t + 0.254829592) * t * Math.Exp(-x * x);
        return sign * y;
    }

    /// <summary>
    /// Mixes two colors in linear light, a plain power of 2.2 (measured: eight gradients within 0.35 of 255 on average, where the
    /// curve of sRGB was up to 10 darker next to black).
    /// </summary>
    static RgbColor Mix(RgbColor a, RgbColor b, double t)
    {
        double M(double x, double y) => Math.Pow(Math.Pow(Math.Clamp(x, 0, 1), 2.2) * (1 - t) + Math.Pow(Math.Clamp(y, 0, 1), 2.2) * t, 1 / 2.2);
        return new RgbColor(M(a.R, b.R), M(a.G, b.G), M(a.B, b.B), a.A + (b.A - a.A) * t);
    }

    /// <summary>
    /// A stretched picture fill as an image clipped to the path it fills: the clip's id and the filter's attribute
    /// (their definitions appended to <paramref name="defs"/>), the image and its place and size in the shape; null
    /// for other fills and tiled pictures. Browsers print a pattern of a picture as a bitmap at 72 dpi of the whole
    /// page, an image at its own resolution (measured with tools/Fidelity on docx/external/powertools/WC/
    /// WC067-Textbox-Image and pandoc/image: Word's PDF holds the picture, the browser's a 596 × 843 bitmap of the
    /// page); on screen both look alike.
    /// </summary>
    public (string Clip, string Image, double X, double Y, double Width, double Height, string Filter)? PictureImage(Fill fill, double w, double h, string clipData,
        StringBuilder defs, string crisp = "")
    {
        if (fill is not PictureFill p || !PrintedPictures && !p.Direct || p.Tiling is not null && p.NaturalSize.W > 0 && p.NaturalSize.H > 0)
            return null;
        var filter = "";
        if (p.Filter != null)
        {
            var filterId = NewId("bf");
            defs.Append($"<filter id=\"{filterId}\" x=\"0\" y=\"0\" width=\"1\" height=\"1\" color-interpolation-filters=\"sRGB\">{p.Filter}</filter>");
            filter = $" filter=\"url(#{filterId})\"";
        }
        var (fl, ft, fr, fb) = p.FillRect;
        var (sl, st, sr, sb) = p.SourceRect;
        var innerW = w * (1 - fl - fr);
        var innerH = h * (1 - ft - fb);
        var fullW = innerW / Math.Max(1e-6, 1 - sl - sr);
        var fullH = innerH / Math.Max(1e-6, 1 - st - sb);
        var (x, y) = (w * fl - sl * fullW, h * ft - st * fullH);
        var clip = NewId("pc");
        defs.Append($"<clipPath id=\"{clip}\"><path d=\"{clipData}\"{crisp}/></clipPath>");
        return (clip, p.Image, x, y, fullW, fullH, filter);
    }

    string Picture(PictureFill p, double w, double h, StringBuilder defs, Rendering.FramePlace place = default)
    {
        var id = NewId("p");
        var filter = "";
        if (p.Filter != null)
        {
            var filterId = NewId("bf");
            defs.Append($"<filter id=\"{filterId}\" x=\"0\" y=\"0\" width=\"1\" height=\"1\" color-interpolation-filters=\"sRGB\">{p.Filter}</filter>");
            filter = $" filter=\"url(#{filterId})\"";
        }

        if (p.Tiling is { } tile && p.NaturalSize.W > 0 && p.NaturalSize.H > 0)
            return Tiled(p, tile, id, w, h, filter, defs);

        var (fl, ft, fr, fb) = p.FillRect;
        var (sl, st, sr, sb) = p.SourceRect;
        var box = p.Placed ? (X: 0, Y: 0, W: w, H: h) : place.Box(w, h);
        var innerX = box.X + box.W * fl;
        var innerY = box.Y + box.H * ft;
        var innerW = box.W * (1 - fl - fr);
        var innerH = box.H * (1 - ft - fb);
        var fullW = innerW / Math.Max(1e-6, 1 - sl - sr);
        var fullH = innerH / Math.Max(1e-6, 1 - st - sb);
        var (x, y) = (innerX - sl * fullW, innerY - st * fullH);

        // Pattern tiles repeat: a picture ending at the tile's edge blends with its opposite edge where the browser
        // samples across the seam. The tile reaches a margin beyond the box, and on the sides where the picture meets
        // the box's edge, bands repeat its outermost pixels over the margin (a sliver of the picture stretched), as
        // PowerPoint's picture edges keep their pixels' color. Filters act on the whole tile, not on the stretched
        // slivers.
        const double Margin = 4, Overlap = 0.5, Sliver = 0.01, Touch = 0.01;
        // A browser draws a tile into a bitmap of whole pixels and that into the tile's place: only a tile of whole pixels that begins on one
        // of them shows the picture as it is (one of 162.51 pixels at 101.67 left columns of single pixels a tenth of their contrast).
        static (double From, double Size) Whole(double size, double at)
        {
            var from = Math.Ceiling(Math.Round(at, 2) - Margin) - Math.Round(at, 2);
            return (from, Math.Max(1, Math.Floor(size + Margin - from)));
        }
        var (across, down) = (Whole(w, place.X), Whole(h, place.Y));
        var imageId = NewId("pi");
        defs.Append($"<image id=\"{imageId}\" href=\"{p.Image}\" width=\"{Units.Css(fullW)}\" height=\"{Units.Css(fullH)}\" preserveAspectRatio=\"none\"/>");
        var content = new StringBuilder();
        void Band(double bx, double by, double bw, double bh, double vx, double vy, double vw, double vh) =>
            content.Append($"<svg x=\"{Units.Css(bx - across.From)}\" y=\"{Units.Css(by - down.From)}\" width=\"{Units.Css(bw)}\" height=\"{Units.Css(bh)}\" " +
                        $"viewBox=\"{Units.Css4(vx)} {Units.Css4(vy)} {Units.Css4(vw)} {Units.Css4(vh)}\" preserveAspectRatio=\"none\"><use href=\"#{imageId}\"/></svg>");
        var (l, t) = (x <= box.X + Touch, y <= box.Y + Touch);
        var (r, b) = (x + fullW >= box.X + box.W - Touch, y + fullH >= box.Y + box.H - Touch);
        var (band, far) = (Margin + Overlap, (X: x + fullW - Overlap, Y: y + fullH - Overlap));
        if (t) Band(x, y - Margin, fullW, band, 0, 0, fullW, Sliver);
        if (b) Band(x, far.Y, fullW, band, 0, fullH - Sliver, fullW, Sliver);
        if (l) Band(x - Margin, y, band, fullH, 0, 0, Sliver, fullH);
        if (r) Band(far.X, y, band, fullH, fullW - Sliver, 0, Sliver, fullH);
        if (t && l) Band(x - Margin, y - Margin, band, band, 0, 0, Sliver, Sliver);
        if (t && r) Band(far.X, y - Margin, band, band, fullW - Sliver, 0, Sliver, Sliver);
        if (b && l) Band(x - Margin, far.Y, band, band, 0, fullH - Sliver, Sliver, Sliver);
        if (b && r) Band(far.X, far.Y, band, band, fullW - Sliver, fullH - Sliver, Sliver, Sliver);
        content.Append($"<use href=\"#{imageId}\" transform=\"translate({Units.Css(x - across.From)} {Units.Css(y - down.From)})\"/>");
        defs.Append($"<pattern id=\"{id}\" patternUnits=\"userSpaceOnUse\" x=\"{Units.Css(across.From)}\" y=\"{Units.Css(down.From)}\" " +
                    $"width=\"{Units.Css(across.Size)}\" height=\"{Units.Css(down.Size)}\">" +
                    (filter.Length > 0 ? $"<g{filter}>{content}</g>" : content.ToString()) + "</pattern>");
        return id;
    }

    /// <summary>
    /// A tiled picture (catalog: fill.picture): tiles of the picture's own size times the scale, aligned to a box
    /// corner, edge or center and offset; flips mirror every other tile.
    /// </summary>
    string Tiled(PictureFill p, TileSpec tile, string id, double w, double h, string filter, StringBuilder defs)
    {
        const double PxPerPt = 96.0 / 72;
        var tw = p.NaturalSize.W * tile.Sx;
        var th = p.NaturalSize.H * tile.Sy;
        var flipX = tile.Flip is "x" or "xy";
        var flipY = tile.Flip is "y" or "xy";
        var cellW = flipX ? 2 * tw : tw;
        var cellH = flipY ? 2 * th : th;
        var ax = tile.Align switch { "t" or "ctr" or "b" => (w - tw) / 2, "tr" or "r" or "br" => w - tw, _ => 0 };
        var ay = tile.Align switch { "l" or "ctr" or "r" => (h - th) / 2, "bl" or "b" or "br" => h - th, _ => 0 };
        var ox = ax + tile.Tx * PxPerPt;
        var oy = ay + tile.Ty * PxPerPt;
        var images = new StringBuilder();
        void Add(bool mirrorX, bool mirrorY, double x, double y)
        {
            var transform = mirrorX || mirrorY
                ? $" transform=\"translate({Units.Css(x + (mirrorX ? tw : 0))} {Units.Css(y + (mirrorY ? th : 0))}) scale({(mirrorX ? -1 : 1)} {(mirrorY ? -1 : 1)})\""
                : $" transform=\"translate({Units.Css(x)} {Units.Css(y)})\"";
            images.Append($"<image href=\"{p.Image}\" width=\"{Units.Css(tw)}\" height=\"{Units.Css(th)}\" preserveAspectRatio=\"none\"{transform}{filter}/>");
        }
        Add(false, false, 0, 0);
        if (flipX) Add(true, false, tw, 0);
        if (flipY) Add(false, true, 0, th);
        if (flipX && flipY) Add(true, true, tw, th);
        defs.Append($"<pattern id=\"{id}\" patternUnits=\"userSpaceOnUse\" x=\"{Units.Css(ox)}\" y=\"{Units.Css(oy)}\" width=\"{Units.Css(cellW)}\" height=\"{Units.Css(cellH)}\">{images}</pattern>");
        return id;
    }
}
