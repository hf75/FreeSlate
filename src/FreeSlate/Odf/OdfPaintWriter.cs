using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Odf;

/// <summary>
/// How shapes are painted, from what the engine draws them with to the graphic properties of OpenDocument: the counterpart of
/// <see cref="OdfPaint"/>. What the format has no words for becomes the nearest it has.
/// </summary>
sealed class OdfPaintWriter(OdfOutput output)
{
    static XAttribute Draw(string name, string value) => new(OdfNs.Draw + name, value);

    static XAttribute Svg(string name, string value) => new(OdfNs.Svg + name, value);

    static string Color(RgbColor color) => color.ToHex();

    /// <summary>
    /// An angle as the standard asks for it, said so that PowerPoint comes as near as it can. PowerPoint takes the number before a unit for
    /// tenths of a degree and divides gradians by 0.9 (measured: "30deg" is three degrees there, "400grad" 44.4), refuses files with
    /// radians, and drops the shapes of a slide with an angle it takes for one of −270 degrees or less, or of more than 450. Turned round a
    /// few more times a number still says the same to the standard, and something else to PowerPoint.
    /// </summary>
    public static string Angle(double degrees) => Said(degrees).Text;

    /// <summary>An angle, and how far from it PowerPoint takes it.</summary>
    static (string Text, double Off) Said(double degrees)
    {
        degrees = (degrees % 360 + 360) % 360;
        if (Math.Min(degrees, 360 - degrees) < 1e-6)
            return ("0", 0);
        var best = (Text: OdfUnits.Text(degrees, 4) + "deg", Off: 360.0);
        foreach (var turns in Enumerable.Range(0, 12).Concat(Enumerable.Range(1, 8).Select(t => -t)))
        {
            var whole = degrees + 360 * turns;
            foreach (var (number, read, unit) in (ReadOnlySpan<(double, double, string)>)[(whole, whole / 10, "deg"), (whole / 0.9, whole / 8.1, "grad")])
            {
                var off = Math.Abs((read - degrees) % 360);
                off = Math.Min(off, 360 - off);
                // Readers cut the tenths of a degree off instead of rounding them: the last digit is rounded away from zero.
                if (read is > -269.5 and < 449.5 && off < best.Off - 1)
                    best = (OdfUnits.Text(Math.Sign(number) * Math.Ceiling(Math.Abs(number) * 10000 - 1e-4) / 10000, 4) + unit, off);
            }
        }
        return best;
    }

    /// <summary>What fills a shape.</summary>
    /// <param name="width">The shape's size in points.</param>
    /// <param name="turn">How far the shape is turned, clockwise in degrees, for what does not turn with it.</param>
    /// <param name="mirrored">Whether its outline is written mirrored: its filling is then too.</param>
    public IEnumerable<XAttribute> Fill(Fill fill, double width, double height, double turn = 0, bool mirrored = false)
    {
        switch (fill)
        {
            case SolidFill { Color: var color }:
                return [Draw("fill", "solid"), Draw("fill-color", Color(color)), Draw("opacity", OdfUnits.PercentText(color.A))];
            case GradientFill { Stops.Count: > 1 } gradient:
                return Gradient(gradient, width, height, turn, mirrored);
            case GradientFill { Stops: [var only] }:
                return Fill(new SolidFill(only.Color), width, height);
            case PatternFill pattern:
                if ((pattern.Bits ?? PatternPresets.Tiles.GetValueOrDefault(pattern.Preset)) is not { } bits)
                    return Fill(new SolidFill(pattern.Foreground), width, height);
                var cell = OdfUnits.PointText(8 * 0.75 * pattern.Cell);
                return [.. Picture(OdfPixels.Tile(bits, pattern.Foreground, pattern.Background), "Pattern"), new XAttribute(OdfNs.Style + "repeat", "repeat"), Draw("fill-image-width", cell), Draw("fill-image-height", cell),
                    Draw("fill-image-ref-point", "top-left")];
            case PictureFill picture:
                return Pictured(picture, width, height, mirrored) ?? [Draw("fill", "none")];
            case SlideFill { Fill: var ground }:
                var shown = new XAttribute(OdfNs.Loext + "fill-use-slide-background", "true");
                return ground is SolidFill ? [.. Fill(ground, width, height), shown] : [Draw("fill", "none"), shown];
            default:
                return [Draw("fill", "none")];
        }
    }

    IEnumerable<XAttribute> Picture(byte[] bytes, string label) =>
        [Draw("fill", "bitmap"), Draw("fill-image-name", output.Define("fill-image", label, whole: false, OdfOutput.Link(output.Picture(bytes))))];

    /// <summary>A gradient: along a line, or around a point, which OpenDocument counts from the edge inwards.</summary>
    IEnumerable<XAttribute> Gradient(GradientFill gradient, double width, double height, double turn, bool mirrored)
    {
        var stops = gradient.Stops.Select(s => (Offset: Math.Clamp(s.Position, 0, 1), s.Color)).OrderBy(s => s.Offset).ToList();
        if (stops[0].Offset > 1e-6)
            stops.Insert(0, (0, stops[0].Color));
        if (stops[^1].Offset < 1 - 1e-6)
            stops.Add((1, stops[^1].Color));
        List<XAttribute> kind;
        var (style, border) = ("linear", 0.0);
        if (gradient.Angle is { } along)
        {
            if (gradient.Scaled && width > 0 && height > 0)
            {
                // The direction counts in a square that is stretched to the shape.
                var (sin, cos) = Math.SinCos(along * Math.PI / 180);
                along = Math.Atan2(width * sin, height * cos) * 180 / Math.PI;
            }
            along = !gradient.RotateWithShape ? along - turn : mirrored ? 180 - along : along;
            var angle = 90 - along;
            // A gradient that mirrors itself runs from the middle to both edges.
            if (stops.Count > 2 && Enumerable.Range(0, stops.Count).All(i => stops[i].Color == stops[^(i + 1)].Color && Math.Abs(stops[i].Offset + stops[^(i + 1)].Offset - 1) < 0.002))
            {
                style = "axial";
                var half = stops.Where(s => s.Offset > 0.5 - 1e-6).Select(s => (Offset: Math.Max(0, 2 * s.Offset - 1), s.Color)).ToList();
                if (half[0].Offset > 1e-6)
                    half.Insert(0, (0, half[0].Color));
                stops = half;
                // The color at the edges keeps so much of the way for itself.
                if (stops.Count > 2 && stops[^1].Color == stops[^2].Color)
                {
                    border = 1 - stops[^2].Offset;
                    stops.RemoveAt(stops.Count - 1);
                }
            }
            else if (stops.Count > 2 && stops[^1].Color == stops[^2].Color && stops[0].Color != stops[1].Color)
            {
                // The border lies before the start: a gradient that ends early is one that starts late, the other way round.
                stops = [.. stops.AsEnumerable().Reverse().Select(s => (1 - s.Offset, s.Color))];
                angle += 180;
            }
            if (style == "linear" && stops.Count > 2 && stops[0].Color == stops[1].Color)
            {
                border = stops[1].Offset;
                stops.RemoveAt(0);
            }
            // The other way round, with the colors in the other order, a gradient is the same: that PowerPoint may understand better.
            var (way, other) = (Said(angle), Said(angle + 180));
            if (other.Off < way.Off - 2 && (style == "axial" || border == 0))
            {
                way = other;
                if (style != "axial")
                    stops = [.. stops.AsEnumerable().Reverse().Select(s => (1 - s.Offset, s.Color))];
            }
            kind = [Draw("style", style), Draw("angle", way.Text)];
        }
        else
        {
            var (l, t, r, b) = gradient.FocusRect;
            // Within the inner box the first color stands alone.
            var inner = Math.Clamp((Math.Max(0, 1 - l - r) + Math.Max(0, 1 - t - b)) / 2, 0, 0.99);
            stops = [.. stops.AsEnumerable().Reverse().Select(s => (Offset: 1 - (inner + (1 - inner) * s.Offset), s.Color))];
            if (inner > 0.001)
                stops.Add((1, stops[^1].Color));
            var (cx, cy) = (Math.Clamp((l + 1 - r) / 2, 0, 1), Math.Clamp((t + 1 - b) / 2, 0, 1));
            if (mirrored)
                cx = 1 - cx;
            style = gradient.Path is "circle" ? "radial" : "rectangular";
            if (stops.Count > 2 && stops[0].Color == stops[1].Color)
            {
                border = stops[1].Offset;
                stops.RemoveAt(0);
            }
            kind = [Draw("style", style), Draw("cx", OdfUnits.PercentText(cx)), Draw("cy", OdfUnits.PercentText(cy))];
            if (style == "rectangular")
                kind.Add(Draw("angle", Angle(0)));
        }
        if (border > 0 && border < 1)
            stops = [.. stops.Select(s => (Math.Clamp((s.Offset - border) / (1 - border), 0, 1), s.Color))];
        kind.Add(Draw("border", OdfUnits.PercentText(border)));

        XElement? Stop((double Offset, RgbColor Color) stop, bool veil) => stops.Count == 2 ? null
            : new XElement(OdfNs.Loext + (veil ? "opacity-stop" : "gradient-stop"), Svg("offset", OdfUnits.Text(stop.Offset)),
                veil ? Svg("stop-opacity", OdfUnits.Text(stop.Color.A, 3)) : (object)new[] { new XAttribute(OdfNs.Loext + "color-type", "rgb"), new XAttribute(OdfNs.Loext + "color-value", Color(stop.Color)) });
        var name = output.Define("gradient", "Gradient", whole: false, [.. kind, Draw("start-color", Color(stops[0].Color)), Draw("end-color", Color(stops[^1].Color)), Draw("start-intensity", "100%"), Draw("end-intensity", "100%"),
            .. stops.Select(s => Stop(s, veil: false))]);
        var said = new List<XAttribute> { Draw("fill", "gradient"), Draw("fill-color", Color(stops[0].Color)), Draw("fill-gradient-name", name), Draw("gradient-step-count", "0") };
        if (stops.All(s => Math.Abs(s.Color.A - stops[0].Color.A) < 0.002))
            said.Add(Draw("opacity", OdfUnits.PercentText(stops[0].Color.A)));
        else
            said.Add(Draw("opacity-name", output.Define("opacity", "Transparency", whole: false, [.. kind, Draw("start", OdfUnits.PercentText(stops[0].Color.A)), Draw("end", OdfUnits.PercentText(stops[^1].Color.A)),
                .. stops.Select(s => Stop(s, veil: true))])));
        return said;
    }

    /// <summary>A picture that fills a shape, stretched to it or side by side; null for one whose bytes are gone.</summary>
    IEnumerable<XAttribute>? Pictured(PictureFill fill, double width, double height, bool mirrored)
    {
        if (Rendering.Pictures.Get(fill.Image) is not var (_, bytes))
            return null;
        var opacity = Draw("opacity", OdfUnits.PercentText(fill.Opacity));
        // The opacity is said for itself.
        var effects = fill.Filter;
        if (fill.Tiling is { } tile)
        {
            if (fill.SourceRect != default || effects != null)
                bytes = OdfPixels.Baked(bytes, fill.SourceRect, false, effects) ?? bytes;
            var (w, h) = (fill.NaturalSize.W * 0.75 * tile.Sx, fill.NaturalSize.H * 0.75 * tile.Sy);
            if (tile.Flip is "x" or "y" or "xy" && OdfPixels.Flipped(bytes, tile.Flip != "y", tile.Flip != "x") is { } doubled)
            {
                bytes = doubled;
                (w, h) = (tile.Flip != "y" ? 2 * w : w, tile.Flip != "x" ? 2 * h : h);
            }
            if (w <= 0 || h <= 0)
                return null;
            static double Rest(double offset, double size) => ((offset / size) % 1 + 1) % 1;
            var point = tile.Align switch { "t" => "top", "tr" => "top-right", "l" => "left", "ctr" => "center", "r" => "right", "bl" => "bottom-left", "b" => "bottom", "br" => "bottom-right", _ => "top-left" };
            return [.. Picture(bytes, "Picture"), new XAttribute(OdfNs.Style + "repeat", "repeat"), Draw("fill-image-width", OdfUnits.PointText(w)), Draw("fill-image-height", OdfUnits.PointText(h)),
                Draw("fill-image-ref-point", point), Draw("fill-image-ref-point-x", OdfUnits.PercentText(Rest(tile.Tx, w))), Draw("fill-image-ref-point-y", OdfUnits.PercentText(Rest(tile.Ty, h))), opacity];
        }
        // Where the picture reaches out of the shape or leaves room in it, what is seen is cut out or put into its room.
        var cut = fill.SourceRect;
        if (fill.FillRect is var (l, t, r, b) && fill.FillRect != default && 1 - l - r is > 0.001 and var across && 1 - t - b is > 0.001 and var down)
        {
            var (shownX, shownY) = (1 - cut.L - cut.R, 1 - cut.T - cut.B);
            cut = (cut.L - l / across * shownX, cut.T - t / down * shownY, cut.R - r / across * shownX, cut.B - b / down * shownY);
        }
        if (Math.Abs(cut.L) + Math.Abs(cut.T) + Math.Abs(cut.R) + Math.Abs(cut.B) < 0.0005)
            cut = default;
        if (cut != default || effects != null || mirrored)
            bytes = OdfPixels.Baked(bytes, cut, mirrored, effects) ?? bytes;
        return [.. Picture(bytes, "Picture"), new XAttribute(OdfNs.Style + "repeat", "stretch"), opacity];
    }

    /// <summary>What a line is drawn with; one that is not to be seen is said to be none.</summary>
    /// <param name="ends">Whether it has ends that could carry an arrow.</param>
    public IEnumerable<XAttribute> Line(Outline? outline, bool ends)
    {
        if (outline is not { Visible: true } || Drawing.Fill.MainColor(outline.Fill) is not { } color)
            return [Draw("stroke", "none")];
        var dashes = Dashes(outline);
        var said = new List<XAttribute>
        {
            Draw("stroke", dashes != null ? "dash" : "solid"), Svg("stroke-width", OdfUnits.PointText(outline.WidthEmu / OdfUnits.EmuPerPoint)), Svg("stroke-color", Color(color)),
            Svg("stroke-opacity", OdfUnits.PercentText(color.A)), Draw("stroke-linejoin", outline.Join switch { "miter" => "miter", "bevel" => "bevel", _ => "round" }),
            Svg("stroke-linecap", outline.Cap switch { "rnd" => "round", "sq" => "square", _ => "butt" }),
        };
        if (dashes != null)
            said.Insert(1, Draw("stroke-dash", output.Define("stroke-dash", "Dash", whole: false, dashes)));
        if (ends)
            said.AddRange([.. End(outline.Head, outline, "start"), .. End(outline.Tail, outline, "end")]);
        return said;
    }

    /// <summary>A line's dashes in shares of its width: two kinds of them, all as far apart; null for a line without any.</summary>
    static object[]? Dashes(Outline outline)
    {
        // How many of the first kind and how long they are, the same of the second, and the distance between them.
        (int, double, int, double, double)? pattern = outline.Dash switch
        {
            "sysDot" => (1, 1, 0, 0, 1), "sysDash" => (1, 3, 0, 0, 1), "dash" => (1, 4, 0, 0, 3), "lgDash" => (1, 8, 0, 0, 3), "dot" => (1, 1, 0, 0, 3), "sysDashDot" => (1, 3, 1, 1, 1), "sysDashDotDot" => (1, 3, 2, 1, 1),
            "dashDot" => (1, 4, 1, 1, 3), "lgDashDot" => (1, 8, 1, 1, 3), "lgDashDotDot" => (1, 8, 2, 1, 3), "custom" => Own(outline.CustomDash), _ => null,
        };
        if (pattern is not var (count, length, others, small, apart))
            return null;
        return
        [
            Draw("style", outline.Cap == "rnd" ? "round" : "rect"), Draw("dots1", count.ToString(CultureInfo.InvariantCulture)), Draw("dots1-length", OdfUnits.PercentText(length)),
            .. others > 0 ? new[] { Draw("dots2", others.ToString(CultureInfo.InvariantCulture)), Draw("dots2-length", OdfUnits.PercentText(small)) } : [], Draw("distance", OdfUnits.PercentText(apart)),
        ];

        static (int, double, int, double, double)? Own(IReadOnlyList<double>? custom)
        {
            if (custom is not { Count: >= 2 })
                return null;
            var lengths = custom.Where((_, i) => i % 2 == 0).ToList();
            var gaps = custom.Where((_, i) => i % 2 == 1).ToList();
            var first = lengths.TakeWhile(l => Math.Abs(l - lengths[0]) < 0.01).Count();
            return (first, lengths[0], lengths.Count - first, first < lengths.Count ? lengths[first] : 0, gaps.Average());
        }
    }

    static readonly string[] Grades = ["sm", "med", "lg"];

    /// <summary>
    /// A line's end: a marker of the shape and size the engine draws, two, three or five widths of a line at least two points wide,
    /// under the names LibreOffice gives those of Office's lines.
    /// </summary>
    IEnumerable<XAttribute> End(LineEnd? end, Outline outline, string which)
    {
        if (end is not { Type: "triangle" or "stealth" or "diamond" or "oval" or "arrow" })
            return [];
        var (across, along) = (Math.Max(0, Array.IndexOf(Grades, end.Width)), Math.Max(0, Array.IndexOf(Grades, end.Length)));
        double[] sizes = [2, 3, 5], openAcross = [2.5, 3.5, 5], openAlong = [2, 3, 4.5];
        var open = end.Type == "arrow";
        // The open one is the outline of its two strokes, which are as wide as the line.
        var (w, h) = open ? (openAcross[across] + 1, openAlong[along] + 1) : (sizes[across], sizes[along]);
        static string N(double value) => OdfUnits.Text(value * 100, 0);
        string path;
        switch (end.Type)
        {
            case "triangle":
                path = $"M{N(w / 2)} 0L{N(w)} {N(h)}L0 {N(h)}Z";
                break;
            case "stealth":
                path = $"M{N(w / 2)} 0L{N(w)} {N(h)}L{N(w / 2)} {N(h / 2)}L0 {N(h)}Z";
                break;
            case "diamond":
                path = $"M{N(w / 2)} 0L{N(w)} {N(h / 2)}L{N(w / 2)} {N(h)}L0 {N(h / 2)}Z";
                break;
            case "oval":
                const double k = 0.5522848;
                var (rx, ry) = (w / 2, h / 2);
                path = $"M{N(rx)} 0C{N(rx + k * rx)} 0 {N(w)} {N(ry - k * ry)} {N(w)} {N(ry)}C{N(w)} {N(ry + k * ry)} {N(rx + k * rx)} {N(h)} {N(rx)} {N(h)}C{N(rx - k * rx)} {N(h)} 0 {N(ry + k * ry)} 0 {N(ry)}C0 {N(ry - k * ry)} {N(rx - k * rx)} 0 {N(rx)} 0Z";
                break;
            default:
                // Half a stroke to each side of its middle line.
                var (sideX, sideY) = (openAcross[across] / 2, openAlong[along]);
                var length = Math.Sqrt(sideX * sideX + sideY * sideY);
                var (nx, ny) = (sideY / length, sideX / length);
                path = $"M{N(w / 2)} 0L{N(w)} {N(h - 1 + ny / 2)}L{N(w - nx)} {N(h)}L{N(w / 2)} {N(length / sideX)}L{N(nx)} {N(h)}L0 {N(h - 1 + ny / 2)}Z";
                break;
        }
        var label = end.Type switch { "stealth" => "msArrowStealthEnd ", "diamond" => "msArrowDiamondEnd ", "oval" => "msArrowOvalEnd ", "arrow" => "msArrowOpenEnd ", _ => "msArrowEnd " }
            + (3 * across + along + 1).ToString(CultureInfo.InvariantCulture);
        var name = output.Define("marker", label, whole: true, Svg("viewBox", $"0 0 {N(w)} {N(h)}"), Svg("d", path));
        return [Draw("marker-" + which, name), Draw($"marker-{which}-width", OdfUnits.PointText(w * Math.Max(outline.WidthEmu / OdfUnits.EmuPerPoint, 2))),
            Draw($"marker-{which}-center", end.Type is "diamond" or "oval" ? "true" : "false")];
    }

    /// <summary>The color a filling has on the whole: of a gradient the mean along it, of a pattern that of its dots.</summary>
    public static RgbColor? Mean(Fill fill)
    {
        static RgbColor Mix(RgbColor a, RgbColor b, double share) => new(a.R + (b.R - a.R) * share, a.G + (b.G - a.G) * share, a.B + (b.B - a.B) * share, a.A + (b.A - a.A) * share);
        switch (fill)
        {
            case GradientFill { Stops.Count: > 0 } gradient:
                var stops = gradient.Stops.OrderBy(s => s.Position).ToList();
                RgbColor? sum = null;
                for (var i = 0; i < 16; i++)
                {
                    var at = (i + 0.5) / 16;
                    var after = stops.FindIndex(s => s.Position >= at);
                    var color = after < 0 ? stops[^1].Color : after == 0 ? stops[0].Color : Mix(stops[after - 1].Color, stops[after].Color, (at - stops[after - 1].Position) / Math.Max(1e-9, stops[after].Position - stops[after - 1].Position));
                    sum = sum is { } before ? Mix(before, color, 1.0 / (i + 1)) : color;
                }
                return sum;
            case PatternFill pattern when PatternPresets.Tiles.TryGetValue(pattern.Preset, out var bits):
                return Mix(pattern.Background, pattern.Foreground, bits.Sum(b => System.Numerics.BitOperations.PopCount(b)) / 64.0);
            default:
                return Drawing.Fill.MainColor(fill);
        }
    }

    /// <summary>What a shape casts: its shadow, a glow round it, edges that fade.</summary>
    /// <param name="turn">How far the shape is turned: its shadow turns with it where it says so, the format's does not.</param>
    public static IEnumerable<XAttribute> Effects(XElement? effects, ColorContext colors, double turn, bool mirrored)
    {
        if ((effects?.Element(Ns.A + "outerShdw") ?? effects?.Element(Ns.A + "prstShdw")) is { } shadow && colors.ResolveChild(shadow) is { } dark)
        {
            var (distance, direction) = ((shadow.Long("dist") ?? 0) / OdfUnits.EmuPerPoint, (shadow.Long("dir") ?? 0) / 60000.0);
            if (shadow.Bool("rotWithShape") ?? true)
                direction = (mirrored ? 180 - direction : direction) + turn;
            var (sin, cos) = Math.SinCos(direction * Math.PI / 180);
            yield return Draw("shadow", "visible");
            yield return Draw("shadow-offset-x", OdfUnits.PointText(distance * cos));
            yield return Draw("shadow-offset-y", OdfUnits.PointText(distance * sin));
            yield return Draw("shadow-color", Color(dark));
            yield return Draw("shadow-opacity", OdfUnits.PercentText(dark.A));
            yield return new XAttribute(OdfNs.Loext + "shadow-blur", OdfUnits.PointText((shadow.Long("blurRad") ?? 0) / OdfUnits.EmuPerPoint));
        }
        else
            yield return Draw("shadow", "hidden");
        if (effects?.Element(Ns.A + "glow") is { } glow && glow.Long("rad") is > 0 and var reach && colors.ResolveChild(glow) is { } light)
        {
            yield return new XAttribute(OdfNs.Loext + "glow-radius", OdfUnits.PointText(reach / OdfUnits.EmuPerPoint));
            yield return new XAttribute(OdfNs.Loext + "glow-color", Color(light));
            yield return new XAttribute(OdfNs.Loext + "glow-transparency", OdfUnits.PercentText(1 - light.A));
        }
        if (effects?.Element(Ns.A + "softEdge").Long("rad") is > 0 and var soft)
            yield return new XAttribute(OdfNs.Loext + "softedge-radius", OdfUnits.PointText(soft / OdfUnits.EmuPerPoint));
    }
}
