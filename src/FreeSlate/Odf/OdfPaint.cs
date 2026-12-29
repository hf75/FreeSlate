using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>
/// How shapes are painted, from the graphic properties of OpenDocument to DrawingML: fillings (colors, gradients, hatches, pictures,
/// each with its transparency), lines with their dashes and ends, shadows, glow and soft edges, and what a picture is changed by.
/// </summary>
sealed class OdfPaint(OdfDocument document, Func<byte[], string?> picture)
{
    static readonly XNamespace A = Ns.A, R = Ns.R;

    /// <summary>The color of lines that name none.</summary>
    public string Ink { get; init; } = document.Usual.Line;

    /// <summary>The color of fillings that name none.</summary>
    readonly string paper = document.Usual.Fill;

    /// <summary>A color of DrawingML with its opacity, a share of one.</summary>
    public static XElement Color(string rgb, double opacity = 1) =>
        new(A + "srgbClr", new XAttribute("val", rgb), opacity < 0.9995 ? new XElement(A + "alpha", new XAttribute("val", Thousandths(Math.Clamp(opacity, 0, 1)))) : null);

    static long Thousandths(double share) => (long)Math.Round(share * 100000);

    /// <summary>A share written as a percentage or as a plain number.</summary>
    static double Share(string? text, double otherwise) => OdfUnits.Percent(text) ?? OdfUnits.Number(text) ?? otherwise;

    static XName Draw(string name) => OdfNs.Draw + name;

    /// <summary>The filling a look says; null where it says nothing of one.</summary>
    /// <param name="width">The shape's size in points, for pictures that are laid out in it.</param>
    /// <param name="otherwise">What fills a shape whose look names no kind of filling.</param>
    public XElement? Fill(OdfLook look, double width, double height, string otherwise = "none")
    {
        var kind = look[Draw("fill")] ?? otherwise;
        var opacity = Share(look[Draw("opacity")], 1);
        var veil = look[Draw("opacity-name")] is { Length: > 0 } name ? document.Styles.Paint("opacity", name) : null;
        switch (kind)
        {
            case "solid":
                var color = OdfUnits.Color(look[Draw("fill-color")]) ?? paper;
                return veil != null ? Gradient(veil, _ => (color, 1), veil: true) : new XElement(A + "solidFill", Color(color, opacity));
            case "gradient":
                var gradient = document.Styles.Paint("gradient", look[Draw("fill-gradient-name")]);
                if (gradient == null)
                    return look[Draw("fill-color")] is { } plain ? new XElement(A + "solidFill", Color(OdfUnits.Color(plain) ?? paper, opacity)) : new XElement(A + "noFill");
                return Gradient(gradient, null, veil: false, opacity, veil);
            case "hatch":
                var hatch = document.Styles.Paint("hatch", look[Draw("fill-hatch-name")]);
                return hatch == null ? new XElement(A + "noFill")
                    : Hatch(hatch, look[Draw("fill-hatch-solid")] == "true" ? OdfUnits.Color(look[Draw("fill-color")]) ?? "FFFFFF" : null, opacity);
            case "bitmap":
                return Bitmap(look, width, height, opacity) ?? new XElement(A + "noFill");
            case "none":
                return new XElement(A + "noFill");
            default:
                return null;
        }
    }

    /// <summary>The stops a gradient has from its start (0) to its end (1).</summary>
    static List<(double Offset, string Color, double Opacity)> Stops(XElement gradient, bool veil)
    {
        var stops = new List<(double, string, double)>();
        foreach (var stop in gradient.Elements())
        {
            if (!stop.Name.LocalName.EndsWith("stop", StringComparison.Ordinal))
                continue;
            var offset = Math.Clamp(Share((string?)stop.Attribute(OdfNs.Svg + "offset"), 0), 0, 1);
            var color = OdfUnits.Color((string?)stop.Attribute(OdfNs.Loext + "color-value") ?? (string?)stop.Attribute(OdfNs.Svg + "stop-color")) ?? "000000";
            stops.Add((offset, color, Share((string?)stop.Attribute(OdfNs.Svg + "stop-opacity"), 1)));
        }
        if (stops.Count >= 2)
            return [.. stops.OrderBy(s => s.Item1)];
        if (veil)
            return [(0, "000000", Share((string?)gradient.Attribute(Draw("start")), 1)), (1, "000000", Share((string?)gradient.Attribute(Draw("end")), 1))];
        string Dimmed(string which)
        {
            var color = OdfUnits.Color((string?)gradient.Attribute(Draw(which + "-color"))) ?? "000000";
            var share = Math.Clamp(Share((string?)gradient.Attribute(Draw(which + "-intensity")), 1), 0, 1);
            if (share >= 0.9995)
                return color;
            return string.Concat(Enumerable.Range(0, 3).Select(i => ((int)Math.Round(int.Parse(color.AsSpan(2 * i, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture) * share)).ToString("X2", CultureInfo.InvariantCulture)));
        }
        return [(0, Dimmed("start"), 1), (1, Dimmed("end"), 1)];
    }

    /// <summary>The color halfway between two stops by their numbers; null where the one halfway by their light looks the same.</summary>
    static (double Offset, string Color, double Opacity)? Between((double Offset, string Color, double Opacity) a, (double Offset, string Color, double Opacity) b)
    {
        static double Light(double value) => value <= 0.04045 ? value / 12.92 : Math.Pow((value + 0.055) / 1.055, 2.4);
        static double Number(double light) => light <= 0.0031308 ? light * 12.92 : 1.055 * Math.Pow(light, 1 / 2.4) - 0.055;
        var (color, far) = ("", 0.0);
        for (var i = 0; i < 6; i += 2)
        {
            var (one, other) = (int.Parse(a.Color.AsSpan(i, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture), int.Parse(b.Color.AsSpan(i, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture));
            var middle = (one + other) / 2.0;
            far = Math.Max(far, Math.Abs(Number((Light(one / 255.0) + Light(other / 255.0)) / 2) * 255 - middle));
            color += ((int)Math.Round(middle)).ToString("X2", CultureInfo.InvariantCulture);
        }
        return far < 6 || b.Offset - a.Offset < 0.02 ? null : ((a.Offset + b.Offset) / 2, color, (a.Opacity + b.Opacity) / 2);
    }

    /// <summary>A gradient as DrawingML has it; the transparency of one alike lies over its stops.</summary>
    /// <param name="colors">Where the stops are transparency alone, the color they veil.</param>
    XElement Gradient(XElement gradient, Func<double, (string Color, double Opacity)>? colors, bool veil, double opacity = 1, XElement? over = null)
    {
        var style = (string?)gradient.Attribute(Draw("style")) ?? "linear";
        var border = Math.Clamp(Share((string?)gradient.Attribute(Draw("border")), 0), 0, 1);
        var stops = Stops(gradient, veil);
        if (colors != null)
            stops = [.. stops.Select(s => (s.Offset, colors(s.Offset).Color, s.Opacity))];
        if (over != null)
        {
            // Both run the same way in most files; else the middle of the transparency stands for all of it.
            var veiled = Stops(over, veil: true);
            var same = ((string?)over.Attribute(Draw("style")) ?? "linear") == style;
            double At(double offset)
            {
                if (!same)
                    return veiled.Average(v => v.Opacity);
                for (var i = 1; i < veiled.Count; i++)
                {
                    if (offset <= veiled[i].Offset)
                    {
                        var (a, b) = (veiled[i - 1], veiled[i]);
                        return b.Offset - a.Offset < 1e-9 ? b.Opacity : a.Opacity + (b.Opacity - a.Opacity) * (offset - a.Offset) / (b.Offset - a.Offset);
                    }
                }
                return veiled[^1].Opacity;
            }
            stops = [.. stops.Select(s => (s.Offset, s.Color, At(s.Offset)))];
        }
        // Between two colors DrawingML goes by their light, OpenDocument's programs by their numbers: a stop in the middle holds the difference down.
        if (!document.ByOffice && !document.Ours && !veil)
            stops = [.. stops.SelectMany((s, i) => i > 0 && Between(stops[i - 1], s) is { } middle ? [middle, s] : new[] { s })];
        List<(double Offset, string Color, double Opacity)> placed;
        if (style == "axial")
        {
            // From the middle, where the start stands, to both edges, whose border keeps the color of the end.
            var half = stops.Select(s => (Offset: (1 - border) * s.Offset / 2, s.Color, s.Opacity)).ToList();
            placed = [.. half.AsEnumerable().Reverse().Select(s => (0.5 - s.Offset, s.Color, s.Opacity)), .. half.Skip(half[0].Offset < 1e-9 ? 1 : 0).Select(s => (0.5 + s.Offset, s.Color, s.Opacity))];
            if (border > 0)
                placed = [(0, half[^1].Color, half[^1].Opacity), .. placed, (1, half[^1].Color, half[^1].Opacity)];
        }
        else
        {
            // The border keeps the color of the start for so much of the way.
            placed = [.. stops.Select(s => (border + (1 - border) * s.Offset, s.Color, s.Opacity))];
            if (border > 0)
                placed.Insert(0, (0, placed[0].Color, placed[0].Opacity));
        }
        var degrees = OdfUnits.Degrees((string?)gradient.Attribute(Draw("angle"))) ?? 0;
        XElement List(IEnumerable<(double Offset, string Color, double Opacity)> list) =>
            new(A + "gsLst", list.Select(s => new XElement(A + "gs", new XAttribute("pos", Thousandths(Math.Clamp(s.Offset, 0, 1))), Color(s.Color, s.Opacity * opacity))));
        if (style is "linear" or "axial")
        {
            var angle = ((90 - degrees) % 360 + 360) % 360;
            return new XElement(A + "gradFill", new XAttribute("rotWithShape", 1), List(placed),
                new XElement(A + "lin", new XAttribute("ang", (long)Math.Round(angle * 60000)), new XAttribute("scaled", 0)));
        }
        // Around a point: DrawingML counts from the point outwards, OpenDocument from the edge inwards.
        var inward = placed.Select(s => (Offset: 1 - s.Offset, s.Color, s.Opacity)).Reverse();
        // PowerPoint counts the point's place across from the right.
        var (cx, cy) = (Math.Clamp(Share((string?)gradient.Attribute(Draw("cx")), 0.5), 0, 1), Math.Clamp(Share((string?)gradient.Attribute(Draw("cy")), 0.5), 0, 1));
        if (document.ByOffice)
            cx = 1 - cx;
        return new XElement(A + "gradFill", new XAttribute("rotWithShape", 1), List(inward),
            new XElement(A + "path", new XAttribute("path", style is "square" or "rectangular" ? "rect" : "circle"),
                new XElement(A + "fillToRect", new XAttribute("l", Thousandths(cx)), new XAttribute("t", Thousandths(cy)), new XAttribute("r", Thousandths(1 - cx)), new XAttribute("b", Thousandths(1 - cy)))));
    }

    /// <summary>
    /// Turns a filling round for a shape that is mirrored: there a gradient keeps its directions, while DrawingML mirrors it with the shape.
    /// </summary>
    public static void Mirror(XElement fill, bool across, bool down)
    {
        if (fill.Element(A + "lin") is { } line && (long?)line.Attribute("ang") is { } angle)
        {
            angle = across ? 10800000 - angle : angle;
            line.SetAttributeValue("ang", (((down ? -angle : angle) % 21600000) + 21600000) % 21600000);
        }
        if (fill.Element(A + "path")?.Element(A + "fillToRect") is not { } focus)
            return;
        void Swap(string one, string other)
        {
            var (first, second) = ((string?)focus.Attribute(one), (string?)focus.Attribute(other));
            focus.SetAttributeValue(one, second);
            focus.SetAttributeValue(other, first);
        }
        if (across)
            Swap("l", "r");
        if (down)
            Swap("t", "b");
    }

    /// <summary>A hatch as the pattern of DrawingML next to it: by its lines' direction and how close they are.</summary>
    static XElement Hatch(XElement hatch, string? ground, double opacity)
    {
        var color = OdfUnits.Color((string?)hatch.Attribute(Draw("color"))) ?? "000000";
        var style = (string?)hatch.Attribute(Draw("style")) ?? "single";
        var degrees = OdfUnits.Degrees((string?)hatch.Attribute(Draw("rotation"))) ?? 0;
        var apart = OdfUnits.Points((string?)hatch.Attribute(Draw("distance"))) ?? 3;
        // The lines' direction in steps of 45 degrees, counted against the clock.
        var turn = ((int)Math.Round(degrees / 45) % 4 + 4) % 4;
        var (close, wide) = (apart < 3.5, apart > 5);
        var preset = style switch
        {
            "double" or "triple" => turn % 2 == 0 ? wide ? "lgGrid" : "smGrid" : wide ? "openDmnd" : "smCheck",
            _ => turn switch
            {
                0 => close ? "ltHorz" : "horz",
                1 => close ? "ltUpDiag" : "wdUpDiag",
                2 => close ? "ltVert" : "vert",
                _ => close ? "ltDnDiag" : "wdDnDiag",
            },
        };
        if (preset == "smCheck")
            preset = "diagCross";
        return new XElement(A + "pattFill", new XAttribute("prst", preset), new XElement(A + "fgClr", Color(color, opacity)), new XElement(A + "bgClr", Color(ground ?? "FFFFFF", ground == null ? 0 : opacity)));
    }

    /// <summary>A filling of a picture: stretched, laid side by side, or once in its own size.</summary>
    XElement? Bitmap(OdfLook look, double width, double height, double opacity)
    {
        if (document.Styles.Paint("fill-image", look[Draw("fill-image-name")]) is not { } image || document.Bytes(image) is not { } bytes)
            return null;
        // Eight by eight dots of two colors, laid side by side in their own size, are one of Office's patterns.
        if ((look[OdfNs.Style + "repeat"] ?? "repeat") == "repeat" && OdfPixels.Pattern(bytes) is var (preset, set, clear) && OdfUnits.Points(look[Draw("fill-image-width")]) is null or <= 0 or (> 4 and < 9))
        {
            return new XElement(A + "pattFill", new XAttribute("prst", preset), new XElement(A + "fgClr", Color(set.Color, set.Opacity * opacity)),
                new XElement(A + "bgClr", Color(clear.Color, clear.Opacity * opacity)));
        }
        if (picture(bytes) is not { } id)
            return null;
        var blip = new XElement(A + "blip", new XAttribute(R + "embed", id), opacity < 0.9995 ? new XElement(A + "alphaModFix", new XAttribute("amt", Thousandths(opacity))) : null);
        var fill = new XElement(A + "blipFill", new XAttribute("dpi", 0), new XAttribute("rotWithShape", 1), blip, new XElement(A + "srcRect"));
        var repeat = look[OdfNs.Style + "repeat"] ?? "repeat";
        if (repeat == "stretch" || width <= 0 || height <= 0)
        {
            fill.Add(new XElement(A + "stretch", new XElement(A + "fillRect")));
            return fill;
        }
        var (own, up) = OdfPictures.Size(bytes) ?? (72, 72);
        double Wanted(string name, double whole, double natural) =>
            look[Draw(name)] is not { } text ? natural : OdfUnits.Percent(text) is { } share ? share > 0 ? share * whole : natural : OdfUnits.Points(text) is { } points and > 0 ? points : natural;
        var (w, h) = (Wanted("fill-image-width", width, own), Wanted("fill-image-height", height, up));
        var point = look[Draw("fill-image-ref-point")] ?? (repeat == "no-repeat" ? "center" : "center");
        var (across, down) = (point.Contains("left", StringComparison.Ordinal) ? 0 : point.Contains("right", StringComparison.Ordinal) ? 1 : 0.5,
            point.Contains("top", StringComparison.Ordinal) ? 0 : point.Contains("bottom", StringComparison.Ordinal) ? 1 : 0.5);
        if (repeat == "no-repeat")
        {
            var (left, top) = ((width - w) * across, (height - h) * down);
            fill.Add(new XElement(A + "stretch", new XElement(A + "fillRect", new XAttribute("l", Thousandths(left / width)), new XAttribute("t", Thousandths(top / height)),
                new XAttribute("r", Thousandths((width - left - w) / width)), new XAttribute("b", Thousandths((height - top - h) / height)))));
            return fill;
        }
        var align = (down, across) switch { (0, 0) => "tl", (0, 1) => "tr", (0, _) => "t", (1, 0) => "bl", (1, 1) => "br", (1, _) => "b", (_, 0) => "l", (_, 1) => "r", _ => "ctr" };
        fill.Add(new XElement(A + "tile", new XAttribute("tx", OdfUnits.Emu(w * Share(look[Draw("fill-image-ref-point-x")], 0))), new XAttribute("ty", OdfUnits.Emu(h * Share(look[Draw("fill-image-ref-point-y")], 0))),
            new XAttribute("sx", Thousandths(Math.Clamp(w / own, 0.0001, 100))), new XAttribute("sy", Thousandths(Math.Clamp(h / up, 0.0001, 100))), new XAttribute("flip", "none"), new XAttribute("algn", align)));
        return fill;
    }

    /// <summary>The id of a picture the painted things show; null for bytes that are none.</summary>
    public string? Picture(byte[] bytes) => picture(bytes);

    /// <summary>The line a look says (a:ln).</summary>
    /// <param name="otherwise">What a shape has whose look names no kind of line.</param>
    public XElement? Line(OdfLook look, string otherwise = "none", bool ends = true, XName? name = null)
    {
        name ??= A + "ln";
        var kind = look[Draw("stroke")] ?? otherwise;
        if (kind == "none")
            return new XElement(name, new XElement(A + "noFill"));
        if (kind is not ("solid" or "dash"))
            return null;
        var width = Math.Max(0, OdfUnits.Points(look[OdfNs.Svg + "stroke-width"]) ?? 0);
        var line = new XElement(name, new XAttribute("w", Math.Min(OdfUnits.Emu(width), 20116800)));
        var cap = look[OdfNs.Svg + "stroke-linecap"] switch { "round" => "rnd", "square" => "sq", "butt" => "flat", _ => null };
        XElement? dashes = null;
        if (kind == "dash" && document.Styles.Paint("stroke-dash", look[Draw("stroke-dash")]) is { } dash)
        {
            dashes = Dashes(dash, width);
            if ((string?)dash.Attribute(Draw("style")) == "round")
                cap ??= "rnd";
        }
        if (cap != null)
            line.Add(new XAttribute("cap", cap));
        line.Add(new XElement(A + "solidFill", Color(OdfUnits.Color(look[OdfNs.Svg + "stroke-color"]) ?? Ink, Share(look[OdfNs.Svg + "stroke-opacity"], 1))));
        line.Add(dashes ?? new XElement(A + "prstDash", new XAttribute("val", "solid")));
        line.Add(look[Draw("stroke-linejoin")] switch
        {
            "miter" => new XElement(A + "miter", new XAttribute("lim", 800000)),
            "bevel" or "none" => new XElement(A + "bevel"),
            _ => new XElement(A + "round"),
        });
        if (ends)
            line.Add(End(look, "start", "headEnd", width), End(look, "end", "tailEnd", width));
        return line;
    }

    /// <summary>Dashes in shares of the line's width; a hair line counts as one of a point.</summary>
    public static XElement? Dashes(XElement dash, double width)
    {
        var unit = width > 0 ? width : 1;
        long Length(string name, double otherwise) => (string?)dash.Attribute(Draw(name)) is { } text ? OdfUnits.Percent(text) is { } share ? Thousandths(share) : OdfUnits.Points(text) is { } points ? Thousandths(points / unit) : Thousandths(otherwise) : Thousandths(otherwise);
        var gap = Math.Max(1000, Length("distance", 1));
        var list = new XElement(A + "custDash");
        foreach (var which in new[] { "dots1", "dots2" })
        {
            var count = Math.Clamp(OdfUnits.Whole((string?)dash.Attribute(Draw(which))) ?? 0, 0, 30);
            var length = Math.Max(1000, Length(which + "-length", 1));
            for (var i = 0; i < count; i++)
                list.Add(new XElement(A + "ds", new XAttribute("d", length), new XAttribute("sp", gap)));
        }
        if (!list.HasElements)
            return null;
        // The dashes DrawingML has names for.
        var pattern = string.Join(' ', list.Elements().Select(d => $"{Math.Round((double)d.Attribute("d")! / 100000)}:{Math.Round((double)d.Attribute("sp")! / 100000)}"));
        var preset = pattern switch
        {
            "1:1" => "sysDot", "3:1" => "sysDash", "4:3" => "dash", "8:3" => "lgDash", "1:3" => "dot", "3:1 1:1" => "sysDashDot", "3:1 1:1 1:1" => "sysDashDotDot",
            "4:3 1:3" => "dashDot", "8:3 1:3" => "lgDashDot", "8:3 1:3 1:3" => "lgDashDotDot",
            _ => null,
        };
        return preset != null ? new XElement(A + "prstDash", new XAttribute("val", preset)) : list;
    }

    /// <summary>A line's end by the shape its marker has: DrawingML knows five and three sizes of each.</summary>
    XElement? End(OdfLook look, string which, string element, double width)
    {
        if (look[Draw("marker-" + which)] is not { Length: > 0 } name || document.Styles.Paint("marker", name) is not { } marker)
            return null;
        var path = OdfPath.Svg((string?)marker.Attribute(OdfNs.Svg + "d") ?? "");
        if (path.Bounds() is not var (left, top, right, bottom))
            return null;
        var steps = path.Parts[0].Steps;
        var points = steps.Where(s => s.Step is OdfPath.Step.Move or OdfPath.Step.Line).Select(s => (X: s.Points[^2], Y: s.Points[^1])).ToList();
        if (points.Count > 1 && points[0] == points[^1])
            points.RemoveAt(points.Count - 1);
        var label = OdfStyles.Decode(name);
        var kind = label.Contains("Stealth", StringComparison.OrdinalIgnoreCase) || label.Contains("concave", StringComparison.OrdinalIgnoreCase) ? "stealth"
            : label.Contains("Open", StringComparison.Ordinal) && label.StartsWith("ms", StringComparison.Ordinal) ? "arrow"
            : label.Contains("Diamond", StringComparison.OrdinalIgnoreCase) || label.StartsWith("Square 45", StringComparison.Ordinal) ? "diamond"
            : steps.Count(s => s.Step == OdfPath.Step.Curve) >= 3 ? "oval"
            : points.Count == 3 ? "triangle"
            // Four corners are a diamond where two of them are the widest in the middle, and an arrow with a notch where one is not.
            : points.Count == 4 ? points.Count(p => Math.Abs(p.Y - (top + bottom) / 2) < (bottom - top) * 0.1) == 2 ? "diamond" : "stealth"
            : points.Count == 6 ? "arrow" : "triangle";
        var size = OdfUnits.Points(look[Draw($"marker-{which}-width")]) ?? 0;
        var unit = Math.Max(width, 2);
        static string Grade(double ratio) => ratio < 2.5 ? "sm" : ratio < 4 ? "med" : "lg";
        var (across, along) = (size / unit, size / unit * (right > left ? (bottom - top) / (right - left) : 1));
        // PowerPoint's own markers say their sizes in their names: nine, by length and width.
        if (label.StartsWith("ms", StringComparison.Ordinal) && label.LastIndexOf(' ') is > 0 and var space && OdfUnits.Whole(label[(space + 1)..]) is >= 1 and <= 9 and var number)
        {
            string[] grades = ["sm", "med", "lg"];
            return new XElement(A + element, new XAttribute("type", kind), new XAttribute("w", grades[(number - 1) / 3]), new XAttribute("len", grades[(number - 1) % 3]));
        }
        return new XElement(A + element, new XAttribute("type", kind), new XAttribute("w", size > 0 ? Grade(across) : "med"), new XAttribute("len", size > 0 ? Grade(along) : "med"));
    }

    /// <summary>The effects a look says: shadow, glow, soft edges; null where it says none.</summary>
    public XElement? Effects(OdfLook look)
    {
        var effects = new XElement(A + "effectLst");
        if (OdfUnits.Points(look[OdfNs.Loext + "glow-radius"]) is { } glow and > 0)
            effects.Add(new XElement(A + "glow", new XAttribute("rad", OdfUnits.Emu(glow)), Color(OdfUnits.Color(look[OdfNs.Loext + "glow-color"]) ?? "000000", 1 - Share(look[OdfNs.Loext + "glow-transparency"], 0))));
        if (look[Draw("shadow")] == "visible")
        {
            var (x, y) = (OdfUnits.Points(look[Draw("shadow-offset-x")]) ?? 0, OdfUnits.Points(look[Draw("shadow-offset-y")]) ?? 0);
            var direction = (Math.Atan2(y, x) * 180 / Math.PI + 360) % 360;
            effects.Add(new XElement(A + "outerShdw", new XAttribute("blurRad", OdfUnits.Emu(OdfUnits.Points(look[OdfNs.Loext + "shadow-blur"]) ?? 0)), new XAttribute("dist", OdfUnits.Emu(Math.Sqrt(x * x + y * y))),
                new XAttribute("dir", (long)Math.Round(direction * 60000) % 21600000), new XAttribute("algn", "tl"), new XAttribute("rotWithShape", document.ByOffice ? 1 : 0),
                Color(OdfUnits.Color(look[Draw("shadow-color")]) ?? "808080", Share(look[Draw("shadow-opacity")], 1))));
        }
        if (OdfUnits.Points(look[OdfNs.Loext + "softedge-radius"]) is { } soft and > 0)
            effects.Add(new XElement(A + "softEdge", new XAttribute("rad", OdfUnits.Emu(soft))));
        return effects.HasElements ? effects : null;
    }

    /// <summary>What a picture's look changes in it, as the elements within DrawingML's blip.</summary>
    public static IEnumerable<XElement> Tones(OdfLook look)
    {
        var opacity = Share(look[Draw("image-opacity")], 1);
        if (opacity < 0.9995)
            yield return new XElement(A + "alphaModFix", new XAttribute("amt", Thousandths(Math.Clamp(opacity, 0, 1))));
        var (bright, contrast) = (Share(look[Draw("luminance")], 0), Share(look[Draw("contrast")], 0));
        switch (look[Draw("color-mode")])
        {
            case "greyscale":
                yield return new XElement(A + "grayscl");
                break;
            case "mono":
                yield return new XElement(A + "biLevel", new XAttribute("thresh", 50000));
                break;
            case "watermark":
                (bright, contrast) = (bright + 0.5, contrast - 0.7);
                break;
        }
        if (Math.Abs(bright) > 0.0005 || Math.Abs(contrast) > 0.0005)
            yield return new XElement(A + "lum", new XAttribute("bright", Thousandths(Math.Clamp(bright, -1, 1))), new XAttribute("contrast", Thousandths(Math.Clamp(contrast, -1, 1))));
    }

    /// <summary>What is cut off a picture (fo:clip, measured in the picture's own size) as DrawingML's shares; null where nothing is.</summary>
    public static XElement? Clip(OdfLook look, byte[] bytes)
    {
        if (look[OdfNs.Fo + "clip"] is not { } clip || !clip.StartsWith("rect(", StringComparison.Ordinal) || OdfPictures.Size(bytes) is not var (width, height) || width <= 0 || height <= 0)
            return null;
        var sides = clip[5..].TrimEnd(')', ' ').Split([',', ' '], StringSplitOptions.RemoveEmptyEntries).Select(s => s == "auto" ? 0 : OdfUnits.Points(s) ?? 0).ToArray();
        if (sides.Length != 4 || sides.All(s => Math.Abs(s) < 0.05))
            return null;
        XAttribute? Side(string name, double share) => Math.Abs(share) > 0.00005 ? new XAttribute(name, Thousandths(Math.Clamp(share, -10, 0.999))) : null;
        return new XElement(A + "srcRect", Side("l", sides[3] / width), Side("t", sides[0] / height), Side("r", sides[1] / width), Side("b", sides[2] / height));
    }
}
