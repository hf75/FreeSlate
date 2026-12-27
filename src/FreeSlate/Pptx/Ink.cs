using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Rendering;

namespace FreeSlate.Pptx;

/// <summary>
/// Ink (p:contentPart with an InkML part, catalog: picture.ink): every trace drawn as a stroke with its brush (width,
/// color, transparency, tip). The smallest trace coordinates go to the content part's top left corner; a part as
/// large as its points plus the last brush's width (its natural size, as PowerPoint writes it) keeps the ink's
/// scale, any other size stretches the points to fill it; stroke widths never scale (measured with ten parts moved,
/// enlarged and at their natural size). A part with a highlighter (rasterOp maskPen) is drawn half transparent as a
/// whole.
/// </summary>
static class Ink
{
    static readonly XNamespace InkMl = "http://www.w3.org/2003/InkML";
    static readonly XNamespace InkAction = "http://schemas.microsoft.com/office/powerpoint/2014/inkAction";

    /// <summary>Whether a part is ink: InkML, or InkActionML (ink recorded for replay).</summary>
    public static bool IsInk(XDocument part) => part.Root?.Name == InkMl + "ink" || part.Root?.Name == InkAction + "actions";

    sealed record Brush(double Width, RgbColor Color, double Opacity, bool Rectangle, bool Highlighter = false, bool IgnorePressure = false,
        bool FitToCurve = false);

    /// <summary>The natural size of ink in pixels: its points and the last brush's width; null for a part without a trace.</summary>
    public static (double Width, double Height)? Size(XDocument ink)
    {
        if (ink.Root is not { } root || Traces(root) is not { Traces.Count: > 0 } read)
            return null;
        var all = read.Traces.SelectMany(t => t.Points).ToList();
        var natural = read.Traces[^1].Brush.Width * 96 / 2.54;
        return ((all.Max(p => p.X) - all.Min(p => p.X)) * read.Unit + natural, (all.Max(p => p.Y) - all.Min(p => p.Y)) * read.Unit + natural);
    }

    /// <summary>The traces of ink with their brushes, points in the ink's units (channels X and Y wherever they stand) and the pen's pressure as a fraction, and how many pixels a unit is.</summary>
    static (List<(List<(double X, double Y)> Points, List<double> Pressure, Brush Brush)> Traces, double Unit) Traces(XElement root)
    {
        var definitions = root.Descendants(InkMl + "definitions").ToList();
        var brushes = definitions.SelectMany(d => d.Elements(InkMl + "brush"))
            .Where(b => b.Attribute(XNamespace.Xml + "id") != null)
            .ToDictionary(b => "#" + b.Attribute(XNamespace.Xml + "id")!.Value, ReadBrush);
        var contexts = definitions.SelectMany(d => d.Elements(InkMl + "context"))
            .Where(c => c.Attribute(XNamespace.Xml + "id") != null)
            .ToDictionary(c => "#" + c.Attribute(XNamespace.Xml + "id")!.Value, c => c);

        var traces = new List<(List<(double X, double Y)> Points, List<double> Pressure, Brush Brush)>();
        Brush? previousBrush = null;
        // InkActionML adds strokes and may remove them again; the strokes still there are drawn.
        var removed = root.Descendants(InkAction + "action").Where(a => a.Attribute("type")?.Value == "remove")
            .SelectMany(a => a.Descendants(InkAction + "actionData")).Select(d => d.Attribute("ref")?.Value?.TrimStart('#'))
            .Where(r => r != null).ToHashSet();
        foreach (var trace in root.Descendants(InkMl + "trace"))
        {
            if (removed.Count > 0 && (removed.Contains(trace.Attribute(XNamespace.Xml + "id")?.Value) || removed.Contains(trace.Parent?.Attribute(XNamespace.Xml + "id")?.Value))
                || trace.Ancestors(InkAction + "action").Any(a => a.Attribute("type")?.Value == "remove"))
                continue;
            var brush = trace.Attribute("brushRef")?.Value is { } brushRef && brushes.TryGetValue(brushRef, out var b) ? b : previousBrush ?? new Brush(0.05, RgbColor.Black, 1, false);
            previousBrush = brush;
            var context = trace.Attribute("contextRef")?.Value is { } contextRef && contexts.TryGetValue(contextRef, out var c) ? c : contexts.Values.FirstOrDefault();
            var channelElements = context?.Descendants(InkMl + "channel").ToList() ?? [];
            var channels = channelElements.Count > 0 ? channelElements.Select(ch => ch.Attribute("name")?.Value ?? "").ToList() : ["X", "Y"];
            var (ix, iy) = (Math.Max(0, channels.IndexOf("X")), Math.Max(0, channels.IndexOf("Y")));
            if (iy == ix) iy = ix + 1;
            var force = channels.IndexOf("F");
            var maxForce = force >= 0 && double.TryParse(channelElements[force].Attribute("max")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var m) && m > 0 ? m : 0;
            var raw = Points(trace.Value, Math.Max(channels.Count, Math.Max(ix, iy) + 1));
            var points = raw.Select(p => (p[ix], p[iy])).ToList();
            // Without a pressure channel (or with ignorePressure) every point has the nominal pressure (half).
            var pressure = raw.Select(p => maxForce > 0 && !brush.IgnorePressure ? Math.Clamp(p[force] / maxForce, 0, 1) : 0.5).ToList();
            if (points.Count > 0)
                traces.Add((points, pressure, brush));
        }
        // One unit of the ink is 1/1000 cm unless the context says otherwise.
        return (traces, 96 / 2.54 / Resolution(contexts.Values.FirstOrDefault()));
    }

    /// <summary>How far the ink's strokes reach over the points they follow: half the widest pen, in pixels.</summary>
    internal static double Reach(XDocument ink) => ink.Root is { } root ? Traces(root).Traces.Select(t => t.Brush.Width * 48 / 2.54).DefaultIfEmpty(0).Max() : 0;

    /// <summary>
    /// An InkML part drawn into a box of <paramref name="width"/> × <paramref name="height"/> pixels: each trace a path,
    /// stroked with its brush, or one with the pen's pressure filled as its tapered outline.
    /// </summary>
    /// <param name="sheet">
    /// Whether it lies on a sheet of Excel, which stretches the points both ways as soon as the box has another size than its
    /// natural one in either (measured in Excel 16).
    /// </param>
    /// <param name="blends">Whether a highlighter's color is multiplied with what is under it (measured in Excel's window) rather than drawn half transparent.</param>
    public static List<SceneItem> Render(XDocument ink, double width, double height, bool sheet = false, bool blends = false)
    {
        if (ink.Root is not { } root)
            return [];
        var (traces, unit) = Traces(root);
        if (traces.Count == 0)
            return [];

        var all = traces.SelectMany(t => t.Points).ToList();
        var (minX, maxX, minY, maxY) = (all.Min(p => p.X), all.Max(p => p.X), all.Min(p => p.Y), all.Max(p => p.Y));
        var natural = traces[^1].Brush.Width * 96 / 2.54;
        bool Kept(double extent, double box) => Math.Abs(box - (extent * unit + natural)) < 0.75;
        double Scale(double extent, double box, bool kept) => kept || extent * unit < 1e-6 ? unit : box / extent;
        var (keptX, keptY) = (Kept(maxX - minX, width), Kept(maxY - minY, height));
        if (sheet)
            keptX = keptY = keptX && keptY;
        var (sx, sy) = (Scale(maxX - minX, width, keptX), Scale(maxY - minY, height, keptY));
        var (ox, oy) = (0.0, 0.0);
        var highlighter = traces.Any(t => t.Brush.Highlighter);
        var half = highlighter && !blends;
        var blend = highlighter && blends ? " style=\"mix-blend-mode:multiply\"" : "";

        var drawn = new List<SceneItem>();
        foreach (var (points, pressure, brush) in traces)
        {
            var nominal = brush.Width * 96 / 2.54;
            var opacityOf = half ? Math.Min(brush.Opacity, 0.5) : brush.Opacity;
            // With the pen's pressure the width follows it: (0.25 + 1.5 pressure) times the brush width, so half
            // pressure draws the brush's width and full pressure 1.75 times it, tapering smoothly between points
            // (measured); the stroke is drawn as tapered pieces with round joints.
            if (pressure.Any(f => Math.Abs(f - 0.5) > 0.001) && !brush.Rectangle)
            {
                var screen = points.Select(p => (X: ox + (p.X - minX) * sx, Y: oy + (p.Y - minY) * sy)).ToList();
                var radius = pressure.Select(f => nominal * (0.25 + 1.5 * f) / 2).ToList();
                var shape = new StringBuilder();
                for (var i = 0; i < screen.Count; i++)
                {
                    var (x, y) = screen[i];
                    shape.Append($"M{Units.Css(x - radius[i])} {Units.Css(y)}a{Units.Css(radius[i])} {Units.Css(radius[i])} 0 1 0 {Units.Css(2 * radius[i])} 0a{Units.Css(radius[i])} {Units.Css(radius[i])} 0 1 0 {Units.Css(-2 * radius[i])} 0Z");
                    if (i + 1 >= screen.Count)
                        continue;
                    var (x2, y2) = screen[i + 1];
                    var length = Math.Sqrt((x2 - x) * (x2 - x) + (y2 - y) * (y2 - y));
                    if (length < 1e-6)
                        continue;
                    var (nx, ny) = (-(y2 - y) / length, (x2 - x) / length);
                    shape.Append($"M{Units.Css(x + nx * radius[i])} {Units.Css(y + ny * radius[i])}L{Units.Css(x2 + nx * radius[i + 1])} {Units.Css(y2 + ny * radius[i + 1])}" +
                                 $"L{Units.Css(x2 - nx * radius[i + 1])} {Units.Css(y2 - ny * radius[i + 1])}L{Units.Css(x - nx * radius[i])} {Units.Css(y - ny * radius[i])}Z");
                }
                drawn.Add(new SvgGroupItem($" fill=\"{brush.Color.ToHex()}\"{(opacityOf < 0.999 ? $" opacity=\"{Units.Css4(opacityOf)}\"" : "")}",
                    [new ShapePathItem(shape.ToString(), new SolidFill(brush.Color), null, " fill-rule=\"nonzero\"" + blend)]));
                continue;
            }
            var d = new StringBuilder();
            var screenPoints = points.Select(p => (X: ox + (p.X - minX) * sx, Y: oy + (p.Y - minY) * sy)).ToList();
            // fitToCurve draws a smooth curve through the points (PowerPoint draws the stroke as cubic Beziers fitted to
            // them, a pressure-following one as a polyline through the points moved onto that curve; dense ink stays
            // within half a pixel of its polyline either way, measured).
            var pieces = brush.FitToCurve && points.Count > 2 ? CurveFit.Fit(screenPoints) : [];
            if (pieces.Count > 0)
            {
                d.Append('M').Append(Units.Css(pieces[0].A.X)).Append(' ').Append(Units.Css(pieces[0].A.Y));
                foreach (var piece in pieces)
                    d.Append('C').Append(Units.Css(piece.B.X)).Append(' ').Append(Units.Css(piece.B.Y)).Append(' ')
                        .Append(Units.Css(piece.C.X)).Append(' ').Append(Units.Css(piece.C.Y)).Append(' ')
                        .Append(Units.Css(piece.D.X)).Append(' ').Append(Units.Css(piece.D.Y));
            }
            else
            {
                for (var i = 0; i < screenPoints.Count; i++)
                    d.Append(i == 0 ? 'M' : 'L').Append(Units.Css(screenPoints[i].X)).Append(' ').Append(Units.Css(screenPoints[i].Y));
            }
            if (points.Count == 1)
                d.Append("h0.01");   // a dot
            var stroke = brush.Width * 96 / 2.54;
            var cap = brush.Rectangle ? "square" : "round";
            var join = brush.Rectangle ? "miter" : "round";
            var opacity = half ? Math.Min(brush.Opacity, 0.5) : brush.Opacity;
            // The stroke's outline as DrawingML's (round or square tips and joins, SVG's miter limit), translucent as
            // the brush is.
            var outline = new Outline(stroke * Units.EmuPerPixel, new SolidFill(opacity < 0.999 ? brush.Color with { A = opacity } : brush.Color), "solid",
                brush.Rectangle ? "sq" : "rnd", join, 4, "sng");
            drawn.Add(new ShapePathItem(d.ToString(), Fill.None, outline,
                $" fill=\"none\" stroke=\"{brush.Color.ToHex()}\" stroke-width=\"{Units.Css(stroke)}\" stroke-linecap=\"{cap}\" stroke-linejoin=\"{join}\""
                + (opacity < 0.999 ? $" stroke-opacity=\"{Units.Css4(opacity)}\"" : "") + blend));
        }
        return drawn;
    }

    static Brush ReadBrush(XElement brush)
    {
        string? Property(string name) => brush.Elements(InkMl + "brushProperty").FirstOrDefault(p => p.Attribute("name")?.Value == name)?.Attribute("value")?.Value;
        double Number(string? value, double fallback) => double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : fallback;
        var widthProperty = brush.Elements(InkMl + "brushProperty").FirstOrDefault(p => p.Attribute("name")?.Value == "width");
        var width = Number(widthProperty?.Attribute("value")?.Value, 0.05);
        if (widthProperty?.Attribute("units")?.Value is "mm") width /= 10;
        else if (widthProperty?.Attribute("units")?.Value is "in") width *= 2.54;
        var color = Property("color") is { } hex ? RgbColor.FromHex(hex) : RgbColor.Black;
        // transparency: 0 (opaque) to 255; highlighters (maskPen) show half.
        var opacity = 1 - Math.Clamp(Number(Property("transparency"), 0), 0, 255) / 255;
        var highlighter = Property("rasterOp") == "maskPen";
        return new Brush(width, color, opacity, Property("tip") == "rectangle", highlighter, Property("ignorePressure") is "1" or "true",
            Property("fitToCurve") is "1" or "true");
    }

    /// <summary>Points per centimeter of the context's X channel (1000 by default).</summary>
    static double Resolution(XElement? context)
    {
        var property = context?.Descendants(InkMl + "channelProperty").FirstOrDefault(p => p.Attribute("channel")?.Value == "X" && p.Attribute("name")?.Value == "resolution");
        return double.TryParse(property?.Attribute("value")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && v > 0 ? v : 1000;
    }

    /// <summary>
    /// The points of an InkML trace: comma-separated points, values per channel; a value may switch its channel to
    /// explicit (!), first differences (') or second differences (") and the mode stays until it changes.
    /// </summary>
    static List<double[]> Points(string data, int channels)
    {
        var result = new List<double[]>();
        var modes = new char[channels];
        var last = new double[channels];
        var velocity = new double[channels];
        foreach (var point in data.Split(','))
        {
            var tokens = Tokens(point.Trim());
            if (tokens.Count == 0)
                continue;
            var values = new double[channels];
            for (var c = 0; c < channels; c++)
            {
                if (c >= tokens.Count)
                {
                    values[c] = last[c];
                    continue;
                }
                var (mode, number) = tokens[c];
                if (mode != '\0') modes[c] = mode == '!' ? '\0' : mode;
                var value = modes[c] switch
                {
                    '\'' => last[c] + number,
                    '"' => last[c] + velocity[c] + number,
                    _ => number,
                };
                velocity[c] = modes[c] switch { '\'' => number, '"' => velocity[c] + number, _ => value - last[c] };
                values[c] = value;
                last[c] = value;
            }
            result.Add(values);
        }
        return result;
    }

    /// <summary>The values of one point with their mode prefixes (! ' ").</summary>
    static List<(char Mode, double Value)> Tokens(string point)
    {
        var tokens = new List<(char, double)>();
        var i = 0;
        while (i < point.Length)
        {
            while (i < point.Length && char.IsWhiteSpace(point[i])) i++;
            if (i >= point.Length) break;
            var mode = point[i] is '!' or '\'' or '"' ? point[i++] : '\0';
            while (i < point.Length && char.IsWhiteSpace(point[i])) i++;
            var start = i;
            // A number: sign, digits, point, exponent; a new sign or mode starts the next value.
            if (i < point.Length && point[i] is '-' or '+') i++;
            while (i < point.Length && (char.IsDigit(point[i]) || point[i] is '.' or 'e' or 'E' || (point[i] is '-' or '+' && i > start && point[i - 1] is 'e' or 'E'))) i++;
            if (i == start)
            {
                i++;
                continue;
            }
            if (double.TryParse(point[start..i], NumberStyles.Float, CultureInfo.InvariantCulture, out var value))
                tokens.Add((mode, value));
        }
        return tokens;
    }
}
