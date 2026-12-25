using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Html;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// How bodies in space look (catalog: chart.threeD): the light on columns, bars, areas, lines and walls, and the fills laid on
/// them. Office projects a fill through a body: its box is the front of the body (the top of a slice), and what lies
/// behind a point of it has the point's color, so that a gradient from left to right ends on the right side in its last
/// color and runs over the top as it does over the front (measured in Excel on boxes, cylinders, pyramids, areas, lines and
/// pies with gradients of 0, 45 and 90° and around a point: xlsx/print/c-skins).
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>What a face's light makes of a color: a share of it, and the white it throws back.</summary>
    readonly record struct Shine(double Shade, double Gloss)
    {
        public RgbColor On(RgbColor color) =>
            new(Math.Min(1, color.R * Shade + Gloss), Math.Min(1, color.G * Shade + Gloss), Math.Min(1, color.B * Shade + Gloss), color.A);

        /// <summary>A fill of colors in this light; pictures stay as they are.</summary>
        public Fill On(Fill fill)
        {
            var light = this;
            return fill switch
            {
                SolidFill solid => new SolidFill(light.On(solid.Color)),
                GradientFill gradient => gradient with { Stops = [.. gradient.Stops.Select(s => s with { Color = light.On(s.Color) })] },
                PatternFill pattern => pattern with { Foreground = light.On(pattern.Foreground), Background = light.On(pattern.Background) },
                _ => fill,
            };
        }
    }

    /// <summary>A fill laid on a body: where a point of the body takes it from, in shares of the fill's box, and that box's sides.</summary>
    sealed class Skin(Fill fill, double width, double height, Func<(double X, double Y, double Z), (double U, double V)> place)
    {
        /// <summary>The fill, a gradient with all the stops it takes to look like Office's.</summary>
        public Fill Fill { get; } = fill is GradientFill gradient ? gradient with { Stops = SvgPaint.PowerPointStops(gradient.Stops, gradient.Bell), Bell = false } : fill;
        public double Width { get; } = width;
        public double Height { get; } = height;
        public Func<(double X, double Y, double Z), (double U, double V)> Place { get; } = place;

        /// <summary>Laid on the front of a body that stands in a chart with axes, between two corners of it.</summary>
        public static Skin Front(Fill fill, double x0, double y0, double x1, double y1) =>
            new(fill, Math.Abs(x1 - x0), Math.Abs(y1 - y0), p => (Share(p.X, Math.Min(x0, x1), Math.Max(x0, x1)), 1 - Share(p.Y, Math.Min(y0, y1), Math.Max(y0, y1))));

        /// <summary>Laid on the top of a slice, its upper edge at the back.</summary>
        public static Skin Top(Fill fill, double x0, double z0, double x1, double z1) =>
            new(fill, x1 - x0, z1 - z0, p => (Share(p.X, x0, x1), 1 - Share(p.Z, z0, z1)));

        static double Share(double at, double from, double to) => to - from < 1e-12 ? 0.5 : (at - from) / (to - from);

        /// <summary>The color at a point of the body, without light.</summary>
        public RgbColor At((double X, double Y, double Z) point) =>
            Fill is GradientFill gradient ? GradientColor(gradient.Stops, Along(gradient, Place(point))) : Fill.MainColor(Fill) ?? RgbColor.Black;

        /// <summary>How far a place lies along a gradient, 0 at its first color and 1 at its last.</summary>
        public double Along(GradientFill gradient, (double U, double V) place)
        {
            if (gradient.Angle is { } angle)
            {
                // A scaled angle is one of the unit square, stretched with it to the box.
                var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
                var (w, h) = gradient.Scaled ? (1.0, 1.0) : (Width, Height);
                return ((place.U - 0.5) * w * cos + (place.V - 0.5) * h * sin) / Math.Max(1e-12, Math.Abs(w * cos) + Math.Abs(h * sin)) + 0.5;
            }
            var (l, t, r, b) = gradient.FocusRect;
            var (l1, t1, r1, b1) = gradient.TileRect;
            if (gradient.Path == "circle")
            {
                // Circles that shrink from the one through the corners of the tile rectangle to the middle of the focus.
                var (cx, cy, fx, fy) = ((l1 + 1 - r1) / 2 * Width, (t1 + 1 - b1) / 2 * Height, (l + 1 - r) / 2 * Width, (t + 1 - b) / 2 * Height);
                var (tw, th) = ((1 - r1 - l1) * Width, (1 - b1 - t1) * Height);
                var radius = Math.Max(1e-12, Math.Sqrt(tw * tw + th * th) / 2);
                var (ex, ey, qx, qy) = (place.U * Width - fx, place.V * Height - fy, cx - fx, cy - fy);
                var (square, both, own) = (qx * qx + qy * qy - radius * radius, ex * qx + ey * qy, ex * ex + ey * ey);
                return square > -1e-12 ? Math.Sqrt(own) / radius : (both - Math.Sqrt(Math.Max(0, both * both - square * own))) / square;
            }
            // Rectangles that shrink from the tile rectangle to the focus.
            static double Out(double at, double focus, double tile) => at >= focus ? 0 : focus - tile < 1e-9 ? 1 : (focus - at) / (focus - tile);
            return Math.Max(Math.Max(Out(place.U, l, l1), Out(1 - place.U, r, r1)), Math.Max(Out(place.V, t, t1), Out(1 - place.V, b, b1)));
        }
    }

    /// <summary>A flat face of a body: its corners in order, the light it catches and what covers it.</summary>
    readonly record struct LitFace(IReadOnlyList<(double X, double Y, double Z)> Corners, Shine Light, Skin Skin);

    /// <summary>
    /// The light on columns, bars, areas, lines and walls: 0.394 of their color and 0.75 times the cosine between the normal and
    /// the light, which comes from the right, above and before the box, whatever its turn: fronts get 1.005, tops 0.755, right
    /// sides 0.646, left sides and bottoms 0.394. In perspective it moves to the side the viewer stands on, right or left, before
    /// or behind. White is added where a face throws the light to the viewer: 0.24 times the 36th power of the cosine
    /// between its normal and the direction halfway between light and viewer (measured in Excel on boxes, cylinders and
    /// pyramids from 45 sides, half of them within 1 of 255: xlsx/print/c-light).
    /// </summary>
    static Shine BodyLight(Projection3D projection, (double X, double Y, double Z) at, (double X, double Y, double Z) normal)
    {
        var length = Math.Sqrt(normal.X * normal.X + normal.Y * normal.Y + normal.Z * normal.Z);
        if (length < 1e-12)
            return new Shine(1, 0);
        var n = (X: normal.X / length, Y: normal.Y / length, Z: normal.Z / length);
        var (lamp, viewer) = (projection.Lamp, projection.Eyeward(at.X, at.Y, at.Z));
        var facing = n.X * lamp.X + n.Y * lamp.Y + n.Z * lamp.Z;
        if (facing <= 0)
            return new Shine(Ambient, 0);
        var half = (X: viewer.X + lamp.X, Y: viewer.Y + lamp.Y, Z: viewer.Z + lamp.Z);
        var size = Math.Sqrt(half.X * half.X + half.Y * half.Y + half.Z * half.Z);
        var cosine = size < 1e-9 ? 0 : (n.X * half.X + n.Y * half.Y + n.Z * half.Z) / size;
        return new Shine(Ambient + 0.75 * facing, cosine <= 0 ? 0 : 0.24 * Math.Pow(cosine, 36));
    }

    /// <summary>A flat face lit and covered with its body's fill; without a line of its own it strokes its edge so that faces meet without seams.</summary>
    string Facet(Projection3D projection, LitFace face, Outline? outline)
    {
        var at = face.Corners.Select(p => projection.Map(p.X, p.Y, p.Z)).ToList();
        var line = outline is { Visible: true } ? paint.Stroke(outline, 0, 0, defs) : null;
        return Covered(at, face, line);
    }

    /// <summary>
    /// A face whose corners lie at <paramref name="at"/> on the chart, in its fill and light. Of faces that follow each other
    /// around a body each is painted as <paramref name="shape"/>, with those that cover it again, instead of stroking its edge.
    /// </summary>
    string Covered(IReadOnlyList<(double X, double Y)> at, LitFace face, string? line, IReadOnlyList<(double X, double Y)>? shape = null)
    {
        var d = PathOf(shape ?? at);
        string Plain(RgbColor color) => $"<path d=\"{d}\"{paint.Fill(new SolidFill(color), 0, 0, defs)}{line ?? (shape == null ? Seam(color) : "")}/>";
        var fill = face.Light.On(face.Skin.Fill);
        if (fill is SolidFill solid)
            return Plain(solid.Color);
        if (fill is not GradientFill gradient)
        {
            // Patterns and pictures lie on the whole chart.
            var covered = $"<path d=\"{d}\"{paint.Fill(fill, width * PxPerPt, height * PxPerPt, defs)}{line}/>";
            if (face.Light.Shade < 1 && fill is not (PatternFill or NoFill))
                covered += $"<path d=\"{d}\" fill=\"#000\" fill-opacity=\"{Units.Css4(1 - face.Light.Shade)}\"/>";
            return covered;
        }
        var places = face.Corners.Select(face.Skin.Place).ToList();
        IReadOnlyList<double> along;
        IReadOnlyList<GradientStop> stops = gradient.Stops;
        if (gradient.Angle != null)
            along = [.. places.Select(p => face.Skin.Along(gradient, p))];
        else if (OnLine(places) is var (from, to, shares))
        {
            // The side of a gradient around a point: its colors along the line of the fill the face stands on.
            along = shares;
            stops = [.. Enumerable.Range(0, 17).Select(k => k / 16.0)
                .Select(s => new GradientStop(s, GradientColor(gradient.Stops, face.Skin.Along(gradient, (from.U + (to.U - from.U) * s, from.V + (to.V - from.V) * s)))))];
        }
        else
            return Laid(at, places, gradient, line, shape ?? at);
        if (Run(at, along) is not var (start, end))
            return Plain(GradientColor([.. stops], along.Average()));
        var id = paint.NewId("skin");
        defs.Append($"<linearGradient id=\"{id}\" gradientUnits=\"userSpaceOnUse\" x1=\"{Px(start.X)}\" y1=\"{Px(start.Y)}\" x2=\"{Px(end.X)}\" y2=\"{Px(end.Y)}\">{Stops(stops)}</linearGradient>");
        return $"<path d=\"{d}\" fill=\"url(#{id})\"{line ?? (shape == null ? $" stroke=\"url(#{id})\" stroke-width=\"0.5\" stroke-linejoin=\"round\"" : "")}/>";
    }

    static string PathOf(IEnumerable<(double X, double Y)> points) => string.Concat(points.Select((p, i) => (i == 0 ? "M" : "L") + XY(p))) + "Z";

    static string Seam(RgbColor color) =>
        $" stroke=\"{color.ToHex()}\" stroke-width=\"0.5\" stroke-linejoin=\"round\"" + (color.A < 0.999 ? $" stroke-opacity=\"{Units.Css4(color.A)}\"" : "");

    static string Stops(IEnumerable<GradientStop> stops) => string.Concat(stops.Select(s =>
        $"<stop offset=\"{Units.Css4(Math.Clamp(s.Position, 0, 1))}\" stop-color=\"{s.Color.ToHex()}\"{(s.Color.A < 0.999 ? $" stop-opacity=\"{Units.Css4(s.Color.A)}\"" : "")}/>"));

    /// <summary>The ends of the line places of a fill lie on, and how far along it each lies; null where they enclose a piece of the fill.</summary>
    static ((double U, double V) From, (double U, double V) To, IReadOnlyList<double> Shares)? OnLine(IReadOnlyList<(double U, double V)> places)
    {
        static double Apart((double U, double V) a, (double U, double V) b) => (a.U - b.U) * (a.U - b.U) + (a.V - b.V) * (a.V - b.V);
        var from = places.MaxBy(p => Apart(p, places[0]));
        var to = places.MaxBy(p => Apart(p, from));
        var length = Apart(from, to);
        if (length < 1e-12)
            return (from, to, [.. places.Select(_ => 0.0)]);
        if (places.Any(p => Math.Abs((p.U - from.U) * (to.V - from.V) - (p.V - from.V) * (to.U - from.U)) > 1e-4 * length))
            return null;
        return (from, to, [.. places.Select(p => ((p.U - from.U) * (to.U - from.U) + (p.V - from.V) * (to.V - from.V)) / length)]);
    }

    /// <summary>
    /// Where a number that changes evenly over a face is 0 and where it is 1 along the way it changes most, from the
    /// numbers at the face's corners (the nearest even change to them); null where it is the same everywhere.
    /// </summary>
    static ((double X, double Y) From, (double X, double Y) To)? Run(IReadOnlyList<(double X, double Y)> at, IReadOnlyList<double> numbers)
    {
        var (mx, my, mean) = (at.Average(p => p.X), at.Average(p => p.Y), numbers.Average());
        double xx = 0, xy = 0, yy = 0, xn = 0, yn = 0;
        for (var i = 0; i < at.Count; i++)
        {
            var (x, y, n) = (at[i].X - mx, at[i].Y - my, numbers[i] - mean);
            (xx, xy, yy, xn, yn) = (xx + x * x, xy + x * y, yy + y * y, xn + x * n, yn + y * n);
        }
        var det = xx * yy - xy * xy;
        double ax, ay;
        if (det > 1e-9 * Math.Max(1e-12, (xx + yy) * (xx + yy)))
            (ax, ay) = ((xn * yy - yn * xy) / det, (yn * xx - xn * xy) / det);
        else
        {
            // Seen edge on: along the edge.
            var all = xx + yy;
            if (all < 1e-9)
                return null;
            var (ux, uy) = xx >= yy ? (1.0, xy / Math.Max(1e-12, xx)) : (xy / Math.Max(1e-12, yy), 1.0);
            var size = Math.Sqrt(ux * ux + uy * uy);
            (ux, uy) = (ux / size, uy / size);
            var change = (xn * ux + yn * uy) / all;
            (ax, ay) = (change * ux, change * uy);
        }
        var steep = ax * ax + ay * ay;
        if (steep < 1e-12)
            return null;
        var from = (X: mx - mean * ax / steep, Y: my - mean * ay / steep);
        return (from, (from.X + ax / steep, from.Y + ay / steep));
    }

    /// <summary>A face with a gradient around a point: the fill's box in its own coordinates, taken to the face's place on the chart.</summary>
    string Laid(IReadOnlyList<(double X, double Y)> at, IReadOnlyList<(double U, double V)> places, GradientFill gradient, string? line, IReadOnlyList<(double X, double Y)> shape)
    {
        // The even map from the box to the chart that is nearest to the corners.
        var (mu, mv, mx, my) = (places.Average(p => p.U), places.Average(p => p.V), at.Average(p => p.X), at.Average(p => p.Y));
        double uu = 0, uv = 0, vv = 0, ux = 0, vx = 0, uy = 0, vy = 0;
        for (var i = 0; i < at.Count; i++)
        {
            var (u, v, x, y) = (places[i].U - mu, places[i].V - mv, at[i].X - mx, at[i].Y - my);
            (uu, uv, vv, ux, vx, uy, vy) = (uu + u * u, uv + u * v, vv + v * v, ux + u * x, vx + v * x, uy + u * y, vy + v * y);
        }
        var det = uu * vv - uv * uv;
        var (across, down) = ((X: (ux * vv - vx * uv) / det, Y: (uy * vv - vy * uv) / det), (X: (vx * uu - ux * uv) / det, Y: (vy * uu - uy * uv) / det));
        var (w, h) = (Math.Sqrt(across.X * across.X + across.Y * across.Y), Math.Sqrt(down.X * down.X + down.Y * down.Y));
        var area = across.X * down.Y - across.Y * down.X;
        if (w < 1e-6 || h < 1e-6 || Math.Abs(area) < 1e-6)
            return "";
        var (left, top) = (mx - across.X * mu - down.X * mv, my - across.Y * mu - down.Y * mv);
        // The corners in the box's coordinates, so that the face keeps its outline where the map is not even.
        var path = string.Concat(shape.Select((p, i) =>
        {
            var (x, y) = (p.X - left, p.Y - top);
            return $"{(i == 0 ? "M" : "L")}{Px((x * down.Y - y * down.X) / area * w)} {Px((y * across.X - x * across.Y) / area * h)}";
        })) + "Z";
        var laid = $"<g transform=\"matrix({Units.Css4(across.X / w)} {Units.Css4(across.Y / w)} {Units.Css4(down.X / h)} {Units.Css4(down.Y / h)} {Px(left)} {Px(top)})\">"
            + $"<path d=\"{path}\"{paint.Fill(gradient, w * PxPerPt, h * PxPerPt, defs)}/></g>";
        return line == null ? laid : laid + $"<path d=\"{PathOf(shape)}\" fill=\"none\"{line}/>";
    }
}
