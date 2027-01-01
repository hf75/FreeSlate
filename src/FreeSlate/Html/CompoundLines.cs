using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Rendering;

namespace FreeSlate.Html;

/// <summary>
/// Compound outlines (a:ln/@cmpd, catalog: line.compound): parallel strokes within the line width, measured in
/// PowerPoint: dbl 1/3 line, 1/3 gap, 1/3 line; thinThick 1/5, 1/5, 3/5 with the thin line outside (left of the
/// path direction, which is outside for clockwise shapes); thickThin the reverse; tri 1/6, 1/6, 2/6, 1/6, 1/6.
/// The path is flattened and offset, so open and closed paths work alike.
/// </summary>
public static class CompoundLines
{
    /// <summary>Center offset (towards the outside) and width of each stroke, in line widths.</summary>
    public static (double Offset, double Width)[]? Parts(string compound) => compound switch
    {
        "dbl" => [(-1.0 / 3, 1.0 / 3), (1.0 / 3, 1.0 / 3)],
        "thinThick" => [(0.4, 0.2), (-0.2, 0.6)],
        "thickThin" => [(0.2, 0.6), (-0.4, 0.2)],
        "tri" => [(5.0 / 12, 1.0 / 6), (0, 1.0 / 3), (-5.0 / 12, 1.0 / 6)],
        _ => null,
    };

    /// <summary>
    /// The strokes as shape paths, each with an outline of its own width and a single line; <paramref name="stroke"/>
    /// gives the paint attributes of such an outline in HTML.
    /// </summary>
    public static List<SceneItem> Strokes(EvaluatedPath path, Outline outline, Func<Outline, string> stroke)
    {
        var parts = Parts(outline.Compound);
        if (parts == null)
            return [];
        var width = Math.Max(Units.ToPx(outline.WidthEmu), 0.5);
        var figures = Flatten(path.Segments);
        var items = new List<SceneItem>();
        foreach (var (offset, share) in parts)
        {
            var d = new StringBuilder();
            foreach (var (points, closed) in figures)
            {
                var shifted = Offset(points, closed, offset * width);
                if (shifted.Count < 2) continue;
                d.Append($"M{Units.Css(shifted[0].X)} {Units.Css(shifted[0].Y)}");
                for (var i = 1; i < shifted.Count; i++)
                    d.Append($"L{Units.Css(shifted[i].X)} {Units.Css(shifted[i].Y)}");
                if (closed) d.Append('Z');
            }
            if (d.Length > 0)
            {
                var part = PartOutline(outline, width, share);
                items.Add(new ShapePathItem(d.ToString(), Fill.None, part, $" fill=\"none\"{stroke(part)}"));
            }
        }
        return items;
    }

    /// <summary>
    /// Compound strokes for glyph outlines (each entry one glyph's closed contours in pixels, outer contours and inner
    /// holes oriented oppositely): parallel strokes offset consistently away from or into the ink regardless of TrueType
    /// (CW outer) vs CFF (CCW outer) winding, with dash patterns scaled to the total line width so parallel strokes stay
    /// in phase.
    /// </summary>
    public static List<SceneItem> ContourStrokes(IEnumerable<List<List<(double X, double Y)>>> glyphs, Outline outline, Func<Outline, string> stroke)
    {
        var parts = Parts(outline.Compound);
        if (parts == null)
            return [];
        var glyphList = glyphs as IList<List<List<(double X, double Y)>>> ?? glyphs.ToList();
        if (glyphList.Count == 0)
            return [];
        var width = Math.Max(Units.ToPx(outline.WidthEmu), 0.5);
        var items = new List<SceneItem>();
        foreach (var (offset, share) in parts)
        {
            var d = new StringBuilder();
            foreach (var contours in glyphList)
            {
                if (contours.Count == 0)
                    continue;
                var turn = SignedArea(contours.MaxBy(c => Math.Abs(SignedArea(c)))!) >= 0 ? 1.0 : -1.0;
                foreach (var contour in contours)
                {
                    var shifted = Offset(contour, closed: true, offset * width * turn);
                    if (shifted.Count < 3)
                        continue;
                    d.Append($"M{Units.Css(shifted[0].X)} {Units.Css(shifted[0].Y)}");
                    for (var i = 1; i < shifted.Count; i++)
                        d.Append($"L{Units.Css(shifted[i].X)} {Units.Css(shifted[i].Y)}");
                    d.Append('Z');
                }
            }
            if (d.Length > 0)
            {
                var part = PartOutline(outline, width, share);
                items.Add(new ShapePathItem(d.ToString(), Fill.None, part, $" fill=\"none\"{stroke(part)}"));
            }
        }
        return items;
    }

    static Outline PartOutline(Outline outline, double totalWidthPx, double share)
    {
        var partWidth = Math.Max(share * totalWidthPx, 0.25);
        var part = outline with { WidthEmu = partWidth * Units.EmuPerPixel, Compound = "sng" };
        if (Dashes.Pattern(outline) is { Length: > 0 } pattern)
            part = part with { Dash = "custom", CustomDash = pattern.Select(v => v * totalWidthPx / partWidth).ToList() };
        return part;
    }

    static double SignedArea(List<(double X, double Y)> points)
    {
        var sum = 0.0;
        for (var i = 0; i < points.Count; i++)
        {
            var (a, b) = (points[i], points[(i + 1) % points.Count]);
            sum += a.X * b.Y - b.X * a.Y;
        }
        return sum / 2;
    }

    /// <summary>The path as polylines (figures), curves and arcs sampled every pixel or so.</summary>
    public static List<(List<(double X, double Y)> Points, bool Closed)> Flatten(List<PathSegment> segments)
    {
        var figures = new List<(List<(double X, double Y)>, bool)>();
        List<(double X, double Y)>? current = null;
        (double X, double Y) position = (0, 0), start = (0, 0);
        foreach (var s in segments)
        {
            var v = s.Values;
            switch (s.Command)
            {
                case 'M':
                    if (current is { Count: > 1 }) figures.Add((current, false));
                    position = start = (v[0], v[1]);
                    current = [position];
                    break;
                case 'L':
                    current ??= [position];
                    position = (v[0], v[1]);
                    current.Add(position);
                    break;
                case 'Q':
                {
                    current ??= [position];
                    var (p0, p1, p2) = (position, (v[0], v[1]), (v[2], v[3]));
                    var n = Steps(Distance(p0, p1) + Distance(p1, p2));
                    for (var i = 1; i <= n; i++)
                    {
                        var t = (double)i / n;
                        var u = 1 - t;
                        current.Add((u * u * p0.X + 2 * u * t * p1.Item1 + t * t * p2.Item1, u * u * p0.Y + 2 * u * t * p1.Item2 + t * t * p2.Item2));
                    }
                    position = p2;
                    break;
                }
                case 'C':
                {
                    current ??= [position];
                    var (p0, p1, p2, p3) = (position, (v[0], v[1]), (v[2], v[3]), (v[4], v[5]));
                    var n = Steps(Distance(p0, p1) + Distance(p1, p2) + Distance(p2, p3));
                    for (var i = 1; i <= n; i++)
                    {
                        var t = (double)i / n;
                        var u = 1 - t;
                        current.Add((
                            u * u * u * p0.X + 3 * u * u * t * p1.Item1 + 3 * u * t * t * p2.Item1 + t * t * t * p3.Item1,
                            u * u * u * p0.Y + 3 * u * u * t * p1.Item2 + 3 * u * t * t * p2.Item2 + t * t * t * p3.Item2));
                    }
                    position = p3;
                    break;
                }
                case 'A':
                    current ??= [position];
                    foreach (var p in Arc(position, v[0], v[1], v[2], v[3] != 0, v[4] != 0, (v[5], v[6])))
                        current.Add(p);
                    position = (v[5], v[6]);
                    break;
                case 'Z':
                    if (current is { Count: > 1 }) figures.Add((current, true));
                    current = null;
                    position = start;
                    break;
            }
        }
        if (current is { Count: > 1 }) figures.Add((current, false));
        return figures;
    }

    static int Steps(double length) => Math.Clamp((int)Math.Ceiling(length / 1.5), 4, 256);

    static double Distance((double X, double Y) a, (double X, double Y) b) => Math.Sqrt((a.X - b.X) * (a.X - b.X) + (a.Y - b.Y) * (a.Y - b.Y));

    /// <summary>Samples an SVG elliptical arc (endpoint parameterization, rotation in degrees).</summary>
    static IEnumerable<(double X, double Y)> Arc((double X, double Y) from, double rx, double ry, double rotation, bool large, bool sweep, (double X, double Y) to)
    {
        rx = Math.Abs(rx);
        ry = Math.Abs(ry);
        if (rx < 1e-9 || ry < 1e-9 || from == to)
        {
            yield return to;
            yield break;
        }
        var phi = rotation * Math.PI / 180;
        var (sin, cos) = Math.SinCos(phi);
        var dx = (from.X - to.X) / 2;
        var dy = (from.Y - to.Y) / 2;
        var x1 = cos * dx + sin * dy;
        var y1 = -sin * dx + cos * dy;
        var lambda = x1 * x1 / (rx * rx) + y1 * y1 / (ry * ry);
        if (lambda > 1) { rx *= Math.Sqrt(lambda); ry *= Math.Sqrt(lambda); }
        var num = rx * rx * ry * ry - rx * rx * y1 * y1 - ry * ry * x1 * x1;
        var den = rx * rx * y1 * y1 + ry * ry * x1 * x1;
        var factor = (large == sweep ? -1 : 1) * Math.Sqrt(Math.Max(0, num / Math.Max(den, 1e-12)));
        var cx1 = factor * rx * y1 / ry;
        var cy1 = -factor * ry * x1 / rx;
        var cx = cos * cx1 - sin * cy1 + (from.X + to.X) / 2;
        var cy = sin * cx1 + cos * cy1 + (from.Y + to.Y) / 2;
        var theta = Math.Atan2((y1 - cy1) / ry, (x1 - cx1) / rx);
        var end = Math.Atan2((-y1 - cy1) / ry, (-x1 - cx1) / rx);
        var delta = end - theta;
        if (sweep && delta < 0) delta += 2 * Math.PI;
        if (!sweep && delta > 0) delta -= 2 * Math.PI;
        var n = Steps(Math.Abs(delta) * Math.Max(rx, ry));
        for (var i = 1; i <= n; i++)
        {
            var a = theta + delta * i / n;
            var (s, c) = Math.SinCos(a);
            yield return (cos * rx * c - sin * ry * s + cx, sin * rx * c + cos * ry * s + cy);
        }
    }

    /// <summary>
    /// A closed path moved outwards by a distance, out of what it encloses and into its holes, with mitered corners and its curves as
    /// polylines: where a picture's border lies. It begins where PowerPoint begins the dashes of one: where the path does, if
    /// it begins with a line, else behind its first curve.
    /// </summary>
    public static EvaluatedPath Outset(EvaluatedPath path, double distance)
    {
        var figures = Flatten(path.Segments).Where(f => f is { Closed: true, Points.Count: > 2 }).Select(f => f.Points).ToList();
        var curved = path.Segments.Count > 1 && path.Segments[1].Command != 'L';
        var segments = new List<PathSegment>();
        foreach (var figure in figures)
        {
            // Inside how many of the others it lies says which of its sides is outside.
            var hole = figures.Count(other => other != figure && Inside(other, figure[0])) % 2 == 1;
            var shifted = Offset(figure, closed: true, distance * (SignedArea(figure) >= 0 != hole ? 1 : -1), sharpest: 0.03, notches: true);
            if (shifted.Count < 3)
                continue;
            var from = curved && path.Segments[1].End is { } end ? end : figure[0];
            var first = shifted.MinBy(p => Distance(p, from));
            shifted = WithoutLoops(shifted, figure, distance);
            if (shifted.Count < 3)
                continue;
            var start = Enumerable.Range(0, shifted.Count).MinBy(i => Distance(shifted[i], first));
            shifted = [.. shifted.Skip(start), .. shifted.Take(start)];
            segments.AddRange(shifted.Select((p, i) => new PathSegment(i == 0 ? 'M' : 'L', [p.X, p.Y])));
            segments.Add(new PathSegment('Z', []));
        }
        return path with { Segments = segments };
    }

    /// <summary>
    /// A closed polyline moved off a figure, without the loops it makes in notches it does not fit into: cut where it crosses itself, those
    /// of its stretches stay that are as far from the figure as it was moved.
    /// </summary>
    static List<(double X, double Y)> WithoutLoops(List<(double X, double Y)> points, List<(double X, double Y)> figure, double distance)
    {
        var n = points.Count;
        (double X, double Y) At(int i) => points[i % n];
        double Left(int i) => Math.Min(At(i).X, At(i + 1).X);
        double Right(int i) => Math.Max(At(i).X, At(i + 1).X);
        var order = Enumerable.Range(0, n).OrderBy(Left).ToArray();
        var cuts = new List<(int Side, double Along, (double X, double Y) Point)>();
        for (var k = 0; k < n; k++)
        {
            var i = order[k];
            for (var l = k + 1; l < n && Left(order[l]) <= Right(i); l++)
            {
                var j = order[l];
                if ((i + 1) % n == j || (j + 1) % n == i || Crossing(At(i), At(i + 1), At(j), At(j + 1)) is not var (along, other, point))
                    continue;
                cuts.Add((i, along, point));
                cuts.Add((j, other, point));
            }
        }
        if (cuts.Count == 0)
            return points;
        cuts = [.. cuts.OrderBy(c => c.Side).ThenBy(c => c.Along)];
        var result = new List<(double X, double Y)>(n);
        for (var k = 0; k < cuts.Count; k++)
        {
            var (from, to) = (cuts[k], cuts[(k + 1) % cuts.Count]);
            var sides = to.Side - from.Side + (k + 1 == cuts.Count ? n : 0);
            List<(double X, double Y)> stretch = [from.Point, .. Enumerable.Range(1, sides).Select(i => At(from.Side + i))];
            if (Away(Middle([.. stretch, to.Point]), figure) > Math.Abs(distance) * 0.98)
                result.AddRange(stretch);
        }
        return result;
    }

    /// <summary>The point half the way along a polyline.</summary>
    static (double X, double Y) Middle(List<(double X, double Y)> points)
    {
        var left = points.Skip(1).Zip(points, Distance).Sum() / 2;
        for (var i = 1; i < points.Count; i++)
        {
            var side = Distance(points[i - 1], points[i]);
            if (side > 0 && side >= left)
                return (points[i - 1].X + (points[i].X - points[i - 1].X) * left / side, points[i - 1].Y + (points[i].Y - points[i - 1].Y) * left / side);
            left -= side;
        }
        return points[^1];
    }

    /// <summary>How far a point is from the sides of a figure.</summary>
    static double Away((double X, double Y) point, List<(double X, double Y)> figure)
    {
        var nearest = double.MaxValue;
        for (var i = 0; i < figure.Count; i++)
        {
            var (a, b) = (figure[i], figure[(i + 1) % figure.Count]);
            var (x, y) = (b.X - a.X, b.Y - a.Y);
            var square = x * x + y * y;
            var along = square > 0 ? Math.Clamp(((point.X - a.X) * x + (point.Y - a.Y) * y) / square, 0, 1) : 0;
            nearest = Math.Min(nearest, Distance(point, (a.X + x * along, a.Y + y * along)));
        }
        return nearest;
    }

    /// <summary>Where two lines cross: how far along each, as a share of it, and the point.</summary>
    static (double Along, double Other, (double X, double Y) Point)? Crossing((double X, double Y) a, (double X, double Y) b, (double X, double Y) c, (double X, double Y) d)
    {
        var (ux, uy, vx, vy) = (b.X - a.X, b.Y - a.Y, d.X - c.X, d.Y - c.Y);
        var cross = ux * vy - uy * vx;
        if (Math.Abs(cross) < 1e-12)
            return null;
        var (s, t) = (((c.X - a.X) * vy - (c.Y - a.Y) * vx) / cross, ((c.X - a.X) * uy - (c.Y - a.Y) * ux) / cross);
        return s is >= 0 and <= 1 && t is >= 0 and <= 1 ? (s, t, (a.X + ux * s, a.Y + uy * s)) : null;
    }

    static bool Inside(List<(double X, double Y)> polygon, (double X, double Y) point)
    {
        var inside = false;
        for (int i = 0, j = polygon.Count - 1; i < polygon.Count; j = i++)
        {
            var (a, b) = (polygon[i], polygon[j]);
            if (a.Y > point.Y != b.Y > point.Y && point.X < (b.X - a.X) * (point.Y - a.Y) / (b.Y - a.Y) + a.X)
                inside = !inside;
        }
        return inside;
    }

    /// <summary>Offsets a polyline by <paramref name="distance"/> to the left of its direction, with mitered corners.</summary>
    /// <param name="sharpest">How pointed a corner may be before its miter is cut short: 1 minus the cosine of its angle.</param>
    /// <param name="notches">Whether both sides of a notch go on to their ends, past each other (see <see cref="WithoutLoops"/>).</param>
    public static List<(double X, double Y)> Offset(List<(double X, double Y)> points, bool closed, double distance, double sharpest = 0.25, bool notches = false)
    {
        // Drop repeated points; normals of zero-length segments are undefined.
        var p = new List<(double X, double Y)>();
        foreach (var point in points)
        {
            if (p.Count == 0 || Distance(p[^1], point) > 1e-6) p.Add(point);
        }
        if (closed && p.Count > 2 && Distance(p[0], p[^1]) < 1e-6) p.RemoveAt(p.Count - 1);
        if (p.Count < 2 || Math.Abs(distance) < 1e-9)
            return p;

        (double X, double Y) Normal(int i)
        {
            var a = p[i];
            var b = p[(i + 1) % p.Count];
            var length = Distance(a, b);
            return ((b.Y - a.Y) / length, -(b.X - a.X) / length);
        }

        var result = new List<(double X, double Y)>(p.Count);
        var segments = closed ? p.Count : p.Count - 1;
        for (var i = 0; i < p.Count; i++)
        {
            (double X, double Y) n;
            if (!closed && i == 0) n = Normal(0);
            else if (!closed && i == p.Count - 1) n = Normal(segments - 1);
            else
            {
                var n1 = Normal((i - 1 + segments) % segments);
                var n2 = Normal(i % segments);
                var dot = n1.X * n2.X + n1.Y * n2.Y;
                // The normals of a side and the next lean against the way where the corner is a notch: the way is the normal turned.
                if (notches && dot < 0.9 && ((n2.X - n1.X) * -n1.Y + (n2.Y - n1.Y) * n1.X) * distance < 0)
                {
                    result.Add((p[i].X + n1.X * distance, p[i].Y + n1.Y * distance));
                    result.Add((p[i].X + n2.X * distance, p[i].Y + n2.Y * distance));
                    continue;
                }
                var scale = 1 / Math.Max(sharpest, 1 + dot);   // miter, limited for very sharp corners
                n = ((n1.X + n2.X) * scale, (n1.Y + n2.Y) * scale);
            }
            result.Add((p[i].X + n.X * distance, p[i].Y + n.Y * distance));
        }
        return result;
    }
}
