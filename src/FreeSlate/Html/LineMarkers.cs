using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Rendering;

namespace FreeSlate.Html;

/// <summary>
/// The ends of lines whose files say the outline and the width of each, as LibreOffice draws them (measured with its version 26.8, eighteen lines and six paths): however wide
/// the line is, the marker is as wide as it says; its middle line leads from the line's end, of one centred there from half its length beyond, to the place of the line as far in
/// as the marker reaches; and the line begins a fifteenth of the marker's width before that, so that it is gone where both reach further than it is long. An outline within the
/// outline of a marker is a hole, whichever way round it goes.
/// </summary>
static class LineMarkers
{
    /// <summary>Draws the markers at the ends of a path and shortens it beneath them.</summary>
    public static IEnumerable<SceneItem> Apply(Outline outline, LineMarker? head, LineMarker? tail, List<PathSegment> segments, string fill)
    {
        var from = head != null ? At(segments, Reach(head), fromEnd: false) : null;
        var to = tail != null ? At(segments, Reach(tail), fromEnd: true) : null;
        var items = new List<SceneItem>();
        foreach (var (marker, end, at) in new[] { (head, segments[0].End, from), (tail, segments[^1].End, to) })
        {
            if (marker != null && end is { } tip && at is { } place && Drawn(marker, tip, place.Point) is { Length: > 0 } drawn)
                items.Add(new ShapePathItem(drawn, outline.Fill, null, drawn.LastIndexOf('M') > 0 ? fill + " fill-rule=\"evenodd\"" : fill));
        }
        var start = head != null ? At(segments, Math.Max(0, Reach(head) - Units.ToPx(head.Width) / 15), fromEnd: false) : null;
        var stop = tail != null ? At(segments, Math.Max(0, Reach(tail) - Units.ToPx(tail.Width) / 15), fromEnd: true) : null;
        var ((first, firstPart), (last, lastPart)) = ((start?.Leg ?? 1, start?.Part ?? 0), (stop?.Leg ?? segments.Count - 1, stop?.Part ?? 1));
        if (first > last || first == last && firstPart >= lastPart)
        {
            segments.RemoveRange(1, segments.Count - 1);
            return items;
        }
        // The end first: what is cut off at the beginning moves the others.
        if (stop != null)
        {
            var part = first == last ? (lastPart - firstPart) / (1 - firstPart) : lastPart;
            segments.RemoveRange(last + 1, segments.Count - last - 1);
            if (first == last && start != null)
                segments[last] = Cut(segments[last], segments[last - 1].End!.Value, firstPart, keepsEnd: true);
            segments[last] = Cut(segments[last], first == last && start is { } begins ? begins.Point : segments[last - 1].End!.Value, part, keepsEnd: false);
        }
        else if (start != null)
            segments[first] = Cut(segments[first], segments[first - 1].End!.Value, firstPart, keepsEnd: true);
        if (start is { } moved)
        {
            if (stop != null && first < last)
                segments[first] = Cut(segments[first], segments[first - 1].End!.Value, firstPart, keepsEnd: true);
            segments.RemoveRange(1, first - 1);
            segments[0] = new PathSegment('M', [moved.Point.X, moved.Point.Y]);
        }
        return items;
    }

    /// <summary>How far a marker reaches along its line, in pixels.</summary>
    static double Reach(LineMarker marker) => Units.ToPx(marker.Width) * (marker.Centered ? marker.Length / 2 : marker.Length);

    /// <summary>The marker's outline where its middle leads from the line's end to a place on the line.</summary>
    static string Drawn(LineMarker marker, (double X, double Y) end, (double X, double Y) toward)
    {
        var (dx, dy) = (toward.X - end.X, toward.Y - end.Y);
        if (Math.Sqrt(dx * dx + dy * dy) is not (> 1e-9 and var length))
            return "";
        (dx, dy) = (dx / length, dy / length);
        var width = Units.ToPx(marker.Width);
        var (x, y) = marker.Centered ? (end.X - dx * width * marker.Length / 2, end.Y - dy * width * marker.Length / 2) : end;
        return LineMarker.Mapped(marker.Path, (mx, my) => (x + (mx * dy + my * dx) * width, y + (my * dy - mx * dx) * width), Units.Css);
    }

    const int Steps = 64;

    /// <summary>The place so far along a line from one of its ends, the leg that lies in and which part of it is before it; the other end where the line is shorter.</summary>
    static ((double X, double Y) Point, int Leg, double Part)? At(List<PathSegment> segments, double way, bool fromEnd)
    {
        ((double X, double Y) Point, int Leg, double Part)? reached = null;
        for (var k = 1; k < segments.Count; k++)
        {
            var leg = fromEnd ? segments.Count - k : k;
            if (segments[leg].Command == 'M' || segments[leg - 1].End is not { } from || segments[leg].End == null)
                continue;
            var steps = segments[leg].Command == 'L' ? 1 : Steps;
            for (var i = 0; i < steps; i++)
            {
                var (one, other) = fromEnd ? (1 - (double)i / steps, 1 - (i + 1.0) / steps) : ((double)i / steps, (i + 1.0) / steps);
                var (a, b) = (On(segments[leg], from, one), On(segments[leg], from, other));
                var length = Math.Sqrt((b.X - a.X) * (b.X - a.X) + (b.Y - a.Y) * (b.Y - a.Y));
                if (length >= way && length > 0)
                    return ((a.X + (b.X - a.X) * way / length, a.Y + (b.Y - a.Y) * way / length), leg, one + (other - one) * way / length);
                way -= length;
                reached = (b, leg, other);
            }
        }
        return reached;
    }

    /// <summary>The place on a leg after a part of its parameter.</summary>
    static (double X, double Y) On(PathSegment leg, (double X, double Y) from, double part)
    {
        var (v, rest) = (leg.Values, 1 - part);
        switch (leg.Command)
        {
            case 'C':
                var (a, b, c, d) = (rest * rest * rest, 3 * rest * rest * part, 3 * rest * part * part, part * part * part);
                return (a * from.X + b * v[0] + c * v[2] + d * v[4], a * from.Y + b * v[1] + c * v[3] + d * v[5]);
            case 'Q':
                return (rest * rest * from.X + 2 * rest * part * v[0] + part * part * v[2], rest * rest * from.Y + 2 * rest * part * v[1] + part * part * v[3]);
            case 'A' when LineEnds.Ellipse(from, leg) is { } e:
                var angle = LineEnds.Angle(e, from) + Sweep(e, from, leg.End!.Value) * part;
                return (e.Cx + e.Rx * Math.Cos(angle), e.Cy + e.Ry * Math.Sin(angle));
            default:
                return (from.X + (v[^2] - from.X) * part, from.Y + (v[^1] - from.Y) * part);
        }
    }

    /// <summary>The angle an arc goes through, against the clock where it is negative.</summary>
    static double Sweep((double Cx, double Cy, double Rx, double Ry, double Turn) e, (double X, double Y) from, (double X, double Y) to)
    {
        var angle = (LineEnds.Angle(e, to) - LineEnds.Angle(e, from)) * e.Turn % (2 * Math.PI);
        return (angle <= 0 ? angle + 2 * Math.PI : angle) * e.Turn;
    }

    /// <summary>What of a leg lies before a part of it, or behind that.</summary>
    static PathSegment Cut(PathSegment leg, (double X, double Y) from, double part, bool keepsEnd)
    {
        var v = leg.Values;
        var (x, y) = On(leg, from, part);
        static double Mix(double a, double b, double t) => a + (b - a) * t;
        switch (leg.Command)
        {
            case 'C':
                var (p01, p12, p23) = ((X: Mix(from.X, v[0], part), Y: Mix(from.Y, v[1], part)), (X: Mix(v[0], v[2], part), Y: Mix(v[1], v[3], part)), (X: Mix(v[2], v[4], part), Y: Mix(v[3], v[5], part)));
                var (p012, p123) = ((X: Mix(p01.X, p12.X, part), Y: Mix(p01.Y, p12.Y, part)), (X: Mix(p12.X, p23.X, part), Y: Mix(p12.Y, p23.Y, part)));
                return new PathSegment('C', keepsEnd ? [p123.X, p123.Y, p23.X, p23.Y, v[4], v[5]] : [p01.X, p01.Y, p012.X, p012.Y, x, y]);
            case 'Q':
                return new PathSegment('Q', keepsEnd ? [Mix(v[0], v[2], part), Mix(v[1], v[3], part), v[2], v[3]] : [Mix(from.X, v[0], part), Mix(from.Y, v[1], part), x, y]);
            case 'A' when LineEnds.Ellipse(from, leg) is { } e:
                var sweep = Math.Abs(Sweep(e, from, leg.End!.Value)) * (keepsEnd ? 1 - part : part);
                return new PathSegment('A', [e.Rx, e.Ry, v[2], sweep > Math.PI ? 1 : 0, v[4], keepsEnd ? v[5] : x, keepsEnd ? v[6] : y]);
            default:
                return new PathSegment(leg.Command, keepsEnd ? v : [x, y]);
        }
    }
}
