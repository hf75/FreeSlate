using System.Text;
using FreeSlate.Drawing;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The lines around bodies in space (catalog: chart.threeD). Office draws them as round bars along the edges of a body,
/// as thick as the line says in the scene and not on the page: they shrink with the scene and with the distance, and
/// where the viewer looks over an edge that hides what lies behind it, the near half of the bar sinks into the face (measured
/// in Excel on boxes, areas and pies with lines of 0.75 to 12 pt: xlsx/print/c-solidlines). The contour of a:sp3d,
/// which Office writes beside the line, is not drawn.
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>The bars of one body: those outside of it, to be drawn under its faces, and those on its faces.</summary>
    sealed class SolidLines(Projection3D projection, double radius)
    {
        /// <summary>How far the half of a bar on a face reaches over the edge, in points, to leave no seam to the other half.</summary>
        const double Overlap = 0.3;

        readonly StringBuilder outside = new();
        readonly HashSet<(long X, long Y)> ends = [];

        /// <summary>The path of the lines around the body, under its faces.</summary>
        public string Outside => outside.ToString();

        /// <summary>
        /// The half of an edge's bar that lies on a face, as a path: <paramref name="inward"/> is the direction in the face
        /// away from the edge. An edge of one face only (<paramref name="alone"/>) has its other half beside the body.
        /// </summary>
        public string Edge((double X, double Y, double Z) a, (double X, double Y, double Z) b, (double X, double Y, double Z) inward, bool alone)
        {
            var (from, to) = (projection.Map(a.X, a.Y, a.Z), projection.Map(b.X, b.Y, b.Z));
            var middle = (X: (a.X + b.X) / 2, Y: (a.Y + b.Y) / 2, Z: (a.Z + b.Z) / 2);
            var length = Math.Sqrt((to.X - from.X) * (to.X - from.X) + (to.Y - from.Y) * (to.Y - from.Y));
            if (length < 1e-6)
                return "";
            // Across the edge on the chart, to the side the face lies on.
            var across = (X: (from.Y - to.Y) / length, Y: (to.X - from.X) / length);
            double Into((double X, double Y, double Z) p, (double X, double Y) at)
            {
                var inner = projection.Map(p.X + inward.X * radius, p.Y + inward.Y * radius, p.Z + inward.Z * radius);
                return (inner.X - at.X) * across.X + (inner.Y - at.Y) * across.Y;
            }
            var (fromIn, toIn) = (Into(a, from), Into(b, to));
            if (fromIn + toIn < 0)
                (across, fromIn, toIn) = ((-across.X, -across.Y), -fromIn, -toIn);
            var (fromOut, toOut) = (projection.Reach(a, across) * radius, projection.Reach(b, across) * radius);
            if (alone)
            {
                Quad(outside, from, to, across, -fromOut, -toOut);
                End(from, fromOut);
                End(to, toOut);
            }
            // Looking from beyond the edge the viewer sees the bar whole, else what of it stands out of the face.
            if (projection.Faces(middle, (-inward.X, -inward.Y, -inward.Z)))
                (fromIn, toIn) = (fromOut, toOut);
            var path = new StringBuilder();
            var over = Math.Min(Overlap, Math.Min(fromOut, toOut));
            Quad(path, (from.X - across.X * over, from.Y - across.Y * over), (to.X - across.X * over, to.Y - across.Y * over), across,
                over + Math.Max(0, fromIn), over + Math.Max(0, toIn));
            return path.ToString();
        }

        /// <summary>
        /// The half of the bar along a curve that lies on a face, <paramref name="inward"/> being the direction in the face away
        /// from each of its points; a curve that is the edge of one face only (<paramref name="alone"/>) has its other half beside
        /// the body, and <paramref name="hidden"/> ones have nothing else: the outline of a round face against what lies behind.
        /// </summary>
        public string Curve(IReadOnlyList<(double X, double Y, double Z)> points, Func<int, (double X, double Y, double Z)> inward, bool alone, bool hidden = false)
        {
            if (points.Count < 2)
                return "";
            var at = points.Select(p => projection.Map(p.X, p.Y, p.Z)).ToList();
            var (inner, edge, outer) = (new List<(double X, double Y)>(), new List<(double X, double Y)>(), new List<(double X, double Y)>());
            for (var i = 0; i < points.Count; i++)
            {
                var (p, into, before, after) = (points[i], inward(i), at[Math.Max(0, i - 1)], at[Math.Min(at.Count - 1, i + 1)]);
                var length = Math.Max(1e-9, Math.Sqrt((after.X - before.X) * (after.X - before.X) + (after.Y - before.Y) * (after.Y - before.Y)));
                var across = (X: (before.Y - after.Y) / length, Y: (after.X - before.X) / length);
                var on = projection.Map(p.X + into.X * radius, p.Y + into.Y * radius, p.Z + into.Z * radius);
                var deep = (on.X - at[i].X) * across.X + (on.Y - at[i].Y) * across.Y;
                if (deep < 0)
                    (across, deep) = ((-across.X, -across.Y), -deep);
                var whole = projection.Reach(p, across) * radius;
                if (projection.Faces(p, (-into.X, -into.Y, -into.Z)))
                    deep = whole;
                inner.Add((at[i].X + across.X * deep, at[i].Y + across.Y * deep));
                edge.Add((at[i].X - across.X * Math.Min(Overlap, whole), at[i].Y - across.Y * Math.Min(Overlap, whole)));
                outer.Add((at[i].X - across.X * whole, at[i].Y - across.Y * whole));
                if (alone && (i == 0 || i == points.Count - 1))
                    End(at[i], whole);
            }
            if (alone)
                Closed(outside, [.. at, .. outer.AsEnumerable().Reverse()]);
            var path = new StringBuilder();
            if (!hidden)
                Closed(path, [.. edge, .. inner.AsEnumerable().Reverse()]);
            return path.ToString();
        }

        /// <summary>The lines on a flat face (its corners in order), those <paramref name="alone"/> also beside it.</summary>
        public string Face(IReadOnlyList<(double X, double Y, double Z)> corners, Func<int, bool> alone)
        {
            var normal = (X: 0.0, Y: 0.0, Z: 0.0);
            for (var i = 0; i < corners.Count; i++)
            {
                var (p, q) = (corners[i], corners[(i + 1) % corners.Count]);
                normal = (normal.X + (p.Y - q.Y) * (p.Z + q.Z), normal.Y + (p.Z - q.Z) * (p.X + q.X), normal.Z + (p.X - q.X) * (p.Y + q.Y));
            }
            var path = new StringBuilder();
            for (var i = 0; i < corners.Count; i++)
            {
                var (p, q) = (corners[i], corners[(i + 1) % corners.Count]);
                var d = (X: q.X - p.X, Y: q.Y - p.Y, Z: q.Z - p.Z);
                var inward = (X: normal.Y * d.Z - normal.Z * d.Y, Y: normal.Z * d.X - normal.X * d.Z, Z: normal.X * d.Y - normal.Y * d.X);
                var size = Math.Sqrt(inward.X * inward.X + inward.Y * inward.Y + inward.Z * inward.Z);
                if (size > 1e-15)
                    path.Append(Edge(p, q, (inward.X / size, inward.Y / size, inward.Z / size), alone(i)));
            }
            return path.ToString();
        }

        static void Quad(StringBuilder path, (double X, double Y) a, (double X, double Y) b, (double X, double Y) across, double atA, double atB) =>
            Closed(path, [a, b, (b.X + across.X * atB, b.Y + across.Y * atB), (a.X + across.X * atA, a.Y + across.Y * atA)]);

        // Every piece runs the same way around, so that pieces lying over each other fill one shape.
        static void Closed(StringBuilder path, (double X, double Y)[] corners)
        {
            var area = 0.0;
            for (var i = 0; i < corners.Length; i++)
            {
                var (p, q) = (corners[i], corners[(i + 1) % corners.Length]);
                area += p.X * q.Y - q.X * p.Y;
            }
            if (Math.Abs(area) < 1e-9)
                return;
            if (area < 0)
                Array.Reverse(corners);
            path.Append(string.Concat(corners.Select((p, i) => (i == 0 ? "M" : "L") + XY(p)))).Append('Z');
        }

        void End((double X, double Y) at, double r)
        {
            if (ends.Add(((long)Math.Round(at.X * 100), (long)Math.Round(at.Y * 100))))
                outside.Append($"M{XY((at.X - r, at.Y))}A{Px(r)} {Px(r)} 0 0 1 {XY((at.X + r, at.Y))}A{Px(r)} {Px(r)} 0 0 1 {XY((at.X - r, at.Y))}Z");
        }
    }

    /// <summary>Whether a line around a body can be drawn as bars: a line of one color without gaps.</summary>
    static bool IsSolidLine(Outline? outline) => outline is { Visible: true, Fill: SolidFill, Dash: "solid" or "" };

    /// <summary>The bars of a line around bodies of a scene.</summary>
    static SolidLines LinesOf(Projection3D projection, Outline outline) => new(projection, outline.WidthEmu / Units.EmuPerPoint / 2 / projection.LineUnit);

    /// <summary>Paths of lines in the color of an outline.</summary>
    string Inked(string path, Outline outline) => path.Length == 0 ? "" : $"<path d=\"{path}\"{paint.Fill(outline.Fill, 0, 0, defs)}/>";

    /// <summary>
    /// The visible faces of a body from the back to the front, with the lines around them: <paramref name="wrap"/> takes each
    /// face with its number.
    /// </summary>
    string Body(Projection3D projection, IReadOnlyList<LitFace> faces, Outline? outline, Func<int, string, string>? wrap = null)
    {
        var svg = new StringBuilder();
        if (!IsSolidLine(outline))
        {
            for (var i = 0; i < faces.Count; i++)
            {
                var face = Facet(projection, faces[i], outline);
                svg.Append(wrap == null ? face : wrap(i, face));
            }
            return svg.ToString();
        }
        // An edge of two visible faces is drawn half on each of them.
        static (long, long, long) Key((double X, double Y, double Z) p) => ((long)Math.Round(p.X * 1e7), (long)Math.Round(p.Y * 1e7), (long)Math.Round(p.Z * 1e7));
        static ((long, long, long), (long, long, long)) Between((double X, double Y, double Z) p, (double X, double Y, double Z) q) =>
            Key(p).CompareTo(Key(q)) <= 0 ? (Key(p), Key(q)) : (Key(q), Key(p));
        var shared = new Dictionary<((long, long, long), (long, long, long)), int>();
        foreach (var (corners, _, _) in faces)
        {
            for (var i = 0; i < corners.Count; i++)
            {
                var edge = Between(corners[i], corners[(i + 1) % corners.Count]);
                shared[edge] = shared.GetValueOrDefault(edge) + 1;
            }
        }
        var lines = LinesOf(projection, outline!);
        var drawn = faces.Select(f => lines.Face(f.Corners, i => shared[Between(f.Corners[i], f.Corners[(i + 1) % f.Corners.Count])] < 2)).ToList();
        for (var i = 0; i < faces.Count; i++)
        {
            var face = (i == 0 ? Inked(lines.Outside, outline!) : "") + Facet(projection, faces[i], null) + Inked(drawn[i], outline!);
            svg.Append(wrap == null ? face : wrap(i, face));
        }
        return svg.ToString();
    }

    /// <summary>The scene of a pie, whose camera looks at the middle of its disk.</summary>
    sealed class PieScene(Perspective camera) : Projection3D
    {
        public override void Fit(double w, double h, double d, Box plot, Slabs slabs = default) => throw new NotSupportedException();

        public override (double X, double Y) Map(double x, double y, double z) => camera.Map(x, y, z);

        public override double Reach((double X, double Y, double Z) point, (double X, double Y) across) => camera.ScaleAt(camera.View(point.X, point.Y, point.Z));

        public override bool Faces((double X, double Y, double Z) point, (double X, double Y, double Z) normal)
        {
            var (p, n, eye) = (camera.View(point.X, point.Y, point.Z), camera.Direction(normal.X, normal.Y, normal.Z), camera.Eye);
            return (eye.X - p.X) * n.X + (eye.Y - p.Y) * n.Y + (eye.Z - p.Z) * n.Z > 1e-9;
        }

        public override double Depth(double x, double y, double z) => camera.View(x, y, z).Z;

        public override bool NearerBelow(int axis, double plane) => false;

        public override (bool FromRight, bool FromAbove) Side => (true, true);

        public override (double X, double Y, double Z) Seen((double X, double Y, double Z) direction) => camera.Direction(direction.X, direction.Y, direction.Z);

        public override (double X, double Y, double Z) Towards(double x, double y, double z)
        {
            var (p, eye) = (camera.View(x, y, z), camera.Eye);
            var way = (X: eye.X - p.X, Y: eye.Y - p.Y, Z: eye.Z - p.Z);
            var length = Math.Max(1e-12, Math.Sqrt(way.X * way.X + way.Y * way.Y + way.Z * way.Z));
            return (way.X / length, way.Y / length, way.Z / length);
        }
    }
}
