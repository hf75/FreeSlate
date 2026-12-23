using FreeSlate.Drawing.Geometry;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The outline of a shape Office Art has no form for, as its own list of points and list of what to do with them
/// ([MS-ODRAW] 2.2.52 and 2.3.6): the points in the units of the outline's own width and height, or in EMU of the shape
/// where it says none. Curves of other kinds become those of three points.
/// </summary>
static class ShapePath
{
    /// <summary>What an entry of the second list asks for; the lower bits count, for lines and curves how many.</summary>
    const int LineTo = 0x0000, CurveTo = 0x2000, MoveTo = 0x4000, Close = 0x6001, End = 0x8000, NoFill = 0xAA00, NoLine = 0xAB00;

    /// <summary>The most points an outline may have here; a list counts them in two bytes.</summary>
    const int Most = 60_000;

    /// <summary>How far an ellipse's quarter reaches with one curve of three points: the usual 4/3 · tan(π/8) for a quarter.</summary>
    static double Reach(double angle) => 4.0 / 3 * Math.Tan(angle / 4);

    /// <summary>Sets a shape's outline.</summary>
    /// <param name="properties">The shape's properties.</param>
    /// <param name="geometry">The outline, with its own proportions.</param>
    /// <param name="given">What the shape says of its proportions.</param>
    /// <param name="width">The shape's width in EMU.</param>
    /// <param name="height">Its height.</param>
    /// <param name="text">Whether the shape has a text, whose place the outline says as well.</param>
    public static void Set(ShapeProperties properties, GeometryDefinition geometry, IEnumerable<Guide> given, double width, double height, bool text)
    {
        (width, height) = (Math.Max(1, width), Math.Max(1, height));
        var drawn = GeometryEvaluator.Evaluate(geometry, width, height, given);
        var paths = geometry.Paths;
        (double Width, double Height) own = paths.Count > 0 && paths[0] is { W: { } w, H: { } h } && w is >= 1 and <= int.MaxValue && h is >= 1 and <= int.MaxValue
            && paths.TrueForAll(p => p.W == w && p.H == h) ? (w, h) : (width, height);
        const double EmuPerPixel = 9525;
        var (sx, sy) = (own.Width / width * EmuPerPixel, own.Height / height * EmuPerPixel);
        List<(int X, int Y)> points = [];
        List<int> steps = [];
        // An outline of lines alone, or of curves alone, is told by its points; any other by the list of steps.
        var (lines, curves, starts, closed, mixed) = (0, 0, 0, false, false);
        static int Whole(double value) => double.IsFinite(value) ? (int)Math.Round(Math.Clamp(value, int.MinValue / 2, int.MaxValue / 2)) : 0;
        void Point(double x, double y) => points.Add((Whole(x * sx), Whole(y * sy)));
        foreach (var path in drawn.Paths)
        {
            var (x, y, startX, startY) = (0.0, 0.0, 0.0, 0.0);
            foreach (var segment in path.Segments)
            {
                if (points.Count > Most)
                    break;
                var v = segment.Values;
                switch (segment.Command)
                {
                    case 'M':
                        steps.Add(MoveTo);
                        // What the path is not to have stands behind its first step.
                        if (path.Fill == "none")
                            steps.Add(NoFill);
                        if (!path.Stroke)
                            steps.Add(NoLine);
                        mixed |= path.Fill == "none" || !path.Stroke;
                        starts++;
                        Point(v[0], v[1]);
                        (startX, startY) = (v[0], v[1]);
                        break;
                    case 'L':
                        steps.Add(LineTo | 1);
                        lines++;
                        Point(v[0], v[1]);
                        break;
                    case 'Q':
                        steps.Add(CurveTo | 1);
                        mixed = true;
                        Point(x + (v[0] - x) * 2 / 3, y + (v[1] - y) * 2 / 3);
                        Point(v[2] + (v[0] - v[2]) * 2 / 3, v[3] + (v[1] - v[3]) * 2 / 3);
                        Point(v[2], v[3]);
                        break;
                    case 'C':
                        steps.Add(CurveTo | 1);
                        curves++;
                        Point(v[0], v[1]);
                        Point(v[2], v[3]);
                        Point(v[4], v[5]);
                        break;
                    case 'A':
                        mixed = true;
                        Arc(x, y, v);
                        break;
                    case 'Z':
                        // The way back to where the path began is a line of its own.
                        if (Whole(x * sx) != Whole(startX * sx) || Whole(y * sy) != Whole(startY * sy))
                        {
                            steps.Add(LineTo | 1);
                            lines++;
                            Point(startX, startY);
                        }
                        steps.Add(Close);
                        closed = true;
                        (x, y) = (startX, startY);
                        break;
                }
                if (segment.End is { } end)
                    (x, y) = end;
            }
            if (path.Segments.Count > 0)
                steps.Add(End);
        }
        var kind = mixed || starts > 1 || lines > 0 && curves > 0 ? 4 : curves > 0 ? closed ? 3 : 2 : closed ? 1 : 0;

        // An arc of half a turn at most, from the current point: its middle lies on the side its direction says.
        void Arc(double x, double y, double[] v)
        {
            var (rx, ry, endX, endY) = (v[0], v[1], v[5], v[6]);
            if (rx <= 0 || ry <= 0)
            {
                steps.Add(LineTo | 1);
                Point(endX, endY);
                return;
            }
            // On the circle the ellipse becomes when its radii are counted as one.
            var (ax, ay, bx, by) = (x / rx, y / ry, endX / rx, endY / ry);
            var (dx, dy) = (bx - ax, by - ay);
            var half = Math.Sqrt(dx * dx + dy * dy) / 2;
            var rise = Math.Sqrt(Math.Max(0, 1 - half * half));
            var turn = v[4] > 0 ? 1 : -1;
            var length = half > 0 ? half * 2 : 1;
            var (cx, cy) = ((ax + bx) / 2 - turn * dy / length * rise, (ay + by) / 2 + turn * dx / length * rise);
            var from = Math.Atan2(ay - cy, ax - cx);
            var sweep = Math.Atan2(by - cy, bx - cx) - from;
            if (turn > 0 && sweep <= 0)
                sweep += 2 * Math.PI;
            else if (turn < 0 && sweep >= 0)
                sweep -= 2 * Math.PI;
            var pieces = Math.Max(1, (int)Math.Ceiling(Math.Abs(sweep) / (Math.PI / 2) - 1e-6));
            var part = sweep / pieces;
            var reach = Reach(part);
            for (var i = 0; i < pieces; i++)
            {
                var (s0, c0) = Math.SinCos(from + part * i);
                var (s1, c1) = Math.SinCos(from + part * (i + 1));
                steps.Add(CurveTo | 1);
                Point((cx + c0 - reach * s0) * rx, (cy + s0 + reach * c0) * ry);
                Point((cx + c1 + reach * s1) * rx, (cy + s1 - reach * c1) * ry);
                if (i == pieces - 1)
                    Point(endX, endY);
                else
                    Point((cx + c1) * rx, (cy + s1) * ry);
            }
        }

        if (points.Count == 0)
        {
            // Measured: an outline without a point has this size and no lists.
            properties.Set(0x142, 20_000).Set(0x143, 20_000).Marks(0x17F, 0x0001_0001);
            return;
        }
        properties.Set(0x140, 0).Set(0x141, 0).Set(0x142, Whole(own.Width)).Set(0x143, Whole(own.Height)).Set(0x144, kind);
        var list = new BiffWriter();
        var small = points.TrueForAll(p => p.X is >= short.MinValue and <= short.MaxValue && p.Y is >= short.MinValue and <= short.MaxValue);
        foreach (var (px, py) in points)
        {
            if (small)
                list.U16(px).U16(py);
            else
                list.I32(px).I32(py);
        }
        properties.List(0x145, points.Count, small ? ShapeProperties.Short : 8, list.Written);
        list.Clear();
        foreach (var step in steps)
            list.U16(step);
        properties.List(0x146, steps.Count, 2, list.Written);
        // The places connectors hold on to count in EMU of the shape, whatever the outline counts in.
        var sites = GeometryEvaluator.Sites(geometry, width, height, given);
        list.Clear();
        foreach (var (siteX, siteY, _) in sites)
            list.I32(Whole(siteX)).I32(Whole(siteY));
        properties.List(0x151, sites.Count, 8, list.Written);
        list.Clear();
        foreach (var (_, _, angle) in sites)
            list.I32(Whole(angle / 60_000 * 65_536));
        properties.List(0x152, sites.Count, 4, list.Written).List(0x155, 0, 0, []).List(0x156, 0, 0, []);
        if (sites.Count > 0)
            properties.Set(0x158, 2);
        if (text)
        {
            list.Clear();
            list.I32(Whole(drawn.TextLeft * sx)).I32(Whole(drawn.TextTop * sy)).I32(Whole(drawn.TextRight * sx)).I32(Whole(drawn.TextBottom * sy));
            properties.List(0x157, 1, 16, list.Written);
        }
        properties.Marks(0x17F, 0x0019_0019);
    }
}
