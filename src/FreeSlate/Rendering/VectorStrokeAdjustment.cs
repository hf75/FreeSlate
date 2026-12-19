using System.Globalization;
using System.Text;
using FreeSlate.Html;

namespace FreeSlate.Rendering;

// ISO 32000-1 10.6.5 and ISO 32000-2 10.7.5. Adjustment is a property of the
// output grid. Leave retained coordinates, clips, fills and PDF exports intact.
internal sealed class VectorStrokeAdjustment
{
    const int Limit = 65_536;
    int remaining = 1_000_000;

    readonly record struct Point(double X, double Y)
    {
        public static Point operator +(Point a, Point b) => new(a.X + b.X, a.Y + b.Y);
        public static Point operator -(Point a, Point b) => new(a.X - b.X, a.Y - b.Y);
        public Point Scale(double k) => new(X*k, Y*k);
        public Point To(Point b, double t) => this + (b - this).Scale(t);
        public Point Map(Matrix m) => new(X * m.A + Y * m.C + m.E, X * m.B + Y * m.D + m.F);
        public double Length => double.Hypot(X, Y);
    }
    sealed class Vertex(Point coord)
    {
        public readonly Point Point = coord;
        public bool SnapX, SnapY;
        public Point Shift;
    }
    readonly record struct Segment(char Kind, Vertex From, Vertex To, Point B, Point C);
    readonly record struct Curve(Point A, Point B, Point C, Point D)
    {
        public (Curve, Curve) Split(double t)
        {
            var ab = A.To(B, t);
            var bc = B.To(C, t);
            var cd = C.To(D, t);
            var left = ab.To(bc, t);
            var right = bc.To(cd, t);
            var middle = left.To(right, t);
            return (new(A, ab, left, middle), new(middle, right, cd, D));
        }
    }

    // A tangent parallel to a device axis supplies a constraint on its normal.
    // Split a cubic at its internal extrema to apply the constraint there, too.
    internal static void Extrema(double a, double b, double c, double d, List<double> splits)
    {
        void Keep(double t)
        {
            if (t is > 1e-8 and < .99999999) splits.Add(t);
        }
        double x = d - a + 3*(b-c), y = 2*(a - 2*b + c), z = b - a;
        if (x == 0) { if (y != 0) Keep(-z / y); return; }
        double disc = y*y - 4*x*z;
        if (disc < 0) return;
        double q = -.5 * (y + Math.CopySign(Math.Sqrt(disc), y));
        Keep(q / x);
        if (q != 0) Keep(z / q);
    }


    // Dash distances are measured along the original user-space path. A
    // compensated nonuniform pen changes that metric in the backend. In this
    // case place the dash intervals before applying the compensation.
    List<Segment>? Dashes(List<Segment> input, Matrix m, Matrix device, double width, VectorPen pen)
    {
        if (pen.Dash.Length is 0 or > Limit || pen.Dash.Length % 2 != 0) return null;
        List<Segment> output = [];
        List<List<Segment>> runs = [];
        List<Segment>? run = null;
        var pattern = pen.Dash;
        int available = Math.Min(Limit, remaining), work = 4*available, index = 0;
        double left = 0;
        bool startOn = false;
        Vertex? point = null, end = null;
        Point tangent = default;
        Matrix inverse = device.Invert() with { E = 0, F = 0 };
        Matrix linear = device with { E = 0, F = 0 };

        bool Advance()
        {
            if (--work < 0) return false;
            index = (index + 1) % pattern.Length;
            left = pattern[index];
            if (left > 0 && (index & 1) != 0) run = null;
            return true;
        }

        bool Interval(Vertex a, Vertex b)
        {
            var length = (b.Point - a.Point).Length;
            if (length == 0) { point = a; return true; }
            end = b;
            tangent = b.Point.Map(m) + b.Shift - a.Point.Map(m) - a.Shift;
            double distance = 0;
            Vertex At(double d) => d == 0 ? a : d >= length ? b :
                new Vertex(a.Point.To(b.Point, d/length)) { Shift = a.Shift.To(b.Shift, d/length) };
            do
            {
                if (--work < 0) return false;
                var amount = Math.Min(left, length - distance);
                if ((index & 1) == 0 && !On(At(distance), At(distance + amount))) return false;
                distance += amount;
                left -= amount;
                if (left <= 0 && !Advance()) return false;
            }
            while (distance < length);
            return true;
        }

        bool On(Vertex a, Vertex b)
        {
            if (--available < 0) return false;
            if (run == null) runs.Add(run = []);
            // Retain the underlying direction even when a dash is a point.
            run.Add(new('L', a, b, tangent, default));
            return true;
        }

        bool Flatten(Curve curve, Vertex a, Vertex b, int depth)
        {
            if (--work < 0 || depth > 25) return false;
            double chord = (curve.D - curve.A).Length;
            double length = (curve.B-curve.A).Length + (curve.C-curve.B).Length + (curve.D-curve.C).Length;
            var p = curve.A.Map(m) + a.Shift;
            var q = curve.D.Map(m) + b.Shift;
            if (length - chord < Math.Max(1e-8, chord * 1e-5) &&
                (curve.B.Map(m) + a.Shift - p.To(q, 1d/3)).Length <= .02 &&
                (curve.C.Map(m) + b.Shift - p.To(q, 2d/3)).Length <= .02) return Interval(a, b);
            var (first, second) = curve.Split(.5);
            Vertex mid = new(first.D) { Shift = a.Shift.To(b.Shift, .5) };
            return Flatten(first, a, mid, depth + 1) && Flatten(second, mid, b, depth + 1);
        }

        // A projected zero-length dash is a square with the path's tangent,
        // which a backend cannot infer from coincident endpoints. Represent
        // projected caps as extensions of butt-capped intervals. Keep all
        // intervals in a single stroke, including under partial opacity.
        Vertex Project(Vertex v, Point direction)
        {
            var axis = width > 0 ? direction.Map(inverse) : direction;
            if (axis.Length == 0) return v;
            Point delta = width > 0 ? axis.Scale(.5*width / axis.Length).Map(linear)
                : axis.Scale(.5 / axis.Length);
            return new(v.Point) { Shift = v.Shift + delta };
        }

        bool Flush(bool closed)
        {
            if (end == null && point != null && pen.Cap == 1)
            {
                // A genuinely degenerate subpath is a round dot even when
                // the dash phase would place its start in a gap (8.5.3.2).
                if (!On(point, point)) return false;
            }
            else if (end != null)
            {
                // No subsequent interval will consume a zero at the end.
                while (left == 0)
                {
                    if ((index & 1) == 0 && !On(end, end)) return false;
                    if (!Advance()) return false;
                }
            }
            bool seam = closed && startOn && run != null && end != null && left > 0;
            point = end = null;
            if (runs.Count == 0) return true;
            if (seam && runs.Count > 1)
            {
                // A dash continuing through the closure has a join at the
                // original first point, not two caps meeting at that point.
                runs[^1].AddRange(runs[0]);
                runs.RemoveAt(0);
                seam = false;
            }
            foreach (var piece in runs)
            {
                // An on interval adjoining another via a zero gap has no
                // intervening caps. Ignore empty members at the boundaries.
                int first = 0, last = piece.Count - 1;
                while (first < last && piece[first].From.Point == piece[first].To.Point) first++;
                while (last > first && piece[last].From.Point == piece[last].To.Point) last--;
                if (last < piece.Count - 1) piece.RemoveRange(last + 1, piece.Count - last - 1);
                if (first > 0) piece.RemoveRange(0, first);
                if (pen.Cap == 2 && !seam)
                {
                    piece[0] = piece[0] with { From = Project(piece[0].From, piece[0].B.Scale(-1)) };
                    piece[^1] = piece[^1] with { To = Project(piece[^1].To, piece[^1].B) };
                }
                var begin = piece[0].From;
                output.Add(new('M', begin, begin, default, default));
                output.AddRange(piece);
                if (seam) output.Add(new('Z', begin, begin, default, default));
            }
            runs.Clear();
            run = null;
            return true;
        }

        foreach (var segment in input)
        {
            if (segment.Kind == 'M')
            {
                if (!Flush(false)) return null;
                index = 0;
                left = pattern[0];
                double phase = pen.Offset;
                while (phase > 0 && phase >= left)
                {
                    phase -= left;
                    if (!Advance()) return null;
                }
                left -= phase;
                startOn = (index & 1) == 0;
            }
            else if (segment.Kind == 'C')
            {
                if (!Flatten(new(segment.From.Point, segment.B, segment.C, segment.To.Point),
                    segment.From, segment.To, 0)) return null;
            }
            else
            {
                if (!Interval(segment.From, segment.To)) return null;
                if (segment.Kind == 'Z' && !Flush(true)) return null;
            }
        }
        if (!Flush(false)) return null;
        remaining -= output.Count;
        return output;
    }

    internal VectorPath? Apply(VectorPath path, Matrix viewport, out bool crisp)
    {
        crisp = false;
        if (path.Stroke is not { } pen || path.Text != null ||
            path.Shape.PixelPoints != null || remaining <= 0) return null;
        var shape = path.Shape;
        bool caps = pen.Cap != 0 && pen.Dash.Length > 0 &&
            (shape.RoundPoints || Array.IndexOf(pen.Dash, 0d) >= 0);
        if (!pen.AdjustStroke && !caps) return null;
        string data = shape.Data;
        Matrix m = viewport.Then(shape.Transform);
        double det = m.A*m.D - m.B*m.C;
        if (Math.Abs(det) < 1e-12 || !double.IsFinite(det) ||
            !double.IsFinite(m.E + m.F) || data.Length > 16_000_000) return null;
        int pos = 0;
        List<Segment> segments = [];
        List<double> splits = new(4);
        Vertex last = new(default), start = last;
        bool snapX = false, snapY = false, axes = true;

        double Number()
        {
            while (pos < data.Length && data[pos] == ' ') pos++;
            int offset = pos;
            if (pos < data.Length && data[pos] == '-') pos++;
            while (pos < data.Length && (char.IsAsciiDigit(data[pos]) || data[pos] == '.')) pos++;
            return double.Parse(data.AsSpan(offset, pos - offset), NumberStyles.Float, CultureInfo.InvariantCulture);
        }
        Point Pair() => new(Number(), Number());
        void Tangent(Vertex vertex, Point delta)
        {
            double x = Math.Abs(m.A*delta.X + m.C*delta.Y);
            double y = Math.Abs(m.B*delta.X + m.D*delta.Y);
            if (x + y < 1e-12) return;
            if (x <= 1e-9*y) vertex.SnapX = snapX = true;
            else if (y <= 1e-9*x) vertex.SnapY = snapY = true;
            else axes = false;
        }
        void Line(Vertex end, char kind = 'L')
        {
            var direction = end.Point - last.Point;
            Tangent(last, direction);
            Tangent(end, direction);
            segments.Add(new(kind, last, end, default, default));
            last = end;
        }
        void Cubic(Curve curve)
        {
            var next = new Vertex(curve.D);
            Tangent(last, (curve.B == curve.A ? curve.C == curve.A ? curve.D : curve.C : curve.B) - curve.A);
            Tangent(next, (curve.C == curve.D ? curve.B == curve.D ? curve.A : curve.B : curve.C) - curve.D);
            segments.Add(new('C', last, next, curve.B, curve.C));
            last = next;
        }
        try
        {
            while (pos < data.Length)
            {
                if (segments.Count >= Limit || segments.Count >= remaining) return null;
                switch (data[pos++])
                {
                    case 'M':
                        last = start = new(Pair());
                        segments.Add(new('M', last, last, default, default));
                        break;
                    case 'L': Line(new(Pair())); break;
                    case 'h': Line(new(last.Point with { X = last.Point.X + Number() })); break;
                    case 'v': Line(new(last.Point with { Y = last.Point.Y + Number() })); break;
                    case 'Z':
                        if (last.Point == start.Point)
                        {
                            start.SnapX = last.SnapX |= start.SnapX;
                            start.SnapY = last.SnapY |= start.SnapY;
                        }
                        Line(start, 'Z');
                        break;
                    case 'C':
                    {
                        axes = false;
                        Curve curve = new(last.Point, Pair(), Pair(), Pair());
                        Point a = curve.A.Map(m), b = curve.B.Map(m), c = curve.C.Map(m), d = curve.D.Map(m);
                        splits.Clear();
                        Extrema(a.X, b.X, c.X, d.X, splits);
                        Extrema(a.Y, b.Y, c.Y, d.Y, splits);
                        splits.Sort();
                        double t = 0;
                        foreach (var cut in splits)
                        {
                            if (cut - t < 1e-8) continue;
                            var (left, right) = curve.Split((cut - t)/(1-t));
                            Cubic(left);
                            curve = right;
                            t = cut;
                        }
                        Cubic(curve);
                        break;
                    }
                    default: return null;
                }
            }
        }
        catch (FormatException) { return null; }
        if (segments.Count < 2) return null;
        remaining -= segments.Count;
        crisp = pen.AdjustStroke && axes && (snapX || snapY);

        // A transformed round pen projects to width w*|M^T n| in direction n.
        // Adjust its two axes independently when one scalar width cannot
        // describe both. Invert that change on the path centreline.
        static double Pixels(double width) => Math.Max(1, Math.Floor(width + .5));
        static (double Major, double Minor) Axes(Matrix a)
        {
            double major = .5*(double.Hypot(a.A + a.D, a.B - a.C) + double.Hypot(a.A - a.D, a.B + a.C));
            return (major, Math.Abs(a.A*a.D - a.B*a.C) / major);
        }
        var linear = m with { E = 0, F = 0 };
        var (major, minor) = Axes(linear);
        double width = pen.Width;
        if (major*width > 1e6 || !double.IsFinite(major + width + minor)) return null;
        if (!caps && !snapX && !snapY && minor * width >= .5) return null;
        double xWidth = width*double.Hypot(m.A, m.C), yWidth = width*double.Hypot(m.B, m.D);
        Matrix adjusted = linear;
        if (pen.AdjustStroke && width*major <= 1)
        {
            width = 0; // a cosmetic hairline has a single device pixel
            xWidth = yWidth = 1;
        }
        else if (pen.AdjustStroke)
        {
            double sx = snapX ? Pixels(xWidth)/xWidth : 1;
            double sy = snapY ? Pixels(yWidth)/yWidth : 1;
            if (axes && snapX != snapY) sx = sy = snapX ? sx : sy;
            if (Math.Abs(sx - sy) < 1e-10) width *= sx;
            else adjusted = Matrix.Scale(sx, sy).Then(linear);
            var (large, small) = Axes(adjusted);
            if (small*width < .5 && large > small)
            {
                // Very thin strokes, even after an arbitrary shear, must
                // cover one device pixel along the minor principal axis.
                double k = (1/(small*width)-1)/(large*large - small*small);
                double a = adjusted.A, b = adjusted.B, c = adjusted.C, d = adjusted.D;
                double xy = -k*(a*b+c*d);
                adjusted = new Matrix(1+k*(large*large-a*a-c*c), xy, xy,
                    1+k*(large*large-b*b-d*d), 0, 0).Then(adjusted);
            }
            xWidth = width*double.Hypot(adjusted.A, adjusted.C);
            yWidth = width*double.Hypot(adjusted.B, adjusted.D);
        }
        Matrix transform = adjusted == linear ? shape.Transform : shape.Transform.Then(linear.Invert().Then(adjusted));
        var device = adjusted with { E = m.E, F = m.F };
        if (Math.Abs(device.A*device.D-device.B*device.C) < 1e-12 ||
            !double.IsFinite(xWidth + yWidth + transform.A + transform.B + transform.C + transform.D)) return null;
        Matrix inverse = device.Invert();
        static double Align(double v, double width)
        {
            var edge = v - .5*width;
            return Math.Floor(edge + .5000001) - edge;
        }
        foreach (var segment in segments)
        {
            var v = segment.To;
            Point d = v.Point.Map(m);
            if (!double.IsFinite(d.X + d.Y)) return null;
            if (pen.AdjustStroke) v.Shift = new(v.SnapX ? Align(d.X, xWidth) : 0, v.SnapY ? Align(d.Y, yWidth) : 0);
        }

        if (caps || (pen.Dash.Length != 0 && adjusted != linear))
        {
            if (Dashes(segments, m, device, width, pen) is not { } dashed) return null;
            segments = dashed;
            pen = pen with { Cap = pen.Cap == 2 ? 0 : pen.Cap, Dash = [], Offset = 0 };
        }

        StringBuilder text = new();
        bool valid = true;
        void Write(char command, Point point)
        {
            var p = point.Map(inverse);
            if (!double.IsFinite(p.X+p.Y) || Math.Max(Math.Abs(p.X), Math.Abs(p.Y)) > 1e15 || text.Length > 16_000_000)
            {
                valid = false;
                return;
            }
            text.Append(command).Append(p.X.ToString("0.############", CultureInfo.InvariantCulture))
                .Append(' ').Append(p.Y.ToString("0.############", CultureInfo.InvariantCulture));
        }
        foreach (var segment in segments)
        {
            var v = segment.To;
            if (segment.Kind == 'Z') { text.Append('Z'); continue; }
            if (segment.Kind == 'C')
            {
                Write('C', segment.B.Map(m) + segment.From.Shift);
                Write(' ', segment.C.Map(m) + v.Shift);
            }
            Write(segment.Kind == 'C' ? ' ' : segment.Kind, v.Point.Map(m) + v.Shift);
        }
        if (!valid) return null;
        return new(shape with { Data = text.ToString(), Transform = transform }, null,
            pen with { Width = width, AdjustStroke = false });
    }
}
