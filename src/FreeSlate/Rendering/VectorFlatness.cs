using System.Globalization;
using System.Text;
using FreeSlate.Html;

namespace FreeSlate.Rendering;

// ISO 32000, 10.7.2. Measure a PDF flatness request in pixels of the actual
// target. Work on the retained path only at replay, never flatten a PDF export.
// The PDF path builder emits M, L, C, Z and relative h/v for rectangles.
internal sealed class VectorFlatness
{
    int remaining = 1_000_000;

    readonly record struct Point(double X, double Y)
    {
        public Point Mid(Point p) => new((X + p.X) * .5, (Y + p.Y) * .5);
    }

    public string Apply(VectorGeometry shape, Matrix viewport)
    {
        var data = shape.PathData(viewport);
        if (shape.Flatness <= 0 || remaining <= 0 || !data.Contains('C')) return data;
        var m = viewport.Then(shape.Transform);
        // Keep subpixel precision even for a very loose request. If the
        // requested precision exceeds our output precision, retain the curve.
        double tolerance = Math.Min(.5, shape.Flatness);
        double scale = Math.Abs(m.A) + Math.Abs(m.B) + Math.Abs(m.C) + Math.Abs(m.D);
        if (!double.IsFinite(scale) || tolerance <= scale * 1e-8) return data;
        double bound = tolerance / .75 - scale * 1e-8;
        var path = new StringBuilder(data.Length);
        int start = 0, pos = 0, allowance = Math.Min(65_536, remaining);
        Point current = default, origin = default;

        double Number()
        {
            while (pos < data.Length && data[pos] == ' ') pos++;
            int from = pos;
            if (pos < data.Length && data[pos] == '-') pos++;
            while (pos < data.Length && (char.IsAsciiDigit(data[pos]) || data[pos] == '.')) pos++;
            return double.Parse(data.AsSpan(from, pos - from), NumberStyles.Float, CultureInfo.InvariantCulture);
        }

        // Represent the chord as a cubic with controls at 1/3 and 2/3.
        // The difference from the curve at the same parameter is a sum
        // of the two control deviations, weighted by at most 3t(1-t) <= .75.
        bool Within(Point a, Point b, Point d)
        {
            double x = (b.X - a.X) - (d.X - a.X) / 3;
            double y = (b.Y - a.Y) - (d.Y - a.Y) / 3;
            return double.Hypot(m.A*x + m.C*y, m.B*x + m.D*y) <= bound;
        }

        bool Segment(Point a, Point b, Point c, Point d, int depth)
        {
            if (allowance <= 0 || depth > 24 || path.Length > 16_000_000) return false;
            if (Within(a, b, d) && Within(d, c, a))
            {
                remaining--;
                allowance--;
                path.Append('L').Append(d.X.ToString("0.########", CultureInfo.InvariantCulture))
                    .Append(' ').Append(d.Y.ToString("0.########", CultureInfo.InvariantCulture));
                return true;
            }
            var ab = a.Mid(b);
            var bc = b.Mid(c);
            var cd = c.Mid(d);
            var left = ab.Mid(bc);
            var right = bc.Mid(cd);
            var middle = left.Mid(right);
            return Segment(a, ab, left, middle, depth + 1) && Segment(middle, right, cd, d, depth + 1);
        }

        while (pos < data.Length)
        {
            switch (data[pos++])
            {
                case 'M': current = origin = new(Number(), Number()); break;
                case 'L': current = new(Number(), Number()); break;
                case 'h': current = current with { X = current.X + Number() }; break;
                case 'v': current = current with { Y = current.Y + Number() }; break;
                case 'Z': current = origin; break;
                case 'C':
                    path.Append(data, start, pos - 1 - start);
                    Point b = new(Number(), Number()), c = new(Number(), Number()), d = new(Number(), Number());
                    // Fall back to the exact path on extreme transforms, tiny
                    // tolerances, or large inputs, never a partial polygon.
                    if (!Segment(current, b, c, d, 0)) return data;
                    current = d;
                    start = pos;
                    break;
                default: return data;
            }
        }
        return path.Append(data, start, data.Length - start).ToString();
    }
}
