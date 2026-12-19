using System.Text;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // 12.5.4. Retain the stroke (including dashes) when a cloudy effect
    // replaces the centre line. The precise lobe style is reader-defined.
    double CloudStep(Dict d)
    {
        if (file.Dictionary(d.Get("BE")) is not { } effect || file.Name(effect.Get("S")) != "C") return 0;
        return 3 + 5 * Math.Clamp(file.Num(effect.Get("I")), 0, 2);
    }

    static int CloudCount(double length, double step) =>
        (int)Math.Clamp(Math.Round(length / step), 1, 4096);

    string CloudOutline(IReadOnlyList<Corner> points, double step)
    {
        double area = 0;
        var a = points[^1];
        foreach (var b in points)
        {
            area += a.X * b.Y - a.Y * b.X;
            a = b;
        }
        var path = new StringBuilder("M").Append(a);
        int lobes = 0;
        foreach (var b in points)
        {
            if (a == b) continue;
            var delta = b - a;
            int n = CloudCount(delta.Length, step);
            var side = delta * (1d / n);
            var normal = new Corner(side.Y, -side.X) * (area < 0 ? -.56 : .56);
            for (int i = 0; i < n; i++)
            {
                if (++operations > 8_000_000 || ++lobes > 65536)
                    throw new InvalidDataException("PDF cloudy border limit.");
                var from = a + side * i;
                var to = i == n - 1 ? b : from + side;
                path.Append('C').Append(from + normal + side * .06).Append(' ')
                    .Append(to + normal - side * .06).Append(' ').Append(to);
            }
            a = b;
        }
        return path.Append('Z').ToString();
    }

    string FrameOutline(Dict d, double x, double y, double w, double h, bool ellipse)
    {
        var step = CloudStep(d);
        if (step > 0 && w > 0 && h > 0)
        {
            if (file.Resolve(d.Get("RD")) == null)
            {
                double inset = Math.Min(Math.Min(w, h) / 4, step * .5);
                x += inset; y += inset; w -= inset * 2; h -= inset * 2;
            }
            if (!ellipse)
                return CloudOutline([new(x, y), new(x+w, y), new(x+w, y+h), new(x, y+h)], step);
            double perimeter = Math.PI * (.75 * (w+h) - .25 * Math.Sqrt((3*w+h)*(w+3*h)));
            int count = Math.Max(6, CloudCount(perimeter, step));
            var points = new Corner[count];
            for (int i = 0; i < count; i++)
            {
                var (sin, cos) = Math.SinCos(2 * Math.PI * i / count);
                points[i] = new(x + (1+cos)*w/2, y + (1+sin)*h/2);
            }
            return CloudOutline(points, step);
        }
        if (ellipse) return Oval(x, y, w, h);
        if (file.Dictionary(d.Get("BS")) == null && file.Array(d.Get("Border")) is [var first, var second, ..])
        {
            double rx = Math.Min(file.Num(first), w / 2), ry = Math.Min(file.Num(second), h / 2);
            if (rx > 0 && ry > 0)
            {
                string arc = $"a{N(rx)} {N(ry)} 0 0 1 ";
                return $"M{N(x+rx)} {N(y)}H{N(x+w-rx)}{arc}{N(rx)} {N(ry)}" +
                       $"V{N(y+h-ry)}{arc}{N(-rx)} {N(ry)}H{N(x+rx)}{arc}{N(-rx)} {N(-ry)}" +
                       $"V{N(y+ry)}{arc}{N(rx)} {N(-ry)}Z";
            }
        }
        return Rect(x, y, w, h);
    }

    string CloudCurve(object?[] segments, double step)
    {
        var points = new List<Corner>();
        foreach (var raw in segments)
        {
            var a = file.Array(raw);
            Corner At(int i) => new(file.Num(a[i]), file.Num(a[i + 1]));
            if (a.Length == 2) points.Add(At(0));
            else
            {
                var start = points[^1];
                var b = At(0);
                var c = At(2);
                var end = At(4);
                int n = CloudCount((b-start).Length + (c-b).Length + (end-c).Length, step);
                for (int i = 1; i <= n; i++)
                {
                    double t = (double)i / n, u = 1 - t;
                    points.Add(start * (u*u*u) + b * (3*u*u*t) + c * (3*u*t*t) + end * (t*t*t));
                }
            }
            if (points.Count > 65536) throw new InvalidDataException("PDF cloudy curve limit.");
        }
        return CloudOutline(points, step);
    }
}
