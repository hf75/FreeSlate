using FreeSlate.Drawing;

namespace FreeSlate.Html;

/// <summary>
/// What a fill shows along a line of the shape it fills: its colors at places from 0 to 1 on the line, between which they run
/// evenly; one color alone for all of it.
/// </summary>
public delegate IReadOnlyList<(double At, RgbColor Color)> EdgeColors((double X, double Y) from, (double X, double Y) to);

/// <summary>The colors of fills along the edges of shapes, which the sides of a 3D body draw out to its back (catalog: effect.shape3d).</summary>
public sealed partial class SvgPaint
{
    /// <summary>
    /// What a fill shows along the lines of a shape (the parameters are those of its painting) on the sides of its body, where the
    /// colors of gradients and patterns lie twice over each other (measured: half of a translucent one lets a quarter through); null
    /// for a picture, whose pixels are not known here.
    /// </summary>
    public EdgeColors? Edges(Fill fill, double w, double h, double shapeRotation = 0, (double X, double Y) origin = default, (double X, double Y) offset = default)
    {
        static RgbColor Twice(RgbColor color) => color.WithAlpha(color.A * (2 - color.A));
        switch (fill)
        {
            case SolidFill solid:
                return (_, _) => [(0, solid.Color)];
            case GradientFill gradient:
            {
                var stops = PowerPointStops(gradient);
                var place = Place(gradient, w, h, shapeRotation, offset);
                return (from, to) =>
                {
                    var steps = Math.Clamp((int)Math.Ceiling(Distance(from, to) / 4), 1, 64);
                    return Fewest([.. Enumerable.Range(0, steps + 1).Select(k => (double)k / steps).Select(t => (t, Twice(ColorAt(stops, place(Between(from, to, t))))))]);
                };
            }
            case PatternFill pattern:
            {
                var tile = pattern.Bits ?? PatternPresets.Tiles.GetValueOrDefault(pattern.Preset) ?? PatternPresets.Tiles["pct50"];
                var bits = (pattern.ToShape is var (a, b, c, d, e, f) ? new Matrix(a, b, c, d, e, f) : Matrix.Translate(offset.X - origin.X, offset.Y - origin.Y))
                    .Then(Matrix.Scale(pattern.Cell, pattern.Cell)).Invert();
                RgbColor Bit((double X, double Y) point)
                {
                    var (x, y) = bits.Map(point);
                    return (tile[(int)Math.Floor(y) & 7] & (0x80 >> ((int)Math.Floor(x) & 7))) != 0 ? Twice(pattern.Foreground) : Twice(pattern.Background);
                }
                return (from, to) =>
                {
                    // Each run of bits of one color begins and ends sharply.
                    var steps = Math.Clamp((int)Math.Ceiling(Distance(from, to) * 2), 1, 4000);
                    var colors = new List<(double At, RgbColor Color)>();
                    for (var k = 0; k < steps; k++)
                    {
                        var color = Bit(Between(from, to, (k + 0.5) / steps));
                        if (colors.Count > 0 && colors[^1].Color == color)
                            continue;
                        if (colors.Count > 0)
                            colors.Add(((double)k / steps, colors[^1].Color));
                        colors.Add(((double)k / steps, color));
                    }
                    if (colors.Count > 1)
                        colors.Add((1, colors[^1].Color));
                    return colors;
                };
            }
            case SlideFill slide:
            {
                var (a, b, c, d, e, f) = slide.ToShape;
                var toSlide = new Matrix(a, b, c, d, e, f).Invert();
                return Edges(slide.Fill, slide.Width, slide.Height) is { } behind ? (from, to) => behind(toSlide.Map(from), toSlide.Map(to)) : null;
            }
            default:
                return null;
        }
    }

    /// <summary>
    /// Where along a gradient, from 0 to 1, a point of the shape lies (see Gradient, which draws it so). A gradient along the
    /// shape's outline is taken for one along rectangles, which it is where the outline is one.
    /// </summary>
    Func<(double X, double Y), double> Place(GradientFill g, double w, double h, double shapeRotation, (double X, double Y) offset)
    {
        if (g.Angle is { } angle)
        {
            var frame = Matrix.Translate(offset.X, offset.Y);
            if (!g.RotateWithShape)
            {
                var quarter = g.Unturn is var (ua, ub, uc, ud) && Math.Abs(ua * ub) + Math.Abs(uc * ud) < 1e-9 ? new Matrix(ua, ub, uc, ud, 0, 0) : (Matrix?)null;
                var (bw, bh) = quarter is { } turned && Math.Abs(turned.A) <= 0.5 ? (h, w) : (w, h);
                frame = frame.Then(Matrix.Translate(w / 2, h / 2)).Then(quarter ?? Matrix.Rotate(-shapeRotation)).Then(Matrix.Translate(-bw / 2, -bh / 2));
                (w, h) = (bw, bh);
            }
            var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
            if (g.Scaled)
            {
                frame = frame.Then(Matrix.Scale(w, h));
                (w, h) = (1, 1);
            }
            var half = (Math.Abs(w * cos) + Math.Abs(h * sin)) / 2;
            var into = frame.Invert();
            return point =>
            {
                var (x, y) = into.Map(point);
                return ((x - w / 2) * cos + (y - h / 2) * sin) / (2 * half) + 0.5;
            };
        }
        if (g.Path is "rect" or "shape")
        {
            var (fl, ft, fr, fb) = g.FocusRect;
            var (tl, tt, tr, tb) = g.TileRect;
            static double Way(double at, double focus, double tile) => Math.Abs(tile - focus) < 1e-9 ? 0 : (at - focus) / (tile - focus);
            return point =>
            {
                var (x, y) = ((point.X - offset.X) / w, (point.Y - offset.Y) / h);
                return Math.Max(Math.Max(Way(x, fl, tl), Way(x, 1 - fr, 1 - tr)), Math.Max(Way(y, ft, tt), Way(y, 1 - fb, 1 - tb)));
            };
        }
        // The circle that grows out of the focus into the last one and goes through the point.
        var ((cx, cy), r, (fx, fy)) = Circles(g, w, h);
        var (ex, ey) = (cx - fx, cy - fy);
        var room = r * r - ex * ex - ey * ey;
        return point =>
        {
            var (dx, dy) = (point.X - offset.X - fx, point.Y - offset.Y - fy);
            var along = dx * ex + dy * ey;
            return (along + Math.Sqrt(Math.Max(0, along * along + room * (dx * dx + dy * dy)))) / Math.Max(room, 1e-9);
        };
    }

    /// <summary>Of colors along a line the first, the last and those that are not, to a step of a channel, on the way between their neighbours.</summary>
    static List<(double At, RgbColor Color)> Fewest(List<(double At, RgbColor Color)> all)
    {
        const double Step = 1 / 255.0;
        bool OnTheWay(int first, int last) => Enumerable.Range(first + 1, last - first - 1).All(k =>
        {
            var (a, b, c, t) = (all[first].Color, all[last].Color, all[k].Color, (all[k].At - all[first].At) / (all[last].At - all[first].At));
            return Math.Abs(a.R + (b.R - a.R) * t - c.R) < Step && Math.Abs(a.G + (b.G - a.G) * t - c.G) < Step
                   && Math.Abs(a.B + (b.B - a.B) * t - c.B) < Step && Math.Abs(a.A + (b.A - a.A) * t - c.A) < Step;
        });
        var kept = new List<(double At, RgbColor Color)> { all[0] };
        for (int first = 0, next; first < all.Count - 1; first = next)
        {
            for (next = first + 1; next + 1 < all.Count && OnTheWay(first, next + 1);)
                next++;
            kept.Add(all[next]);
        }
        return kept.TrueForAll(k => k.Color == kept[0].Color) ? [kept[0]] : kept;
    }

    static (double X, double Y) Between((double X, double Y) a, (double X, double Y) b, double t) => (a.X + (b.X - a.X) * t, a.Y + (b.Y - a.Y) * t);

    static double Distance((double X, double Y) a, (double X, double Y) b) => Math.Sqrt((a.X - b.X) * (a.X - b.X) + (a.Y - b.Y) * (a.Y - b.Y));
}
