using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The icons of Excel's icon sets, drawn anew on a grid of 16 units: arrows, flags, lights, signs, symbols, ratings,
/// quarters, stars, triangles and boxes, in the colors Excel's own icons print in (f-icons).
/// </summary>
static class ConditionIcons
{
    const uint Red = 0xD65532, RedRim = 0x9D371B, Yellow = 0xEAC282, YellowRim = 0xA37F2A, Green = 0x68A490, GreenRim = 0x316E5A;
    const uint Gray = 0x808080, Dark = 0x505050, DarkRim = 0x2F2F2F, Silver = 0xB1B1B1, SilverRim = 0x717171;
    const uint Rose = 0xEDB2A3, RoseRim = 0xAF8174, Brick = 0xD86344, Blue = 0x4A7DB1, Empty = 0xB3B3B3, Pole = 0x727272, White = 0xFFFFFF;

    /// <summary>The shapes of an icon in the order they are drawn: their color and their path in CSS pixels, of which a pixel of the place and the size has so many.</summary>
    public static List<(uint Color, string Path)> Shapes(string set, int index, double x, double y, double size, double css)
    {
        var pen = new Pen(x, y, size / 16, css);
        var i = Math.Max(0, index);
        switch (set)
        {
            case "3Arrows":
                Arrow(pen, Pick(i, 180, 90, 0), Pick(i, Red, Yellow, Green));
                break;
            case "3ArrowsGray":
                Arrow(pen, Pick(i, 180, 90, 0), Gray);
                break;
            case "4Arrows":
                Arrow(pen, Pick(i, 180, 135, 45, 0), Pick(i, Red, Yellow, Yellow, Green));
                break;
            case "4ArrowsGray":
                Arrow(pen, Pick(i, 180, 135, 45, 0), Gray);
                break;
            case "5Arrows":
                Arrow(pen, Pick(i, 180, 135, 90, 45, 0), Pick(i, Red, Yellow, Yellow, Yellow, Green));
                break;
            case "5ArrowsGray":
                Arrow(pen, Pick(i, 180, 135, 90, 45, 0), Gray);
                break;
            case "3Flags":
                pen.Polygon(Pole, (3.4, 1.5), (4.6, 1.5), (4.6, 14.5), (3.4, 14.5));
                pen.Polygon(Pick(i, Red, Yellow, Green), (4.6, 2), (13.6, 5.3), (4.6, 8.6));
                break;
            case "3TrafficLights1":
                Light(pen, Pick(i, Red, Yellow, Green), Pick(i, RedRim, YellowRim, GreenRim), 7);
                break;
            case "3TrafficLights2":
                pen.Polygon(Dark, (2.6, 1), (13.4, 1), (15, 2.6), (15, 13.4), (13.4, 15), (2.6, 15), (1, 13.4), (1, 2.6));
                Light(pen, Pick(i, Red, Yellow, Green), Pick(i, RedRim, YellowRim, GreenRim), 4.6);
                break;
            case "3Signs":
                if (i == 0)
                {
                    pen.Polygon(RedRim, (8, 0.8), (15.2, 8), (8, 15.2), (0.8, 8));
                    pen.Polygon(Red, (8, 1.9), (14.1, 8), (8, 14.1), (1.9, 8));
                }
                else if (i == 1)
                {
                    pen.Polygon(YellowRim, (8, 1.2), (15.4, 14.4), (0.6, 14.4));
                    pen.Polygon(Yellow, (8, 2.7), (14.1, 13.6), (1.9, 13.6));
                }
                else
                    Light(pen, Green, GreenRim, 7);
                break;
            case "3Symbols":
                Light(pen, Pick(i, Red, Yellow, Green), Pick(i, RedRim, YellowRim, GreenRim), 7);
                Symbol(pen, i, White, 0.75);
                break;
            case "3Symbols2":
                Symbol(pen, i, Pick(i, Red, Yellow, Green), 1.15);
                break;
            case "4RedToBlack":
                Light(pen, Pick(i, Dark, Silver, Rose, Brick), Pick(i, DarkRim, SilverRim, RoseRim, RedRim), 7);
                break;
            case "4TrafficLights":
                Light(pen, Pick(i, Dark, Red, Yellow, Green), Pick(i, DarkRim, RedRim, YellowRim, GreenRim), 7);
                break;
            case "4Rating":
                Rating(pen, i + 1);
                break;
            case "5Rating":
                Rating(pen, i);
                break;
            case "5Quarters":
                pen.Circle(Dark, 8, 8, 7);
                pen.Circle(i >= 4 ? Dark : White, 8, 8, 6);
                if (i is > 0 and < 4)
                    pen.Pie(Dark, 8, 8, 6, 90 * i);
                break;
            case "3Stars":
                Star(pen, i);
                break;
            case "3Triangles":
                if (i == 0)
                    pen.Polygon(Red, (1.5, 4.5), (14.5, 4.5), (8, 12));
                else if (i == 1)
                    pen.Polygon(Yellow, (2, 6.5), (14, 6.5), (14, 9.5), (2, 9.5));
                else
                    pen.Polygon(Green, (1.5, 12), (14.5, 12), (8, 4.5));
                break;
            case "5Boxes":
                // Filled from the bottom left: bottom right, top left and top right follow.
                Box(pen, 1, 8.6, i >= 1);
                Box(pen, 8.6, 8.6, i >= 2);
                Box(pen, 1, 1, i >= 3);
                Box(pen, 8.6, 1, i >= 4);
                break;
        }
        return pen.Shapes;
    }

    static T Pick<T>(int index, params T[] items) => items[Math.Min(index, items.Length - 1)];

    /// <summary>An arrow pointing up, turned clockwise by an angle.</summary>
    static void Arrow(Pen pen, double angle, uint color)
    {
        (double, double)[] points = [(8, 1.5), (14.5, 8), (10.6, 8), (10.6, 14.5), (5.4, 14.5), (5.4, 8), (1.5, 8)];
        pen.Polygon(color, [.. points.Select(p => Turned(p, angle))]);
    }

    /// <summary>A point of the grid turned clockwise about its middle.</summary>
    static (double, double) Turned((double U, double V) point, double angle)
    {
        var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
        var (du, dv) = (point.U - 8, point.V - 8);
        return (8 + du * cos - dv * sin, 8 + du * sin + dv * cos);
    }

    static void Light(Pen pen, uint color, uint rim, double radius)
    {
        pen.Circle(rim, 8, 8, radius);
        pen.Circle(color, 8, 8, radius - 0.8);
    }

    /// <summary>A cross, an exclamation mark or a tick, by the icon's place, at a scale of the circled ones.</summary>
    static void Symbol(Pen pen, int index, uint color, double scale)
    {
        (double, double) At(double u, double v) => (8 + (u - 8) * scale, 8 + (v - 8) * scale);
        if (index == 0)
        {
            foreach (var angle in new[] { 45.0, -45.0 })
            {
                (double, double)[] bar = [(7, 2.6), (9, 2.6), (9, 13.4), (7, 13.4)];
                pen.Polygon(color, [.. bar.Select(p => Turned(At(p.Item1, p.Item2), angle))]);
            }
        }
        else if (index == 1)
        {
            pen.Polygon(color, At(6.9, 2.6), At(9.1, 2.6), At(8.8, 9.8), At(7.2, 9.8));
            pen.Polygon(color, At(6.9, 11.2), At(9.1, 11.2), At(9.1, 13.4), At(6.9, 13.4));
        }
        else
            pen.Polygon(color, At(3, 8.4), At(4.7, 6.7), At(6.9, 8.9), At(11.3, 4.5), At(13, 6.2), At(6.9, 12.3));
    }

    /// <summary>Four bars rising to the right, so many of them filled.</summary>
    static void Rating(Pen pen, int filled)
    {
        for (var k = 0; k < 4; k++)
        {
            var left = 1.2 + k * 3.6;
            var top = 11.2 - k * 3.2;
            pen.Polygon(k < filled ? Blue : Empty, (left, top), (left + 2.6, top), (left + 2.6, 14.8), (left, 14.8));
        }
    }

    static void Box(Pen pen, double u, double v, bool filled) =>
        pen.Polygon(filled ? Blue : Empty, (u, v), (u + 6.4, v), (u + 6.4, v + 6.4), (u, v + 6.4));

    /// <summary>A star: empty, half filled from the left, or full.</summary>
    static void Star(Pen pen, int index)
    {
        var outer = StarPoints(7.4, 3.2);
        var inner = StarPoints(6.1, 2.6);
        pen.Polygon(index == 0 ? SilverRim : YellowRim, outer);
        pen.Polygon(index >= 2 ? Yellow : White, inner);
        if (index == 1)
            pen.Polygon(Yellow, LeftHalf(inner));
    }

    static (double, double)[] StarPoints(double outer, double inner)
    {
        var points = new (double, double)[10];
        for (var k = 0; k < 10; k++)
        {
            var radius = k % 2 == 0 ? outer : inner;
            var angle = (-90 + 36 * k) * Math.PI / 180;
            points[k] = (8 + radius * Math.Cos(angle), 8.6 + radius * Math.Sin(angle));
        }
        return points;
    }

    /// <summary>The part of a polygon left of the grid's middle.</summary>
    static (double, double)[] LeftHalf((double U, double V)[] points)
    {
        var kept = new List<(double, double)>();
        for (var k = 0; k < points.Length; k++)
        {
            var (a, b) = (points[k], points[(k + 1) % points.Length]);
            if (a.U <= 8)
                kept.Add(a);
            if (a.U <= 8 != b.U <= 8)
                kept.Add((8, a.V + (b.V - a.V) * (8 - a.U) / (b.U - a.U)));
        }
        return [.. kept];
    }

    /// <summary>Paths in CSS pixels from points of the grid.</summary>
    sealed class Pen(double x, double y, double unit, double css)
    {
        public readonly List<(uint Color, string Path)> Shapes = [];

        string At(double u, double v) => Number((x + u * unit) * css) + " " + Number((y + v * unit) * css);

        static string Number(double value) => value.ToString("0.###", CultureInfo.InvariantCulture);

        public void Polygon(uint color, params (double U, double V)[] points)
        {
            if (points.Length < 3)
                return;
            var path = new StringBuilder("M ").Append(At(points[0].U, points[0].V));
            for (var k = 1; k < points.Length; k++)
                path.Append(" L ").Append(At(points[k].U, points[k].V));
            Shapes.Add((color, path.Append(" Z").ToString()));
        }

        public void Circle(uint color, double u, double v, double radius)
        {
            var r = Number(radius * unit * css);
            Shapes.Add((color, $"M {At(u - radius, v)} A {r} {r} 0 1 0 {At(u + radius, v)} A {r} {r} 0 1 0 {At(u - radius, v)} Z"));
        }

        /// <summary>A slice of a circle from twelve o'clock, clockwise through an angle below a full turn.</summary>
        public void Pie(uint color, double u, double v, double radius, double angle)
        {
            var r = Number(radius * unit * css);
            var (sin, cos) = Math.SinCos(angle * Math.PI / 180);
            var large = angle > 180 ? 1 : 0;
            Shapes.Add((color, $"M {At(u, v)} L {At(u, v - radius)} A {r} {r} 0 {large} 1 {At(u + radius * sin, v - radius * cos)} Z"));
        }
    }
}
