using System.Globalization;
using FreeSlate.Html;

namespace FreeSlate.Metafiles;

/// <summary>
/// The path data of SVG (SVG 1.1, section 8.3), in which the scene's items hold their outlines, read into the few pieces a
/// metafile draws: beginnings of figures, lines, cubic curves and ends of figures, their points where a transform takes them.
/// </summary>
static class PathData
{
    /// <summary>M with a point, L with one, C with three, Z with none.</summary>
    public readonly record struct Piece(char Kind, (double X, double Y) First, (double X, double Y) Second = default, (double X, double Y) End = default);

    public static List<Piece> Read(string data, Matrix at)
    {
        var pieces = new List<Piece>();
        var place = 0;
        var (x, y, startX, startY) = (0.0, 0.0, 0.0, 0.0);
        // The control point a smooth curve goes on from, and what kind of curve it belongs to.
        var (controlX, controlY, before) = (0.0, 0.0, 'M');
        var command = 'M';
        (double, double) Map(double px, double py) => (at.A * px + at.C * py + at.E, at.B * px + at.D * py + at.F);
        void Curve(double ax, double ay, double bx, double by, double ex, double ey) => pieces.Add(new Piece('C', Map(ax, ay), Map(bx, by), Map(ex, ey)));

        while (Next(data, ref place) is var next && next != '\0')
        {
            if (char.IsAsciiLetter(next))
            {
                command = next;
                place++;
            }
            else if (command is 'Z' or 'z')
                throw new FormatException("A number follows the end of a figure.");
            var (relative, kind) = (char.IsAsciiLetterLower(command), char.ToUpperInvariant(command));
            var (ox, oy) = relative ? (x, y) : (0, 0);
            double Number() => PathData.Number(data, ref place);
            switch (kind)
            {
                case 'M':
                    (x, y) = (ox + Number(), oy + Number());
                    (startX, startY) = (x, y);
                    pieces.Add(new Piece('M', Map(x, y)));
                    // Further points of it are lines.
                    command = relative ? 'l' : 'L';
                    break;
                case 'L':
                    (x, y) = (ox + Number(), oy + Number());
                    pieces.Add(new Piece('L', Map(x, y)));
                    break;
                case 'H':
                    x = ox + Number();
                    pieces.Add(new Piece('L', Map(x, y)));
                    break;
                case 'V':
                    y = oy + Number();
                    pieces.Add(new Piece('L', Map(x, y)));
                    break;
                case 'C' or 'S':
                {
                    var (ax, ay) = kind == 'C' ? (ox + Number(), oy + Number()) : before is 'C' or 'S' ? (2 * x - controlX, 2 * y - controlY) : (x, y);
                    (controlX, controlY) = (ox + Number(), oy + Number());
                    var (ex, ey) = (ox + Number(), oy + Number());
                    Curve(ax, ay, controlX, controlY, ex, ey);
                    (x, y) = (ex, ey);
                    break;
                }
                case 'Q' or 'T':
                {
                    (controlX, controlY) = kind == 'Q' ? (ox + Number(), oy + Number()) : before is 'Q' or 'T' ? (2 * x - controlX, 2 * y - controlY) : (x, y);
                    var (ex, ey) = (ox + Number(), oy + Number());
                    // The cubic curve with the same course has its control points two thirds of the way to the one.
                    Curve(x + 2 * (controlX - x) / 3, y + 2 * (controlY - y) / 3, ex + 2 * (controlX - ex) / 3, ey + 2 * (controlY - ey) / 3, ex, ey);
                    (x, y) = (ex, ey);
                    break;
                }
                case 'A':
                {
                    var (rx, ry, turn, large, sweep) = (Math.Abs(Number()), Math.Abs(Number()), Number(), Flag(data, ref place), Flag(data, ref place));
                    var (ex, ey) = (ox + Number(), oy + Number());
                    if (rx == 0 || ry == 0)
                        pieces.Add(new Piece('L', Map(ex, ey)));
                    else
                        Arc((x, y), (ex, ey), rx, ry, turn * Math.PI / 180, large, sweep, Curve);
                    (x, y) = (ex, ey);
                    break;
                }
                case 'Z':
                    pieces.Add(new Piece('Z', default));
                    (x, y) = (startX, startY);
                    break;
                default:
                    throw new FormatException($"Path data has no command {command}.");
            }
            before = kind;
        }
        return pieces;
    }

    /// <summary>An ellipse as a figure of four curves; a quarter of a circle is a curve whose control points lie 0.5523 of the radius along its ends' tangents.</summary>
    public static List<Piece> Ellipse(double x, double y, double rx, double ry, Matrix at)
    {
        var pieces = new List<Piece> { new('M', (at.A * (x + rx) + at.C * y + at.E, at.B * (x + rx) + at.D * y + at.F)) };
        Quarters((x, y), rx, ry, 0, 0, 2 * Math.PI, (ax, ay, bx, by, ex, ey) => pieces.Add(new Piece('C',
            (at.A * ax + at.C * ay + at.E, at.B * ax + at.D * ay + at.F), (at.A * bx + at.C * by + at.E, at.B * bx + at.D * by + at.F), (at.A * ex + at.C * ey + at.E, at.B * ex + at.D * ey + at.F))));
        pieces.Add(new Piece('Z', default));
        return pieces;
    }

    /// <summary>
    /// An arc of an ellipse from one point to another. Its center: with the axes turned level and the radii made one, both
    /// ends lie on a circle of radius 1, whose center is on the line halfway between them, on the side the flags say.
    /// </summary>
    static void Arc((double X, double Y) from, (double X, double Y) to, double rx, double ry, double turn, bool large, bool sweep, Action<double, double, double, double, double, double> curve)
    {
        var (sin, cos) = Math.SinCos(turn);
        (double X, double Y) Unit((double X, double Y) p) => ((p.X * cos + p.Y * sin) / rx, (p.Y * cos - p.X * sin) / ry);
        var (a, b) = (Unit(from), Unit(to));
        var (dx, dy) = (b.X - a.X, b.Y - a.Y);
        var half = Math.Sqrt(dx * dx + dy * dy) / 2;
        if (half == 0)
            return;
        // Radii too small for the way are made as large as it needs.
        if (half > 1)
        {
            (rx, ry) = (rx * half, ry * half);
            (a, b) = (Unit(from), Unit(to));
            (dx, dy, half) = (b.X - a.X, b.Y - a.Y, 1);
        }
        var aside = Math.Sqrt(Math.Max(0, 1 - half * half)) / (2 * half) * (large == sweep ? -1 : 1);
        var (cx, cy) = ((a.X + b.X) / 2 - dy * aside, (a.Y + b.Y) / 2 + dx * aside);
        var (begin, end) = (Math.Atan2(a.Y - cy, a.X - cx), Math.Atan2(b.Y - cy, b.X - cx));
        if (sweep && end < begin)
            end += 2 * Math.PI;
        else if (!sweep && end > begin)
            end -= 2 * Math.PI;
        Quarters(((cx * rx) * cos - (cy * ry) * sin, (cx * rx) * sin + (cy * ry) * cos), rx, ry, turn, begin, end, curve);
    }

    static void Quarters((double X, double Y) center, double rx, double ry, double turn, double begin, double end, Action<double, double, double, double, double, double> curve)
    {
        var (sin, cos) = Math.SinCos(turn);
        (double X, double Y) At(double px, double py) => (center.X + px * rx * cos - py * ry * sin, center.Y + px * rx * sin + py * ry * cos);
        var count = Math.Max(1, (int)Math.Ceiling(Math.Abs(end - begin) / (Math.PI / 2) - 1e-9));
        var step = (end - begin) / count;
        // The curve touches the circle at its ends and in the middle.
        var reach = 4.0 / 3 * Math.Tan(step / 4);
        for (var i = 0; i < count; i++)
        {
            var (s1, c1) = Math.SinCos(begin + i * step);
            var (s2, c2) = Math.SinCos(begin + (i + 1) * step);
            var (first, second, last) = (At(c1 - reach * s1, s1 + reach * c1), At(c2 + reach * s2, s2 - reach * c2), At(c2, s2));
            curve(first.X, first.Y, second.X, second.Y, last.X, last.Y);
        }
    }

    /// <summary>The next character that is neither blank nor a comma; the end as 0.</summary>
    static char Next(string data, ref int place)
    {
        while (place < data.Length && (data[place] is ' ' or ',' or '\t' or '\n' or '\r'))
            place++;
        return place < data.Length ? data[place] : '\0';
    }

    static bool Flag(string data, ref int place)
    {
        var flag = Next(data, ref place);
        place++;
        return flag == '1';
    }

    static double Number(string data, ref int place)
    {
        Next(data, ref place);
        var from = place;
        var (point, exponent) = (false, false);
        for (; place < data.Length; place++)
        {
            var c = data[place];
            if (char.IsAsciiDigit(c) || c is '+' or '-' && (place == from || data[place - 1] is 'e' or 'E'))
                continue;
            if (c == '.' && !point && !exponent)
                point = true;
            else if (c is 'e' or 'E' && !exponent && place > from)
                exponent = true;
            else
                break;
        }
        return double.TryParse(data.AsSpan(from, place - from), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? value
            : throw new FormatException("Path data lacks a number.");
    }
}
