using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>Where a shape stands: its box before it is turned, in points, the turn about its middle clockwise in degrees, and whether it is mirrored.</summary>
readonly record struct OdfPlace(double X, double Y, double Width, double Height, double Turn = 0, bool FlipH = false, bool FlipV = false)
{
    /// <summary>The place a shape's attributes give it (svg:x, svg:width …, draw:transform).</summary>
    public static OdfPlace Of(XElement shape, double width = 0, double height = 0)
    {
        double Length(string name, double otherwise) => OdfUnits.Points((string?)shape.Attribute(OdfNs.Svg + name)) ?? otherwise;
        var (x, y, w, h) = (Length("x", 0), Length("y", 0), Length("width", width), Length("height", height));
        return ((string?)shape.Attribute(OdfNs.Draw + "transform")) is { Length: > 0 } transform ? Turned(new OdfPlace(x, y, w, h), OdfMatrix.Parse(transform)) : new OdfPlace(x, y, w, h);
    }

    /// <summary>A box moved by a matrix, as a box with a turn and mirrors: what a matrix leans is left upright.</summary>
    public static OdfPlace Turned(OdfPlace box, OdfMatrix m)
    {
        var across = Math.Sqrt(m.A * m.A + m.B * m.B);
        var determinant = m.A * m.D - m.B * m.C;
        if (across < 1e-9)
        {
            var (cx, cy) = m.Apply(box.X + box.Width / 2, box.Y + box.Height / 2);
            return box with { X = cx - box.Width / 2, Y = cy - box.Height / 2 };
        }
        var (width, height) = (box.Width * across, box.Height * Math.Abs(determinant) / across);
        var (x, y) = m.Apply(box.X + box.Width / 2, box.Y + box.Height / 2);
        var turn = Math.Atan2(m.B, m.A) * 180 / Math.PI;
        if (Math.Abs(turn) < 1e-4)
            turn = 0;
        return new OdfPlace(x - width / 2, y - height / 2, width, height, turn < 0 ? turn + 360 : turn, false, determinant < 0);
    }

    /// <summary>How far a transform moves what lies below the top of a shape to the right, for each unit it lies there, before the shape is mirrored and turned: 0 where it leans nothing.</summary>
    public static double Lean(XElement shape)
    {
        if ((string?)shape.Attribute(OdfNs.Draw + "transform") is not { Length: > 0 } transform)
            return 0;
        var m = OdfMatrix.Parse(transform);
        var lean = (m.A * m.C + m.B * m.D) / Math.Abs(m.A * m.D - m.B * m.C);
        return double.IsFinite(lean) && Math.Abs(lean) is > 0.002 and < 100 ? lean : 0;
    }

    public (double X, double Y) Middle => (X + Width / 2, Y + Height / 2);

    /// <summary>The turn about the middle of the box, as draw:transform says it beside svg:x and svg:y; null for none.</summary>
    public string? Turning
    {
        get
        {
            var (x, y) = Middle;
            return Turn == 0 ? null : $"translate({OdfUnits.PointText(-x)} {OdfUnits.PointText(-y)}) rotate({OdfUnits.Text(-Turn * Math.PI / 180, 8)}) translate({OdfUnits.PointText(x)} {OdfUnits.PointText(y)})";
        }
    }

    /// <summary>The box around the turned shape.</summary>
    public (double Left, double Top, double Right, double Bottom) Bounds
    {
        get
        {
            var (sin, cos) = Math.SinCos(Turn * Math.PI / 180);
            var (w, h) = ((Math.Abs(Width * cos) + Math.Abs(Height * sin)) / 2, (Math.Abs(Width * sin) + Math.Abs(Height * cos)) / 2);
            var (x, y) = Middle;
            return (x - w, y - h, x + w, y + h);
        }
    }

    /// <summary>The place as DrawingML's transform (a:xfrm, or another name).</summary>
    public XElement Transform(XName? name = null)
    {
        XNamespace a = Ns.A;
        var turn = (long)Math.Round(Turn * 60000) % 21600000;
        return new XElement(name ?? a + "xfrm",
            turn != 0 ? new XAttribute("rot", turn) : null, FlipH ? new XAttribute("flipH", 1) : null, FlipV ? new XAttribute("flipV", 1) : null,
            new XElement(a + "off", new XAttribute("x", OdfUnits.Emu(X)), new XAttribute("y", OdfUnits.Emu(Y))),
            new XElement(a + "ext", new XAttribute("cx", Math.Max(0, OdfUnits.Emu(Width))), new XAttribute("cy", Math.Max(0, OdfUnits.Emu(Height)))));
    }

    /// <summary>
    /// Brings places and sizes 32 bits do not hold back to the last ones they do, 59 meters away: Word and PowerPoint open no file with
    /// a larger number there (measured). On sheets they may be larger, for rows go farther down than that.
    /// </summary>
    public static void Hold(XElement drawn)
    {
        foreach (var element in drawn.Descendants())
        {
            if (element.Name.LocalName is "posOffset" or "off" or "ext" or "chOff" or "chExt" or "extent" or "effectExtent")
            {
                foreach (var side in element.Attributes().Where(a => a.Value.Length > 9))
                {
                    if (Near(side.Value) is { } near)
                        side.Value = near;
                }
                if (!element.HasElements && element.Value.Length > 9 && Near(element.Value) is { } offset)
                    element.Value = offset;
            }
        }
        static string? Near(string value) => long.TryParse(value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number) && number != Math.Clamp(number, int.MinValue, int.MaxValue)
            ? Math.Clamp(number, int.MinValue, int.MaxValue).ToString(CultureInfo.InvariantCulture) : null;
    }
}

/// <summary>A transformation of the page, y downwards: x' = A x + C y + E, y' = B x + D y + F.</summary>
readonly record struct OdfMatrix(double A, double B, double C, double D, double E, double F)
{
    public static readonly OdfMatrix Identity = new(1, 0, 0, 1, 0, 0);

    public (double X, double Y) Apply(double x, double y) => (A * x + C * y + E, B * x + D * y + F);

    /// <summary>This one first, the other after it.</summary>
    public OdfMatrix Then(OdfMatrix o) => new(o.A * A + o.C * B, o.B * A + o.D * B, o.A * C + o.C * D, o.B * C + o.D * D, o.A * E + o.C * F + o.E, o.B * E + o.D * F + o.F);

    /// <summary>
    /// The functions of draw:transform, the first one first. A turn is counted against the clock and in radians, as the
    /// programs write it, whatever the words of the standard; lengths have their units.
    /// </summary>
    public static OdfMatrix Parse(string text)
    {
        var result = Identity;
        var at = 0;
        while (at < text.Length)
        {
            var open = text.IndexOf('(', at);
            if (open < 0)
                break;
            var close = text.IndexOf(')', open);
            if (close < 0)
                break;
            var name = text[at..open].Trim().Trim(',').Trim();
            var arguments = text[(open + 1)..close].Split([' ', ',', '\t', '\n', '\r'], StringSplitOptions.RemoveEmptyEntries);
            double Number(int i, double otherwise = 0) => i < arguments.Length ? OdfUnits.Number(arguments[i]) ?? otherwise : otherwise;
            double Length(int i, double otherwise = 0) => i < arguments.Length ? OdfUnits.Points(arguments[i]) ?? otherwise : otherwise;
            double Angle(int i) => i < arguments.Length ? arguments[i].EndsWith("deg", StringComparison.Ordinal) || arguments[i].EndsWith("rad", StringComparison.Ordinal)
                ? (OdfUnits.Degrees(arguments[i]) ?? 0) * Math.PI / 180 : Number(i) : 0;
            var step = name switch
            {
                "rotate" => Rotation(-Angle(0)),
                "translate" => new OdfMatrix(1, 0, 0, 1, Length(0), Length(1)),
                "scale" => new OdfMatrix(Number(0, 1), 0, 0, Number(1, Number(0, 1)), 0, 0),
                "skewX" => new OdfMatrix(1, 0, Math.Tan(-Angle(0)), 1, 0, 0),
                "skewY" => new OdfMatrix(1, Math.Tan(-Angle(0)), 0, 1, 0, 0),
                "matrix" => new OdfMatrix(Number(0, 1), Number(1), Number(2), Number(3, 1), Length(4), Length(5)),
                _ => Identity,
            };
            if (double.IsFinite(step.A + step.B + step.C + step.D + step.E + step.F))
                result = result.Then(step);
            at = close + 1;
        }
        return result;
    }

    static OdfMatrix Rotation(double angle)
    {
        var (sin, cos) = Math.SinCos(angle);
        return new OdfMatrix(cos, sin, -sin, cos, 0, 0);
    }
}

/// <summary>A path of lines and curves, its points in a space of its own.</summary>
sealed class OdfPath
{
    public enum Step
    {
        Move, Line, Curve, Close,
    }

    /// <summary>One path with one kind of filling.</summary>
    public sealed class Part
    {
        public List<(Step Step, double[] Points)> Steps { get; } = [];
        public bool NoFill { get; set; }
        public bool NoStroke { get; set; }

        /// <summary>"darken", "darkenLess", "lighten" or "lightenLess"; null for the shape's own.</summary>
        public string? Shade { get; set; }
    }

    public List<Part> Parts { get; } = [new()];

    Part Last => Parts[^1];

    public (double X, double Y) At { get; private set; }

    (double X, double Y) start;

    public void Move(double x, double y)
    {
        Last.Steps.Add((Step.Move, [x, y]));
        start = At = (x, y);
    }

    public void Line(double x, double y)
    {
        if (Last.Steps.Count == 0)
            Move(At.X, At.Y);
        Last.Steps.Add((Step.Line, [x, y]));
        At = (x, y);
    }

    public void Curve(double x1, double y1, double x2, double y2, double x, double y)
    {
        if (Last.Steps.Count == 0)
            Move(At.X, At.Y);
        Last.Steps.Add((Step.Curve, [x1, y1, x2, y2, x, y]));
        At = (x, y);
    }

    public void Quadratic(double x1, double y1, double x, double y)
    {
        var (x0, y0) = At;
        Curve(x0 + (x1 - x0) * 2 / 3, y0 + (y1 - y0) * 2 / 3, x + (x1 - x) * 2 / 3, y + (y1 - y) * 2 / 3, x, y);
    }

    public void Close()
    {
        if (Last.Steps.Count == 0 || Last.Steps[^1].Step == Step.Close)
            return;
        Last.Steps.Add((Step.Close, []));
        At = start;
    }

    /// <summary>Begins a path of its own.</summary>
    public void Next()
    {
        if (Last.Steps.Count > 0)
            Parts.Add(new Part());
    }

    public Part Current => Last;

    /// <summary>An arc of an ellipse from an angle over so much more, in radians, clockwise on the page where the sweep is positive; a line leads to where it begins.</summary>
    public void Arc(double cx, double cy, double rx, double ry, double from, double sweep, bool move)
    {
        (double X, double Y) On(double angle) => (cx + rx * Math.Cos(angle), cy + ry * Math.Sin(angle));
        var (x, y) = On(from);
        if (move)
            Move(x, y);
        else if (Last.Steps.Count == 0)
            Move(x, y);
        else if (Math.Abs(At.X - x) > 1e-6 * (1 + Math.Abs(x)) || Math.Abs(At.Y - y) > 1e-6 * (1 + Math.Abs(y)))
            Line(x, y);
        var pieces = Math.Max(1, (int)Math.Ceiling(Math.Abs(sweep) / (Math.PI / 2) - 1e-9));
        var step = sweep / pieces;
        var k = 4.0 / 3 * Math.Tan(step / 4);
        for (var i = 0; i < pieces; i++)
        {
            var (a, b) = (from + i * step, from + (i + 1) * step);
            var (p, q) = (On(a), On(b));
            Curve(p.X - k * rx * Math.Sin(a), p.Y + k * ry * Math.Cos(a), q.X + k * rx * Math.Sin(b), q.Y - k * ry * Math.Cos(b), q.X, q.Y);
        }
    }

    /// <summary>The points of draw:points or a pair list.</summary>
    public static List<(double X, double Y)> Points(string? text)
    {
        var numbers = (text ?? "").Split([' ', ',', '\n', '\r', '\t'], StringSplitOptions.RemoveEmptyEntries);
        var result = new List<(double, double)>();
        for (var i = 0; i + 1 < numbers.Length; i += 2)
        {
            if (OdfUnits.Number(numbers[i]) is { } x && OdfUnits.Number(numbers[i + 1]) is { } y)
                result.Add((x, y));
        }
        return result;
    }

    /// <summary>A path as SVG writes it (svg:d).</summary>
    public static OdfPath Svg(string text)
    {
        var path = new OdfPath();
        var at = 0;
        var command = ' ';
        (double X, double Y) control = (0, 0);
        var previous = ' ';
        while (true)
        {
            Skip();
            if (at >= text.Length)
                break;
            if (char.IsAsciiLetter(text[at]))
                command = text[at++];
            else if (command == ' ')
                break;
            else if (command == 'M')
                command = 'L';
            else if (command == 'm')
                command = 'l';
            var relative = char.IsAsciiLetterLower(command);
            var (ox, oy) = relative ? path.At : (0, 0);
            var (sx, sy) = path.At;
            var kind = char.ToUpperInvariant(command);
            if (kind == 'Z')
            {
                path.Close();
                previous = kind;
                command = ' ';
                Skip();
                if (at < text.Length && !char.IsAsciiLetter(text[at]))
                    break;
                continue;
            }
            var count = kind switch { 'M' or 'L' or 'T' => 2, 'H' or 'V' => 1, 'C' => 6, 'S' or 'Q' => 4, 'A' => 7, _ => 0 };
            if (count == 0)
                break;
            var n = new double[count];
            var good = true;
            for (var i = 0; i < count && good; i++)
                good = Number(kind == 'A' && i is 3 or 4 && kind == 'A', out n[i]);
            if (!good)
                break;
            switch (kind)
            {
                case 'M':
                    path.Move(ox + n[0], oy + n[1]);
                    break;
                case 'L':
                    path.Line(ox + n[0], oy + n[1]);
                    break;
                case 'H':
                    path.Line(ox + n[0], sy);
                    break;
                case 'V':
                    path.Line(sx, oy + n[0]);
                    break;
                case 'C':
                    control = (ox + n[2], oy + n[3]);
                    path.Curve(ox + n[0], oy + n[1], control.X, control.Y, ox + n[4], oy + n[5]);
                    break;
                case 'S':
                    var first = previous is 'C' or 'S' ? (2 * sx - control.X, 2 * sy - control.Y) : (sx, sy);
                    control = (ox + n[0], oy + n[1]);
                    path.Curve(first.Item1, first.Item2, control.X, control.Y, ox + n[2], oy + n[3]);
                    break;
                case 'Q':
                    control = (ox + n[0], oy + n[1]);
                    path.Quadratic(control.X, control.Y, ox + n[2], oy + n[3]);
                    break;
                case 'T':
                    control = previous is 'Q' or 'T' ? (2 * sx - control.X, 2 * sy - control.Y) : (sx, sy);
                    path.Quadratic(control.X, control.Y, ox + n[0], oy + n[1]);
                    break;
                case 'A':
                    path.SvgArc(n[0], n[1], n[2], n[3] != 0, n[4] != 0, ox + n[5], oy + n[6]);
                    break;
            }
            previous = kind;
        }
        return path;

        void Skip()
        {
            while (at < text.Length && (char.IsWhiteSpace(text[at]) || text[at] == ','))
                at++;
        }

        bool Number(bool flag, out double value)
        {
            Skip();
            value = 0;
            if (flag)
            {
                if (at >= text.Length || text[at] is not ('0' or '1'))
                    return false;
                value = text[at++] - '0';
                return true;
            }
            var begin = at;
            if (at < text.Length && text[at] is '-' or '+')
                at++;
            var (point, digits) = (false, false);
            while (at < text.Length)
            {
                if (char.IsAsciiDigit(text[at]))
                    digits = true;
                else if (text[at] == '.' && !point)
                    point = true;
                else if (text[at] is 'e' or 'E' && digits && at + 1 < text.Length && (char.IsAsciiDigit(text[at + 1]) || text[at + 1] is '-' or '+' && at + 2 < text.Length && char.IsAsciiDigit(text[at + 2])))
                {
                    at += 2;
                    while (at < text.Length && char.IsAsciiDigit(text[at]))
                        at++;
                    break;
                }
                else
                    break;
                at++;
            }
            return double.TryParse(text.AsSpan(begin, at - begin), NumberStyles.Float, CultureInfo.InvariantCulture, out value) && double.IsFinite(value);
        }
    }

    /// <summary>An arc given by its ends (SVG 1.1, F.6.5).</summary>
    void SvgArc(double rx, double ry, double turn, bool large, bool clockwise, double x, double y)
    {
        var (x0, y0) = At;
        (rx, ry) = (Math.Abs(rx), Math.Abs(ry));
        if (rx < 1e-12 || ry < 1e-12 || Math.Abs(x - x0) + Math.Abs(y - y0) < 1e-12)
        {
            Line(x, y);
            return;
        }
        var (sin, cos) = Math.SinCos(turn * Math.PI / 180);
        var (dx, dy) = ((x0 - x) / 2, (y0 - y) / 2);
        var (px, py) = (cos * dx + sin * dy, cos * dy - sin * dx);
        var over = px * px / (rx * rx) + py * py / (ry * ry);
        if (over > 1)
            (rx, ry) = (rx * Math.Sqrt(over), ry * Math.Sqrt(over));
        var below = rx * rx * py * py + ry * ry * px * px;
        var factor = Math.Sqrt(Math.Max(0, (rx * rx * ry * ry - below) / below)) * (large == clockwise ? -1 : 1);
        var (mx, my) = (factor * rx * py / ry, -factor * ry * px / rx);
        var (cx, cy) = (cos * mx - sin * my + (x0 + x) / 2, sin * mx + cos * my + (y0 + y) / 2);
        var from = Math.Atan2((py - my) / ry, (px - mx) / rx);
        var sweep = Math.Atan2((-py - my) / ry, (-px - mx) / rx) - from;
        if (clockwise && sweep < 0)
            sweep += 2 * Math.PI;
        else if (!clockwise && sweep > 0)
            sweep -= 2 * Math.PI;
        var unit = new OdfPath();
        unit.Arc(0, 0, rx, ry, from, sweep, move: true);
        foreach (var (step, p) in unit.Last.Steps)
        {
            if (step != Step.Curve)
                continue;
            (double X, double Y) Out(double u, double v) => (cos * u - sin * v + cx, sin * u + cos * v + cy);
            var (a, b, c) = (Out(p[0], p[1]), Out(p[2], p[3]), Out(p[4], p[5]));
            Curve(a.X, a.Y, b.X, b.Y, c.X, c.Y);
        }
    }

    /// <summary>The box around all points, the curves' control points taken as points.</summary>
    public (double Left, double Top, double Right, double Bottom)? Bounds()
    {
        var (l, t, r, b) = (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
        foreach (var part in Parts)
        {
            foreach (var (_, p) in part.Steps)
            {
                for (var i = 0; i + 1 < p.Length; i += 2)
                    (l, t, r, b) = (Math.Min(l, p[i]), Math.Min(t, p[i + 1]), Math.Max(r, p[i]), Math.Max(b, p[i + 1]));
            }
        }
        return l > r ? null : (l, t, r, b);
    }

    /// <summary>The path as a geometry of DrawingML (a:custGeom) for a shape of a size, its points moved and scaled into the shape.</summary>
    /// <param name="width">The shape's width in points.</param>
    /// <param name="map">Where a point of the path lies in the shape, in points.</param>
    /// <param name="text">The box of the text in points; the whole shape where null.</param>
    public XElement Custom(double width, double height, Func<double, double, (double X, double Y)> map, (double Left, double Top, double Right, double Bottom)? text = null,
        IEnumerable<(double X, double Y)>? sites = null)
    {
        XNamespace a = Ns.A;
        var (w, h) = (Math.Max(1, OdfUnits.Emu(width)), Math.Max(1, OdfUnits.Emu(height)));
        var paths = new XElement(a + "pathLst");
        XElement Point(double x, double y)
        {
            var (px, py) = map(x, y);
            return new XElement(a + "pt", new XAttribute("x", Emu(px)), new XAttribute("y", Emu(py)));
        }
        static long Emu(double points) => OdfUnits.Emu(double.IsFinite(points) ? Math.Clamp(points, -1e7, 1e7) : 0);
        foreach (var part in Parts)
        {
            if (part.Steps.Count == 0)
                continue;
            var path = new XElement(a + "path", new XAttribute("w", w), new XAttribute("h", h),
                part.NoFill ? new XAttribute("fill", "none") : part.Shade != null ? new XAttribute("fill", part.Shade) : null, part.NoStroke ? new XAttribute("stroke", 0) : null);
            foreach (var (step, p) in part.Steps)
            {
                path.Add(step switch
                {
                    Step.Move => new XElement(a + "moveTo", Point(p[0], p[1])),
                    Step.Line => new XElement(a + "lnTo", Point(p[0], p[1])),
                    Step.Curve => new XElement(a + "cubicBezTo", Point(p[0], p[1]), Point(p[2], p[3]), Point(p[4], p[5])),
                    _ => new XElement(a + "close"),
                });
            }
            paths.Add(path);
        }
        var guides = new XElement(a + "gdLst");
        var connections = new XElement(a + "cxnLst");
        string Guide(string name, long value, long of, string side)
        {
            guides.Add(new XElement(a + "gd", new XAttribute("name", name), new XAttribute("fmla", string.Create(CultureInfo.InvariantCulture, $"*/ {side} {value} {of}"))));
            return name;
        }
        var number = 0;
        foreach (var (x, y) in sites ?? [])
        {
            var (px, py) = map(x, y);
            var i = number++;
            // The side it lies nearest to is the one a connector leaves by.
            var reach = new[] { ("3cd4", py), ("cd4", height - py), ("cd2", px), ("0", width - px) }.MinBy(s => Math.Round(Math.Abs(s.Item2), 1)).Item1;
            connections.Add(new XElement(a + "cxn", new XAttribute("ang", reach), new XElement(a + "pos",
                new XAttribute("x", Guide("cx" + i.ToString(CultureInfo.InvariantCulture), Emu(px), w, "w")), new XAttribute("y", Guide("cy" + i.ToString(CultureInfo.InvariantCulture), Emu(py), h, "h")))));
            if (number > 200)
                break;
        }
        // Every shape can be held in the middle of its sides.
        if (number == 0 && paths.Elements().Any(p => (string?)p.Attribute("fill") != "none"))
        {
            foreach (var (angle, x, y) in new[] { ("3cd4", "hc", "t"), ("cd2", "l", "vc"), ("cd4", "hc", "b"), ("0", "r", "vc") })
                connections.Add(new XElement(a + "cxn", new XAttribute("ang", angle), new XElement(a + "pos", new XAttribute("x", x), new XAttribute("y", y))));
        }
        var box = text is { } t && (Math.Abs(t.Left) > 0.05 || Math.Abs(t.Top) > 0.05 || Math.Abs(t.Right - width) > 0.05 || Math.Abs(t.Bottom - height) > 0.05)
            ? new XElement(a + "rect", new XAttribute("l", Guide("il", Emu(t.Left), w, "w")), new XAttribute("t", Guide("it", Emu(t.Top), h, "h")),
                new XAttribute("r", Guide("ir", Emu(t.Right), w, "w")), new XAttribute("b", Guide("ib", Emu(t.Bottom), h, "h")))
            : new XElement(a + "rect", new XAttribute("l", "l"), new XAttribute("t", "t"), new XAttribute("r", "r"), new XAttribute("b", "b"));
        return new XElement(a + "custGeom", new XElement(a + "avLst"), guides, new XElement(a + "ahLst"), connections, box, paths);
    }
}
