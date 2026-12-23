using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// Whether the mouse meets an object as it is drawn: a shape by its outline, not by the box around it, so that the corner
/// beside an oval belongs to the cells; one without a fill, and a line, only near its line. How near was measured with
/// clicks in Excel's window at 100 and 200 percent: a hollow shape is met 8 pixels inside its line and 9 outside, a line
/// across to its direction as far but not a pixel beyond its ends, a filled shape up to 6 pixels beside it, a picture up to
/// 8; at 200 percent a pixel more but for the picture, as the line itself is thicker. Places are the middles of pixels.
/// </summary>
static class ShapeHits
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const double EmuPerPixel = 9525;

    /// <summary>How many pixels of the screen beside the edge of a line the mouse still meets it, and beside a filled shape.</summary>
    const double Near = 8.25, Beside = 5.5;

    /// <summary>How far beside the box of an object the mouse can meet it, but for the thickness of its line.</summary>
    public const double Reach = Near;

    /// <summary>Whether a place meets an object whose frame is given in pixels; <paramref name="zoom"/> is how many of them a pixel at 100 percent is.</summary>
    public static bool Meets(XElement shape, ObjectFrame frame, double x, double y, double zoom)
    {
        var look = shape.Name.LocalName is "sp" or "cxnSp" ? shape.Elements().FirstOrDefault(e => e.Name.LocalName == "spPr") : null;
        // Half the line at 100 percent; one the shape does not say is a point thick as Excel's own are.
        var half = look == null ? 0 : (SheetSections.Number(look.Element(A + "ln"), "w") ?? 12700) / EmuPerPixel / 2;
        if (!frame.Holds(x, y, Near + half * zoom))
            return false;
        if (look == null)
            return true;
        var outline = look.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom");
        GeometryDefinition? definition;
        List<Guide>? adjusted = null;
        if (outline is { Name.LocalName: "custGeom" })
            definition = GeometryDefinition.Parse(outline);
        else
        {
            definition = PresetGeometries.Get((string?)outline?.Attribute("prst") ?? "rect");
            adjusted = outline?.Element(A + "avLst")?.Elements(A + "gd").Select(g => new Guide((string?)g.Attribute("name") ?? "", (string?)g.Attribute("fmla") ?? "val 0")).ToList();
        }
        if (definition == null || definition.Paths.Count == 0)
            return true;
        // The outline is worked out at 100 percent, where its numbers are those of the file.
        var (inX, inY) = frame.Local(x, y);
        (inX, inY) = (inX / zoom, inY / zoom);
        var geometry = GeometryEvaluator.Evaluate(definition, frame.Width / zoom * EmuPerPixel, frame.Height / zoom * EmuPerPixel, adjusted);
        var filled = shape.Name.LocalName == "sp" && Filled(shape, look);
        var near = half + (filled ? Beside : Near) / zoom;
        foreach (var path in geometry.Paths)
        {
            var (inside, distance) = Around(path.Segments, inX, inY);
            if (filled && inside && path.Fill != "none" || distance <= near)
                return true;
        }
        // The text of an unfilled shape is met too.
        return !filled && HasText(shape) && inX >= geometry.TextLeft && inX <= geometry.TextRight && inY >= geometry.TextTop && inY <= geometry.TextBottom && TextMet(shape, geometry, inY, Near / zoom);
    }

    /// <summary>Whether a shape has a fill: its own, or that of its style.</summary>
    static bool Filled(XElement shape, XElement look) =>
        look.Elements().FirstOrDefault(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "pattFill" or "blipFill" or "grpFill") is { } fill ? fill.Name.LocalName != "noFill"
            : shape.Elements().FirstOrDefault(e => e.Name.LocalName == "style")?.Element(A + "fillRef")?.Attribute("idx")?.Value is { } index && index != "0";

    static bool HasText(XElement shape) => shape.Elements().FirstOrDefault(e => e.Name.LocalName == "txBody")?.Descendants(A + "t").Any(t => t.Value.Length > 0) == true;

    /// <summary>Whether a height is that of a shape's lines, as many as it has paragraphs: along the whole of them, also beside their words (measured).</summary>
    static bool TextMet(XElement shape, EvaluatedGeometry geometry, double y, double near)
    {
        var body = shape.Elements().First(e => e.Name.LocalName == "txBody");
        double height = 0;
        foreach (var paragraph in body.Elements(A + "p"))
            height += (paragraph.Descendants().Where(e => e.Name.LocalName is "rPr" or "endParaRPr").Select(e => SheetSections.Number(e, "sz")).Max() ?? 1100) / 100 * 1.2 * 4 / 3;
        var properties = body.Element(A + "bodyPr");
        double Inset(string name) => (SheetSections.Number(properties, name) ?? 45720) / EmuPerPixel;
        var (top, bottom) = (geometry.TextTop + Inset("tIns"), geometry.TextBottom - Inset("bIns"));
        var from = (string?)properties?.Attribute("anchor") switch { "ctr" => (top + bottom - height) / 2, "b" => bottom - height, _ => top };
        return y >= from - near && y <= from + height + near;
    }

    /// <summary>Whether a place lies within an outline, which counts as closed, and how far it is from its line.</summary>
    static (bool Inside, double Distance) Around(List<PathSegment> segments, double x, double y)
    {
        var (winding, distance) = (0, double.PositiveInfinity);
        (double X, double Y) start = default, at = default;
        // A line ends where it ends; along it nothing of it is met beyond.
        var open = segments.Count == 2 && segments[1].Command == 'L';
        void Line((double X, double Y) from, (double X, double Y) to, bool drawn)
        {
            if (from.Y <= y != to.Y <= y && (to.X - from.X) * (y - from.Y) / (to.Y - from.Y) + from.X > x)
                winding += to.Y > from.Y ? 1 : -1;
            if (!drawn)
                return;
            var (dx, dy) = (to.X - from.X, to.Y - from.Y);
            var length = dx * dx + dy * dy;
            var part = length > 0 ? ((x - from.X) * dx + (y - from.Y) * dy) / length : 0;
            if (open && part is < 0 or > 1)
                return;
            part = Math.Clamp(part, 0, 1);
            distance = Math.Min(distance, Math.Sqrt(Math.Pow(from.X + part * dx - x, 2) + Math.Pow(from.Y + part * dy - y, 2)));
        }
        const int Pieces = 16;
        foreach (var segment in segments)
        {
            var v = segment.Values;
            switch (segment.Command)
            {
                case 'M':
                    Line(at, start, false);
                    start = at = (v[0], v[1]);
                    break;
                case 'L':
                    Line(at, (v[0], v[1]), true);
                    at = (v[0], v[1]);
                    break;
                case 'Q' or 'C':
                    var from = at;
                    for (var i = 1; i <= Pieces; i++)
                    {
                        var t = i / (double)Pieces;
                        var u = 1 - t;
                        var to = segment.Command == 'Q'
                            ? (u * u * from.X + 2 * u * t * v[0] + t * t * v[2], u * u * from.Y + 2 * u * t * v[1] + t * t * v[3])
                            : (u * u * u * from.X + 3 * u * u * t * v[0] + 3 * u * t * t * v[2] + t * t * t * v[4], u * u * u * from.Y + 3 * u * u * t * v[1] + 3 * u * t * t * v[3] + t * t * t * v[5]);
                        Line(at, to, true);
                        at = to;
                    }
                    break;
                case 'A':
                    foreach (var to in Arc(at, v, 2 * Pieces))
                    {
                        Line(at, to, true);
                        at = to;
                    }
                    break;
                case 'Z':
                    Line(at, start, true);
                    at = start;
                    break;
            }
        }
        Line(at, start, false);
        return (winding != 0, distance);
    }

    /// <summary>
    /// Places along an elliptical arc given as SVG gives it, by its end, its radii and which of the four arcs it is: the
    /// middle of its ellipse follows from the two ends lying on it.
    /// </summary>
    static IEnumerable<(double X, double Y)> Arc((double X, double Y) from, double[] v, int pieces)
    {
        var (rx, ry, large, sweep, end) = (Math.Abs(v[0]), Math.Abs(v[1]), v[3] != 0, v[4] != 0, (X: v[5], Y: v[6]));
        if (rx == 0 || ry == 0)
        {
            yield return end;
            yield break;
        }
        // On a circle of radius 1: half the chord, and how far the middle lies from the chord's.
        var (hx, hy) = ((end.X - from.X) / rx / 2, (end.Y - from.Y) / ry / 2);
        var half = Math.Sqrt(hx * hx + hy * hy);
        if (half == 0)
            yield break;
        var grow = Math.Max(1, half);
        (rx, ry, hx, hy, half) = (rx * grow, ry * grow, hx / grow, hy / grow, half / grow);
        var away = Math.Sqrt(Math.Max(0, 1 - half * half)) * (large == sweep ? -1 : 1);
        var (cx, cy) = (from.X / rx + hx - hy / half * away, from.Y / ry + hy + hx / half * away);
        var (first, last) = (Math.Atan2(from.Y / ry - cy, from.X / rx - cx), Math.Atan2(end.Y / ry - cy, end.X / rx - cx));
        var turn = last - first;
        if (sweep && turn < 0)
            turn += 2 * Math.PI;
        else if (!sweep && turn > 0)
            turn -= 2 * Math.PI;
        for (var i = 1; i <= pieces; i++)
        {
            var (sin, cos) = Math.SinCos(first + turn * i / pieces);
            yield return ((cx + cos) * rx, (cy + sin) * ry);
        }
    }
}
