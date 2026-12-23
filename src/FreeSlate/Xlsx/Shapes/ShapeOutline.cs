using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>A point of an outline a program draws: the corner of a line or a curve, or one of a curve's two others.</summary>
/// <param name="X">How far right it lies, in points on the sheet.</param>
/// <param name="Y">How far down.</param>
/// <param name="Curves">Whether it belongs to a curve, not to a straight line.</param>
/// <param name="Corner">Whether the outline may have a corner there; else it goes on smoothly.</param>
readonly record struct OutlineNode(double X, double Y, bool Curves, bool Corner);

/// <summary>What shapes are made of: the numbers their form can be adjusted by, the points of their outline, the places connectors dock at.</summary>
static class ShapeOutline
{
    static readonly XNamespace A = Dml.A;

    /// <summary>The adjustments of preset shapes that are angles, by their places from 0: macros see them in degrees, the others as parts of a side.</summary>
    static readonly Dictionary<string, int[]> Angles = new(StringComparer.Ordinal)
    {
        ["arc"] = [0, 1], ["blockArc"] = [0, 1], ["chord"] = [0, 1], ["pie"] = [0, 1], ["circularArrow"] = [1, 2, 3], ["leftCircularArrow"] = [1, 2, 3], ["leftRightCircularArrow"] = [1, 2, 3], ["mathNotEqual"] = [1],
    };

    static IReadOnlyList<Guide> Usual(XElement geometry) =>
        geometry.Name.LocalName == "prstGeom" ? PresetGeometries.Get((string?)geometry.Attribute("prst") ?? "")?.AdjustValues ?? [] : [.. (geometry.Element(A + "avLst")?.Elements(A + "gd") ?? []).Select(g => new Guide((string?)g.Attribute("name") ?? "", (string?)g.Attribute("fmla") ?? "val 0"))];

    static double Number(string formula) => formula.StartsWith("val ", StringComparison.Ordinal) && double.TryParse(formula.AsSpan(4), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : 0;

    static bool IsAngle(XElement geometry, int place) => Angles.TryGetValue((string?)geometry.Attribute("prst") ?? "", out var places) && places.Contains(place);

    /// <summary>The numbers a shape's form is adjusted by, as macros see them.</summary>
    public static IReadOnlyList<double> Adjustments(XElement? geometry)
    {
        if (geometry == null)
            return [];
        var said = geometry.Element(A + "avLst")?.Elements(A + "gd").ToDictionary(g => (string?)g.Attribute("name") ?? "", g => (string?)g.Attribute("fmla") ?? "", StringComparer.Ordinal) ?? [];
        return [.. Usual(geometry).Select((g, i) =>
        {
            var value = Number(said.GetValueOrDefault(g.Name, g.Formula));
            if (!IsAngle(geometry, i))
                return value / 100000;
            var angle = (value / 60000 % 360 + 360) % 360;
            return angle > 180 ? angle - 360 : angle;
        })];
    }

    public static void Adjust(XElement geometry, int place, double value)
    {
        var usual = Usual(geometry);
        var numbers = Adjustments(geometry);
        var list = geometry.Element(A + "avLst");
        if (list == null)
            geometry.AddFirst(list = new XElement(A + "avLst"));
        string Said(int i) => "val " + Dml.Text(IsAngle(geometry, i) ? ((i == place ? value : numbers[i]) % 360 + 360) % 360 * 60000 : (i == place ? value : numbers[i]) * 100000);
        list.ReplaceNodes(usual.Select((g, i) => new XElement(A + "gd", new XAttribute("name", g.Name), new XAttribute("fmla", Said(i)))));
    }

    // ---- Points

    static double Side(XElement path, string name) => Dml.Number(path, name, 0);

    /// <summary>The points of an outline of one's own, on the sheet; empty for a preset shape, of which macros know only how many there are.</summary>
    public static List<OutlineNode> Nodes(XElement geometry, double left, double top, double width, double height, out bool closed)
    {
        var found = new List<OutlineNode>();
        closed = false;
        if (geometry.Name.LocalName != "custGeom" || geometry.Element(A + "pathLst")?.Element(A + "path") is not { } path)
            return found;
        var (w, h) = (Side(path, "w"), Side(path, "h"));
        (double, double) Point(XElement point) => (left + (w > 0 ? Dml.Number(point, "x", 0) / w * width : Dml.Number(point, "x", 0) / 12700), top + (h > 0 ? Dml.Number(point, "y", 0) / h * height : Dml.Number(point, "y", 0) / 12700));
        foreach (var command in path.Elements())
        {
            var points = command.Elements(A + "pt").Select(Point).ToList();
            switch (command.Name.LocalName)
            {
                case "moveTo" when found.Count > 0:
                    return found;
                case "moveTo" or "lnTo" when points.Count == 1:
                    found.Add(new OutlineNode(points[0].Item1, points[0].Item2, false, command.Name.LocalName == "lnTo"));
                    break;
                case "cubicBezTo" when points.Count == 3:
                    found.AddRange(points.Select(p => new OutlineNode(p.Item1, p.Item2, true, true)));
                    break;
                case "close":
                    closed = true;
                    break;
            }
            if (found.Count > 100_000)
                break;
        }
        Tell(found, closed);
        return found;
    }

    /// <summary>
    /// Says which points are corners, as Excel tells them of a file, which does not (measured): neither the ends of an outline nor the points where a curve goes on as it came, but the ends of lines and
    /// where a curve breaks; the two points that bend a curve go with its end.
    /// </summary>
    static void Tell(List<OutlineNode> nodes, bool closed)
    {
        for (var i = 0; i < nodes.Count; i += i + 1 < nodes.Count && nodes[i + 1].Curves ? 3 : 1)
        {
            var isEnd = i == 0 || i == nodes.Count - 1 && (!closed || Math.Abs(nodes[i].X - nodes[0].X) + Math.Abs(nodes[i].Y - nodes[0].Y) < 1e-6);
            var corner = !isEnd && (!nodes[i].Curves || i + 1 >= nodes.Count || !nodes[i + 1].Curves || Breaks(nodes[i - 1], nodes[i], nodes[i + 1]));
            nodes[i] = nodes[i] with { Corner = corner };
            if (nodes[i].Curves && i >= 2)
                (nodes[i - 1], nodes[i - 2]) = (nodes[i - 1] with { Corner = corner }, nodes[i - 2] with { Corner = corner });
        }

        static bool Breaks(OutlineNode before, OutlineNode at, OutlineNode after)
        {
            var (ax, ay, bx, by) = (at.X - before.X, at.Y - before.Y, after.X - at.X, after.Y - at.Y);
            return Math.Abs(ax * by - ay * bx) > 0.02 * Math.Sqrt((ax * ax + ay * ay) * (bx * bx + by * by)) || ax * bx + ay * by < 0;
        }
    }

    /// <summary>The points a preset outline is drawn with, the last one where the first one is.</summary>
    public static List<OutlineNode> Drawn(XElement geometry, double left, double top, double width, double height, out bool closed)
    {
        var found = new List<OutlineNode>();
        closed = false;
        var definition = geometry.Name.LocalName == "prstGeom" ? PresetGeometries.Get((string?)geometry.Attribute("prst") ?? "") : GeometryDefinition.Parse(geometry);
        if (definition == null || GeometryEvaluator.Evaluate(definition, Math.Max(1, width * 12700), Math.Max(1, height * 12700)).Paths.FirstOrDefault() is not { } path)
            return found;
        foreach (var segment in path.Segments)
        {
            if (segment.Command == 'M' && found.Count > 0)
                break;
            closed |= segment.Command == 'Z';
            var values = segment.Values;
            // A path is given in pixels, of which there are 96 in an inch.
            if (segment.Command is 'M' or 'L' or 'C')
            {
                for (var i = 0; i + 1 < values.Length; i += 2)
                    found.Add(new OutlineNode(left + values[i] * 0.75, top + values[i + 1] * 0.75, segment.Command == 'C', segment.Command != 'M'));
            }
        }
        return found;
    }

    /// <summary>How many points the outline of a preset shape has: each line one, each curve three.</summary>
    public static int Count(XElement? geometry, double width, double height)
    {
        if (geometry == null)
            return 0;
        var definition = geometry.Name.LocalName == "prstGeom" ? PresetGeometries.Get((string?)geometry.Attribute("prst") ?? "") : GeometryDefinition.Parse(geometry);
        if (definition == null)
            return 0;
        var count = 0;
        foreach (var path in GeometryEvaluator.Evaluate(definition, Math.Max(1, width * 12700), Math.Max(1, height * 12700)).Paths)
        {
            var at = (X: 0.0, Y: 0.0);
            var first = at;
            foreach (var segment in path.Segments)
            {
                count += segment.Command switch { 'C' => 3, 'Q' => 2, 'Z' => Math.Abs(at.X - first.X) + Math.Abs(at.Y - first.Y) > 1e-6 ? 1 : 0, _ => 1 };
                at = segment.End ?? first;
                if (segment.Command == 'M')
                    first = at;
            }
        }
        return count;
    }

    /// <summary>An outline of points, with the box around it in points of the sheet. One that ends where it began is closed.</summary>
    public static (XElement Geometry, double Left, double Top, double Width, double Height) Make(IReadOnlyList<OutlineNode> nodes, bool closed, bool roomy = false)
    {
        // The box is that of what is drawn: a curve bulges less than its points say.
        var box = (Left: double.MaxValue, Top: double.MaxValue, Right: double.MinValue, Bottom: double.MinValue);
        void Take(double x, double y) => box = (Math.Min(box.Left, x), Math.Min(box.Top, y), Math.Max(box.Right, x), Math.Max(box.Bottom, y));
        foreach (var node in nodes)
        {
            if (!node.Curves || roomy)
                Take(node.X, node.Y);
        }
        for (var i = 0; i < nodes.Count; i++)
        {
            if (!nodes[i].Curves || i == 0 || i + 2 >= nodes.Count)
                continue;
            var (a, b, c, d) = (nodes[i - 1], nodes[i], nodes[i + 1], nodes[i + 2]);
            for (var k = 0; k <= 64; k++)
            {
                var t = k / 64.0;
                var u = 1 - t;
                Take(u * u * u * a.X + 3 * u * u * t * b.X + 3 * u * t * t * c.X + t * t * t * d.X, u * u * u * a.Y + 3 * u * u * t * b.Y + 3 * u * t * t * c.Y + t * t * t * d.Y);
            }
            i += 2;
        }
        long Emu(double value) => (long)Math.Round(value * 12700);
        var (left, top) = (Emu(box.Left), Emu(box.Top));
        var (width, height) = (Math.Max(1, Emu(box.Right) - left), Math.Max(1, Emu(box.Bottom) - top));
        XElement Point(OutlineNode node) => new(A + "pt", new XAttribute("x", Dml.Text(Emu(node.X) - left)), new XAttribute("y", Dml.Text(Emu(node.Y) - top)));
        var path = new XElement(A + "path", new XAttribute("w", Dml.Text(width)), new XAttribute("h", Dml.Text(height)));
        for (var i = 0; i < nodes.Count; i++)
        {
            if (i == 0)
                path.Add(new XElement(A + "moveTo", Point(nodes[0])));
            else if (nodes[i].Curves && i + 2 < nodes.Count)
            {
                path.Add(new XElement(A + "cubicBezTo", Point(nodes[i]), Point(nodes[i + 1]), Point(nodes[i + 2])));
                i += 2;
            }
            else
                path.Add(new XElement(A + "lnTo", Point(nodes[i])));
        }
        if (closed)
            path.Add(new XElement(A + "close"));
        var (right, bottom) = closed ? ("r", "b") : ("0", "0");
        var (l, t0) = closed ? ("l", "t") : ("0", "0");
        var geometry = new XElement(A + "custGeom", new XElement(A + "avLst"), new XElement(A + "gdLst"), new XElement(A + "ahLst"), new XElement(A + "cxnLst"),
            new XElement(A + "rect", new XAttribute("l", l), new XAttribute("t", t0), new XAttribute("r", right), new XAttribute("b", bottom)), new XElement(A + "pathLst", path));
        return (geometry, left / 12700.0, top / 12700.0, width / 12700.0, height / 12700.0);
    }

    // ---- Where connectors dock

    static readonly Lazy<Dictionary<string, XElement>> Definitions = new(() =>
    {
        using var stream = typeof(ShapeOutline).Assembly.GetManifestResourceStream("presetShapeDefinitions.xml") ?? throw new InvalidOperationException("The engine lacks its part presetShapeDefinitions.xml.");
        return XDocument.Load(stream).Root!.Elements().GroupBy(e => e.Name.LocalName).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
    });

    /// <summary>The places of a shape connectors dock at, in the order they are counted, as parts of its width and height and the direction a line leaves them in, in degrees clockwise from the right.</summary>
    public static IReadOnlyList<(double X, double Y, double Way)> Sites(XElement? geometry, double width, double height)
    {
        var definition = geometry == null ? null : geometry.Name.LocalName == "custGeom" ? geometry : Definitions.Value.GetValueOrDefault((string?)geometry.Attribute("prst") ?? "");
        XElement? Named(XElement? parent, string name) => parent?.Elements().FirstOrDefault(e => e.Name.LocalName == name);
        var sites = Named(definition, "cxnLst")?.Elements().Where(e => e.Name.LocalName == "cxn").ToList();
        if (sites is not { Count: > 0 } || definition == null)
            return [];
        // Each place is the beginning of a path of its own, which the geometry's own formulas give.
        var path = new XElement(A + "path", sites.Select(s => new XElement(A + "moveTo", new XElement(A + "pt", Named(s, "pos")?.Attributes()))));
        var asked = new XElement(definition.Name, Named(definition, "avLst"), Named(definition, "gdLst"), new XElement(A + "pathLst", path));
        var (w, h) = (Math.Max(1, width * 12700), Math.Max(1, height * 12700));
        var own = geometry!.Element(A + "avLst")?.Elements(A + "gd").Select(g => new Guide((string?)g.Attribute("name") ?? "", (string?)g.Attribute("fmla") ?? "")) ?? [];
        var points = GeometryEvaluator.Evaluate(GeometryDefinition.Parse(asked), w, h, own).Paths.SelectMany(p => p.Segments).ToList();
        double Way(XElement site) => (string?)site.Attribute("ang") switch
        {
            "cd4" => 90, "cd2" => 180, "3cd4" => 270, "0" or null => 0, { } text when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var angle) => angle / 60000, _ => 0,
        };
        return [.. points.Select((p, i) => (p.Values[0] * 9525 / w, p.Values[1] * 9525 / h, Way(sites[i])))];
    }
}
