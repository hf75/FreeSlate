using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>The connectors of a presentation: lines that hold on to shapes, straight, bent or curved.</summary>
sealed partial class OdfPresentation
{
    /// <summary>A connector: a straight one, one around corners, or a curved one, with the shapes it holds on to.</summary>
    XElement Connector(XElement connector, Sheet sheet, XElement? click)
    {
        var look = Unfilled(LookOf(connector, sheet.Master));
        var (x1, y1, x2, y2) = (Length(connector, "x1"), Length(connector, "y1"), Length(connector, "x2"), Length(connector, "y2"));
        // Office turns the box its connector spans about its middle.
        var turn = Said(connector, "transform") is { } transform ? OdfMatrix.Parse(transform) : OdfMatrix.Identity;
        ((x1, y1), (x2, y2)) = (turn.Apply(x1, y1), turn.Apply(x2, y2));
        var kind = Said(connector, "type") ?? "standard";
        var path = OdfPath.Svg((string?)connector.Attribute(OdfNs.Svg + "d") ?? "");
        // The path is in hundredths of a millimeter of the page, or in units of its view box.
        var box = ((string?)connector.Attribute(OdfNs.Svg + "viewBox") ?? "").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(b => OdfUnits.Number(b) ?? 0).ToArray();
        var steps = path.Parts[0].Steps;
        var points = steps.Where(s => s.Points.Length >= 2).Select(s => (X: s.Points[^2] * 72 / 2540, Y: s.Points[^1] * 72 / 2540)).ToList();
        if (points.Count > 1 && box.Length == 4 && (Math.Abs(points[0].X - x1) > 1 || Math.Abs(points[0].Y - y1) > 1 || Math.Abs(points[^1].X - x2) > 1 || Math.Abs(points[^1].Y - y2) > 1))
        {
            // Another scale: the first and last point tell it.
            var (first, last) = ((X: steps[0].Points[^2], Y: steps[0].Points[^1]), (X: steps[^1].Points[^2], Y: steps[^1].Points[^1]));
            var (sx, sy) = (Math.Abs(last.X - first.X) > 1e-6 ? (x2 - x1) / (last.X - first.X) : 72.0 / 2540, Math.Abs(last.Y - first.Y) > 1e-6 ? (y2 - y1) / (last.Y - first.Y) : 72.0 / 2540);
            points = [.. steps.Where(s => s.Points.Length >= 2).Select(s => (x1 + (s.Points[^2] - first.X) * sx, y1 + (s.Points[^1] - first.Y) * sy))];
        }
        if (Speaks(connector))
        {
            // Words stand upright in the box the connector spans, as in a rectangle there (measured with LibreOffice). DrawingML's connectors have none:
            // it is a shape with their way as its outline, which holds on to nothing.
            var (box2, way) = kind == "curve" && points.Count > 1 ? Curved(x1, y1, x2, y2, path)
                : Free(kind == "line" ? [(x1, y1), (x2, y2)] : points.Count > 1 ? points : [(x1, y1), ((x1 + x2) / 2, y1), ((x1 + x2) / 2, y2), (x2, y2)]);
            return Known(new XElement(P + "sp", new XElement(P + "nvSpPr", Named(connector, sheet, "Connector", click), new XElement(P + "cNvSpPr"), new XElement(P + "nvPr")),
                Properties(sheet, look, box2, way, "none", "solid", false, ends: true), Body(connector, sheet, null, "none")), sheet);
        }
        var (place, geometry) = kind == "line" ? (Between(x1, y1, x2, y2), Preset("straightConnector1"))
            : kind == "curve" ? Curved(x1, y1, x2, y2, path) : Cornered(x1, y1, x2, y2, points, kind);
        var held = new XElement(P + "cNvCxnSpPr");
        foreach (var (element, side) in new[] { ("stCxn", "start"), ("endCxn", "end") })
        {
            if (Said(connector, side + "-shape") is { Length: > 0 } target)
                held.Add(new XElement(A + element, new XAttribute("id", sheet.Numbered(target)), new XAttribute("idx", 0)));
        }
        var made = new XElement(P + "cxnSp", new XElement(P + "nvCxnSpPr", Named(connector, sheet, "Connector", click), held, new XElement(P + "nvPr")), Properties(sheet, look, place, geometry, "none", "solid", false, ends: true));
        made.AddAnnotation(new Hung((x1, y1), (x2, y2), kind, points.Count > 1, Math.Abs(turn.B) > Math.Abs(turn.A)));
        return made;
    }

    /// <summary>A connector whose shapes are not all made yet: its ends, its kind, whether the file says its way, and whether it sets out up or down where nothing holds it.</summary>
    sealed record Hung((double X, double Y) From, (double X, double Y) To, string Kind, bool Said, bool Upright);

    /// <summary>
    /// Says where on their shapes the connectors of a page hold on, and leads those whose way the file does not tell: from
    /// shape to shape as PowerPoint leads them, and with one end free in three straight pieces. PowerPoint opens no deck with a
    /// connector whose way is none of its own: such a one is a line that holds on to nothing.
    /// </summary>
    static void Join(XElement tree)
    {
        Dictionary<string, XElement>? shapes = null;
        foreach (var connector in tree.Descendants(P + "cxnSp").Where(c => c.Annotation<Hung>() != null).ToList())
        {
            var loose = connector.Annotation<Hung>()!;
            var sides = new (int Way, (double Left, double Top, double Right, double Bottom) Box)?[2];
            foreach (var (name, i) in new[] { ("stCxn", 0), ("endCxn", 1) })
            {
                if (connector.Descendants(A + name).FirstOrDefault() is not { } end)
                    continue;
                shapes ??= tree.Descendants(P + "cNvPr").Where(n => n.Parent?.Parent != null).GroupBy(n => (string?)n.Attribute("id") ?? "").ToDictionary(g => g.Key, g => g.First().Parent!.Parent!, StringComparer.Ordinal);
                if (shapes.GetValueOrDefault((string?)end.Attribute("id") ?? "") is not { } shape || PlaceOf(shape) is not { } place)
                {
                    end.Remove();
                    continue;
                }
                var (x, y) = i == 0 ? loose.From : loose.To;
                var (nearest, distance) = (0, double.MaxValue);
                var sites = Xlsx.Shapes.ShapeOutline.Sites(shape.Element(P + "spPr")?.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom") ?? Preset("rect"), place.Width, place.Height);
                var (sin, cos) = Math.SinCos(place.Turn * Math.PI / 180);
                for (var s = 0; s < sites.Count; s++)
                {
                    var (dx, dy) = ((place.FlipH ? 0.5 - sites[s].X : sites[s].X - 0.5) * place.Width, (place.FlipV ? 0.5 - sites[s].Y : sites[s].Y - 0.5) * place.Height);
                    var (ex, ey) = (place.Middle.X + dx * cos - dy * sin - x, place.Middle.Y + dx * sin + dy * cos - y);
                    if (ex * ex + ey * ey < distance - 1e-6)
                        (nearest, distance) = (s, ex * ex + ey * ey);
                }
                end.SetAttributeValue("idx", nearest);
                var box = place.Bounds;
                // The side the end is nearest to is the one it leaves by: up or down before left or right.
                var reach = new[] { box.Right - x, box.Bottom - y, x - box.Left, y - box.Top };
                sides[i] = (new[] { 3, 1, 2, 0 }.MinBy(w => Math.Round(Math.Abs(reach[w]), 1)), box);
            }
            if (loose.Said || loose.Kind is "line" or "lines" || connector.Element(P + "spPr") is not { } properties)
                continue;
            var way = sides[0] is { } from && sides[1] is { } to ? Led(loose.From, from.Way, from.Box, loose.To, to.Way, to.Box)
                : loose.Upright ? [loose.From, (loose.From.X, (loose.From.Y + loose.To.Y) / 2), (loose.To.X, (loose.From.Y + loose.To.Y) / 2), loose.To]
                : [loose.From, ((loose.From.X + loose.To.X) / 2, loose.From.Y), ((loose.From.X + loose.To.X) / 2, loose.To.Y), loose.To];
            var (stands, geometry) = Cornered(loose.From.X, loose.From.Y, loose.To.X, loose.To.Y, way, loose.Kind);
            if (loose.Kind == "curve" && (string?)geometry.Attribute("prst") is { } bent)
                geometry.SetAttributeValue("prst", bent.Replace("bentConnector", "curvedConnector", StringComparison.Ordinal));
            properties.Element(A + "xfrm")?.ReplaceWith(stands.Transform());
            properties.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom")?.ReplaceWith(geometry);
        }
        foreach (var connector in tree.Descendants(P + "cxnSp").Where(c => c.Element(P + "spPr")?.Element(A + "custGeom") != null).ToList())
        {
            connector.Name = P + "sp";
            if (connector.Element(P + "nvCxnSpPr") is { } said)
                said.Name = P + "nvSpPr";
            connector.Descendants(P + "cNvCxnSpPr").FirstOrDefault()?.ReplaceWith(new XElement(P + "cNvSpPr"));
        }
    }

    /// <summary>Where a shape of the page stands, by its own transform.</summary>
    static OdfPlace? PlaceOf(XElement shape)
    {
        if ((shape.Element(P + "xfrm") ?? shape.Element(P + "spPr")?.Element(A + "xfrm") ?? shape.Element(P + "grpSpPr")?.Element(A + "xfrm")) is not { } transform || transform.Element(A + "off") is not { } off || transform.Element(A + "ext") is not { } size)
            return null;
        static double Points(XElement element, string name) => (element.Long(name) ?? 0) / 12700.0;
        return new OdfPlace(Points(off, "x"), Points(off, "y"), Points(size, "cx"), Points(size, "cy"), (transform.Long("rot") ?? 0) / 60000.0, transform.Bool("flipH") == true, transform.Bool("flipV") == true);
    }

    /// <summary>
    /// The corners of a connector that leaves two shapes straight away, each by one of its sides (0 to the right, 1 down,
    /// 2 to the left, 3 up): 18 points out before it turns, and halfway between the shapes where there is room between them.
    /// </summary>
    static List<(double X, double Y)> Led((double X, double Y) from, int way, (double Left, double Top, double Right, double Bottom) start, (double X, double Y) to, int arrival,
        (double Left, double Top, double Right, double Bottom) end)
    {
        const double Out = 18;
        // Seen from the first end, with the way out to the right.
        var (cos, sin) = way switch { 0 => (1, 0), 1 => (0, 1), 2 => (-1, 0), _ => (0, -1) };
        (double Along, double Across) Seen(double x, double y) => ((x - from.X) * cos + (y - from.Y) * sin, (y - from.Y) * cos - (x - from.X) * sin);
        (double Left, double Top, double Right, double Bottom) Box((double Left, double Top, double Right, double Bottom) box)
        {
            var (a, b) = (Seen(box.Left, box.Top), Seen(box.Right, box.Bottom));
            return (Math.Min(a.Along, b.Along), Math.Min(a.Across, b.Across), Math.Max(a.Along, b.Along), Math.Max(a.Across, b.Across));
        }
        var (first, last) = (Box(start), Box(end));
        var (along, across) = Seen(to.X, to.Y);
        var points = new List<(double Along, double Across)> { (0, 0) };
        var between = first.Bottom < last.Top ? (first.Bottom + last.Top) / 2 : last.Bottom < first.Top ? (last.Bottom + first.Top) / 2 : (double?)null;
        switch ((arrival - way + 4) % 4)
        {
            case 0:
                var beyond = Math.Max(0, along) + Out;
                points.AddRange([(beyond, 0), (beyond, across)]);
                break;
            case 2 when along > 0:
                var middle = first.Right < last.Left ? (first.Right + last.Left) / 2 : along / 2;
                points.AddRange([(middle, 0), (middle, across)]);
                break;
            case 2:
                var level = between ?? across / 2;
                points.AddRange([(Out, 0), (Out, level), (along - Out, level), (along - Out, across)]);
                break;
            case var apart:
                // The end is reached from above or from below.
                var side = apart == 1 ? 1 : -1;
                if (along > 0 && side * across < 0)
                {
                    points.Add((along, 0));
                    break;
                }
                var turn = along <= 0 ? Out : first.Right < last.Left ? (first.Right + last.Left) / 2 : along / 2;
                var before = between is { } free && side * (free - across) > 0 ? free : across + side * Out;
                points.AddRange([(turn, 0), (turn, before), (along, before)]);
                break;
        }
        points.Add((along, across));
        return [.. points.Select(p => (from.X + p.Along * cos - p.Across * sin, from.Y + p.Along * sin + p.Across * cos))];
    }

    /// <summary>A connector around corners as DrawingML's of so many corners, whose adjustable values say where it turns.</summary>
    static (OdfPlace, XElement) Cornered(double x1, double y1, double x2, double y2, List<(double X, double Y)> points, string kind)
    {
        // The corners alone, without points on a straight way.
        var way = new List<(double X, double Y)>();
        foreach (var point in points)
        {
            if (way.Count > 0 && Math.Abs(way[^1].X - point.X) + Math.Abs(way[^1].Y - point.Y) < 0.05)
                continue;
            if (way.Count > 1 && (Math.Abs(way[^1].X - way[^2].X) < 0.05 && Math.Abs(point.X - way[^1].X) < 0.05 || Math.Abs(way[^1].Y - way[^2].Y) < 0.05 && Math.Abs(point.Y - way[^1].Y) < 0.05))
                way.RemoveAt(way.Count - 1);
            way.Add(point);
        }
        if (way.Count < 2)
        {
            if (Math.Abs(x2 - x1) < 0.05 || Math.Abs(y2 - y1) < 0.05)
                return (Between(x1, y1, x2, y2), Preset("straightConnector1"));
            way = [(x1, y1), ((x1 + x2) / 2, y1), ((x1 + x2) / 2, y2), (x2, y2)];
        }
        var level = way.Skip(1).Zip(way).All(p => Math.Abs(p.First.X - p.Second.X) < 0.05 || Math.Abs(p.First.Y - p.Second.Y) < 0.05);
        if (way.Count == 2 && level)
            return (Between(x1, y1, x2, y2), Preset("straightConnector1"));
        if (!level || way.Count > 6 || kind == "lines")
        {
            // A way DrawingML has no name for.
            return Free(way);
        }
        // DrawingML's connectors set out to the right from the top left corner and end at the bottom right one: turned and mirrored as it needs.
        var upright = Math.Abs(way[0].X - way[1].X) < 0.05;
        var (dx, dy) = (x2 - x1, y2 - y1);
        var (place, along, across) = (default(OdfPlace), new Func<(double X, double Y), double>(p => 0), new Func<(double X, double Y), double>(p => 0));
        if (!upright)
        {
            place = Between(x1, y1, x2, y2);
            (along, across) = (p => Math.Abs(dx) < 1e-6 ? p.X - x1 : (p.X - x1) / dx, p => Math.Abs(dy) < 1e-6 ? p.Y - y1 : (p.Y - y1) / dy);
        }
        else
        {
            // Turned by a quarter: what runs along the box runs down the page.
            var (cx, cy, w, h) = ((x1 + x2) / 2, (y1 + y2) / 2, Math.Abs(dy), Math.Abs(dx));
            var down = dy >= 0;
            place = new OdfPlace(cx - w / 2, cy - h / 2, w, h, down ? 90 : 270, false, down ? dx > 0 : dx < 0);
            (along, across) = (p => Math.Abs(dy) < 1e-6 ? p.Y - y1 : (p.Y - y1) / dy, p => Math.Abs(dx) < 1e-6 ? p.X - x1 : (p.X - x1) / dx);
        }
        var name = "bentConnector" + way.Count.ToString(CultureInfo.InvariantCulture)[..1];
        if (way.Count == 3)
            return (place, Preset("bentConnector2"));
        name = "bentConnector" + (way.Count - 1).ToString(CultureInfo.InvariantCulture);
        var values = new List<(string, long)>();
        for (var i = 1; i < way.Count - 2; i++)
            values.Add(($"adj{i.ToString(CultureInfo.InvariantCulture)}", (long)Math.Round((i % 2 == 1 ? along(way[i]) : across(way[i])) * 100000)));
        return (place, Preset(name, [.. values]));
    }

    /// <summary>A way from corner to corner as an outline of its own.</summary>
    static (OdfPlace, XElement) Free(List<(double X, double Y)> way)
    {
        var (left, top) = (way.Min(p => p.X), way.Min(p => p.Y));
        var free = new OdfPath();
        free.Move(way[0].X, way[0].Y);
        foreach (var point in way.Skip(1))
            free.Line(point.X, point.Y);
        free.Current.NoFill = true;
        var (w, h) = (way.Max(p => p.X) - left, way.Max(p => p.Y) - top);
        return (new OdfPlace(left, top, w, h), free.Custom(w, h, (x, y) => (x - left, y - top)));
    }

    static (OdfPlace, XElement) Curved(double x1, double y1, double x2, double y2, OdfPath path)
    {
        if (path.Bounds() is not var (left, top, right, bottom))
            return (Between(x1, y1, x2, y2), Preset("curvedConnector3", ("adj1", 50000)));
        path.Current.NoFill = true;
        const double Unit = 72.0 / 2540;
        var (w, h) = ((right - left) * Unit, (bottom - top) * Unit);
        return (new OdfPlace(left * Unit, top * Unit, w, h), path.Custom(w, h, (x, y) => ((x - left) * Unit, (y - top) * Unit)));
    }
}
