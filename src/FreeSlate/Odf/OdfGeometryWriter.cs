using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Pptx;

namespace FreeSlate.Odf;

/// <summary>
/// The outline of shapes as draw:enhanced-geometry: the path as the engine draws it at the shape's size, in thousandths of a point, with
/// its text's box and the places connectors hold on to. A mirrored shape is written mirrored, for the programs do not agree on what comes
/// first, the mirror or the turn. What DrawingML calls the shape stands in it as an element the others pass over.
/// </summary>
static class OdfGeometryWriter
{
    /// <summary>Pixels of the engine to the units of the path.</summary>
    const double Unit = 750;

    static XName Draw(string name) => OdfNs.Draw + name;

    static string N(double value) => ((long)Math.Round(value)).ToString(CultureInfo.InvariantCulture);

    /// <summary>A shape's geometry.</summary>
    /// <param name="box">Where its text stands, in units of the path, where that is not the geometry's own place for it.</param>
    /// <param name="turn">How far its text is turned in it, clockwise in degrees.</param>
    /// <param name="upright">Whether that is so because its text does not turn with the shape; null where the box is the one the geometry gives it, or a box of its own.</param>
    /// <param name="over">Whether half its turn and its mirror are that it is turned over.</param>
    /// <param name="bends">Whether the outline is that a text is bent by: nothing holds on to it, and its name is another matter.</param>
    public static XElement Write(ShapeLook look, (double Left, double Top, double Right, double Bottom)? box = null, double turn = 0, bool? upright = null, bool over = false, bool bends = false)
    {
        var drawn = look.Drawn;
        var (width, height) = (Math.Max(1, Math.Round(look.Box.W / 12.7)), Math.Max(1, Math.Round(look.Box.H / 12.7)));
        double Across(double x) => look.Mirrored ? width - x : x;
        var text = box ?? (drawn.TextLeft * Unit, drawn.TextTop * Unit, drawn.TextRight * Unit, drawn.TextBottom * Unit);
        var shaded = drawn.Paths.Any(p => Shade(p.Fill) != null);
        var result = new XElement(Draw("enhanced-geometry"), new XAttribute(OdfNs.Svg + "viewBox", $"0 0 {N(width)} {N(height)}"),
            new XAttribute(Draw("type"), !look.Mirrored && look.Preset is "rect" ? "rectangle" : look.Preset is "ellipse" ? "ellipse" : "non-primitive"),
            new XAttribute(Draw("text-areas"), string.Join(' ', new[] { look.Mirrored ? Across(text.Item3) : text.Item1, text.Item2, look.Mirrored ? Across(text.Item1) : text.Item3, text.Item4 }.Select(N))),
            new XAttribute(Draw("enhanced-path"), Path(drawn, Across, shades: false)), shaded ? new XAttribute(OdfNs.DrawOoo + "enhanced-path", Path(drawn, Across, shades: true)) : null);
        // Like that of a transform this angle counts against the clock (measured with LibreOffice).
        if (Math.Abs(turn % 360) > 0.001)
            result.Add(new XAttribute(Draw("text-rotate-angle"), OdfUnits.Text(-turn, 4)));
        if (bends)
            return result;
        var sites = Sites(look);
        if (sites.Count > 0 && sites.Any(s => Side(s, width, height) == null))
            result.Add(new XAttribute(Draw("glue-points"), string.Join(' ', sites.Select(s => N(s.X) + " " + N(s.Y)))));
        // The shape by its name, or as its file draws it: with its handles, for those that know them. A picture in a mirrored one is mirrored already.
        if (Said(look) is { } said && !(look.Mirrored && look.Fill is Drawing.PictureFill))
            result.Add(look.Mirrored || over ? new XElement(Ns.A + "xfrm", look.Mirrored ? new XAttribute("flipH", 1) : null, over ? new XAttribute("flipV", 1) : null) : null, said);
        if (upright is { } level)
            result.Add(new XElement(Ns.A + "bodyPr", new XAttribute("upright", level ? 1 : 0)));
        return result;
    }

    /// <summary>
    /// The box of a text that does not turn with its shape, as it lies in the shape before that is turned: as large as the geometry's own, its sides changed where the
    /// shape stands on its side (as the engine draws it, measured in PowerPoint). Null where it is the geometry's own.
    /// </summary>
    public static (double Left, double Top, double Right, double Bottom)? Standing(ShapeLook look)
    {
        if ((look.Turn % 360 + 360) % 360 is not (>= 45 and < 135 or >= 225 and < 315))
            return null;
        var text = look.Drawn;
        var (x, y) = ((text.TextLeft + text.TextRight) / 2, (text.TextTop + text.TextBottom) / 2);
        var (across, down) = ((text.TextBottom - text.TextTop) / 2, (text.TextRight - text.TextLeft) / 2);
        return ((x - across) * Unit, (y - down) * Unit, (x + across) * Unit, (y + down) * Unit);
    }

    static XElement? Said(ShapeLook look)
    {
        var spPr = look.Chain.Select(s => s.Element.Element(Ns.P + "spPr")).FirstOrDefault(p => p?.Elements().Any(e => e.Name == Ns.A + "prstGeom" || e.Name == Ns.A + "custGeom") == true);
        return spPr?.Elements().First(e => e.Name == Ns.A + "prstGeom" || e.Name == Ns.A + "custGeom") is { } geometry ? new XElement(geometry) : null;
    }

    /// <summary>The places of a shape connectors hold on to, in units of its path as it is written.</summary>
    static List<(double X, double Y)> Sites(ShapeLook look) =>
        [.. GeometryEvaluator.Sites(look.Definition, look.Box.W, look.Box.H, look.Adjustments).Select(s => (look.Mirrored ? (look.Box.W - s.X) / 12.7 : s.X / 12.7, s.Y / 12.7))];

    /// <summary>The number every program knows a place by that lies in the middle of a side: above, right, below, left.</summary>
    static string? Side((double X, double Y) site, double width, double height)
    {
        bool Near(double x, double y) => Math.Abs(site.X - x) < 2 && Math.Abs(site.Y - y) < 2;
        return Near(width / 2, 0) ? "0" : Near(width, height / 2) ? "1" : Near(width / 2, height) ? "2" : Near(0, height / 2) ? "3" : null;
    }

    /// <summary>What a connector calls a place of a shape: a side's number, or that of the shape's own places, which count from four.</summary>
    public static string? Glue(ShapeLook look, int site)
    {
        var sites = Sites(look);
        return site < 0 || site >= sites.Count ? null : Side(sites[site], look.Box.W / 12.7, look.Box.H / 12.7) ?? (4 + site).ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>The command that shades a part of the shape.</summary>
    static string? Shade(string fill) => fill switch { "darken" => "H", "darkenLess" => "I", "lighten" => "J", "lightenLess" => "K", _ => null };

    static string Path(EvaluatedGeometry drawn, Func<double, double> across, bool shades)
    {
        var path = new StringBuilder();
        foreach (var part in drawn.Paths)
        {
            if (part.Segments.Count == 0)
                continue;
            if (part.Fill == "none")
                path.Append("F ");
            else if (shades && Shade(part.Fill) is { } shade)
                path.Append(shade).Append(' ');
            if (!part.Stroke)
                path.Append("S ");
            foreach (var (command, points) in Steps(part.Segments))
            {
                path.Append(command);
                foreach (var (x, y) in points)
                    path.Append(' ').Append(N(across(x * Unit))).Append(' ').Append(N(y * Unit));
                path.Append(' ');
            }
            path.Append("N ");
        }
        return path.ToString().TrimEnd();
    }

    /// <summary>The steps of a path with lines and curves of two leading points alone.</summary>
    public static IEnumerable<(char Command, (double X, double Y)[] Points)> Steps(IEnumerable<PathSegment> segments)
    {
        var at = (X: 0.0, Y: 0.0);
        var begun = false;
        foreach (var segment in segments)
        {
            var v = segment.Values;
            // The presets close some paths before they go anywhere: PowerPoint drops shapes that say so here.
            var bare = segment.Command == 'Z' && !begun;
            begun = segment.Command != 'M' && (begun || segment.Command != 'Z');
            if (bare)
                continue;
            switch (segment.Command)
            {
                case 'Q':
                    yield return ('C', [(at.X + (v[0] - at.X) * 2 / 3, at.Y + (v[1] - at.Y) * 2 / 3), (v[2] + (v[0] - v[2]) * 2 / 3, v[3] + (v[1] - v[3]) * 2 / 3), (v[2], v[3])]);
                    break;
                case 'A':
                    foreach (var (c1, c2, to) in Metafiles.PathBuilder.ArcTo(at, v[0], v[1], v[3] != 0, v[4] != 0, (v[5], v[6])))
                        yield return ('C', [c1, c2, to]);
                    break;
                case 'C':
                    yield return ('C', [(v[0], v[1]), (v[2], v[3]), (v[4], v[5])]);
                    break;
                case 'Z':
                    yield return ('Z', []);
                    break;
                default:
                    yield return (segment.Command, [(v[0], v[1])]);
                    break;
            }
            at = segment.End ?? at;
        }
    }
}
