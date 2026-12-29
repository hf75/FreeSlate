using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Pptx;

/// <summary>
/// The parts of a picture that lead somewhere at a click, as OpenDocument has them (draw:image-map). Office has no word for them: an
/// extension of what names the picture keeps them (fs:areas), each in shares of the picture's box with its link (a:hlinkClick).
/// </summary>
static class PictureAreas
{
    static readonly XNamespace Own = Docx.Wml.Own;

    /// <summary>The areas a picture's name (cNvPr, wp:docPr) has; the first of those one above the other counts.</summary>
    public static IEnumerable<XElement> Of(XElement? identity) =>
        identity?.Element(Ns.A + "extLst")?.Elements(Ns.A + "ext").Elements(Own + "areas").Elements(Own + "area") ?? [];

    /// <summary>The extension that holds areas.</summary>
    public static XElement Extension(IEnumerable<XElement> areas) =>
        new(Ns.A + "ext", new XAttribute("uri", "{6B0D1E0A-6C0B-4E0E-9B60-0B8C5A1D7F21}"), new XElement(Own + "areas", new XAttribute(XNamespace.Xmlns + "fs", Own.NamespaceName), areas));

    /// <summary>An area.</summary>
    /// <param name="kind">rectangle, circle (whose box may be an ellipse's where the picture is not shown in its proportions) or polygon.</param>
    /// <param name="points">A polygon's corners, in shares of the picture.</param>
    public static XElement Area(string kind, (double X, double Y, double W, double H) box, IEnumerable<(double X, double Y)>? points, XElement? link) =>
        new(Own + "area", new XAttribute("kind", kind), new XAttribute("x", Text(box.X)), new XAttribute("y", Text(box.Y)), new XAttribute("width", Text(box.W)), new XAttribute("height", Text(box.H)),
            points != null ? new XAttribute("points", string.Join(' ', points.Select(p => Text(p.X) + "," + Text(p.Y)))) : null, link);

    static string Text(double number) => Math.Round(number, 6).ToString(CultureInfo.InvariantCulture);

    static double Number(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;

    public static (double X, double Y, double W, double H) Box(XElement area) =>
        (Number((string?)area.Attribute("x")), Number((string?)area.Attribute("y")), Number((string?)area.Attribute("width")), Number((string?)area.Attribute("height")));

    public static List<(double X, double Y)> Points(XElement area) =>
        [.. ((string?)area.Attribute("points") ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(p => p.Split(',')).Where(p => p.Length == 2).Select(p => (Number(p[0]), Number(p[1])))];

    /// <summary>The outline of an area on a picture of a size, as SVG has paths.</summary>
    public static string Path(XElement area, double width, double height)
    {
        string At(double x, double y) => Units.Css(x * width) + " " + Units.Css(y * height);
        var (x, y, w, h) = Box(area);
        switch ((string?)area.Attribute("kind"))
        {
            case "polygon" when Points(area) is { Count: > 2 } points:
                return "M" + string.Join("L", points.Select(p => At(p.X, p.Y))) + "Z";
            case "circle":
                var radii = $"{Units.Css(w * width / 2)} {Units.Css(h * height / 2)} 0 1 1 ";
                return $"M{At(x, y + h / 2)}A{radii}{At(x + w, y + h / 2)}A{radii}{At(x, y + h / 2)}Z";
            default:
                return $"M{At(x, y)}L{At(x + w, y)}L{At(x + w, y + h)}L{At(x, y + h)}Z";
        }
    }
}
