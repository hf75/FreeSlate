using System.Xml.Linq;
using FreeSlate.Pptx;

namespace FreeSlate.Odf;

/// <summary>
/// The areas of a picture that lead somewhere (draw:image-map). The file measures them on the picture in its own size, by its dots an
/// inch, whatever size it is shown in and whatever is cut off it (measured with LibreOffice's web pages).
/// </summary>
static class OdfAreas
{
    static XName Draw(string name) => OdfNs.Draw + name;
    static XName Svg(string name) => OdfNs.Svg + name;

    /// <summary>The areas a frame's picture has, as the extension of its name; null for none.</summary>
    /// <param name="size">The picture's own size in points.</param>
    /// <param name="leads">What a click on a link does.</param>
    public static XElement? Read(XElement frame, (double Width, double Height) size, Func<string, XElement?> leads)
    {
        if (frame.Element(Draw("image-map")) is not { } map || size.Width <= 0 || size.Height <= 0)
            return null;
        var areas = new List<XElement>();
        foreach (var said in map.Elements())
        {
            double Across(string name) => (OdfUnits.Points((string?)said.Attribute(Svg(name))) ?? 0) / size.Width;
            double Down(string name) => (OdfUnits.Points((string?)said.Attribute(Svg(name))) ?? 0) / size.Height;
            var link = (string?)said.Attribute(OdfNs.XLink + "href") is { Length: > 0 } href ? leads(href) : null;
            var box = (X: Across("x"), Y: Down("y"), W: Across("width"), H: Down("height"));
            XElement area;
            switch (said.Name.LocalName)
            {
                case "area-rectangle":
                    area = PictureAreas.Area("rectangle", box, null, link);
                    break;
                case "area-circle":
                    area = PictureAreas.Area("circle", (Across("cx") - Across("r"), Down("cy") - Down("r"), 2 * Across("r"), 2 * Down("r")), null, link);
                    break;
                case "area-polygon":
                    var points = ((string?)said.Attribute(Draw("points")) ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(p => p.Split(',')).Where(p => p.Length == 2)
                        .Select(p => (X: OdfUnits.Number(p[0]) ?? 0, Y: OdfUnits.Number(p[1]) ?? 0)).ToList();
                    var view = ((string?)said.Attribute(Svg("viewBox")) ?? "").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(v => OdfUnits.Number(v) ?? 0).ToArray();
                    if (points.Count < 3)
                        continue;
                    if (view is not [_, _, > 0, > 0])
                        view = [0, 0, Math.Max(1e-9, points.Max(p => p.X)), Math.Max(1e-9, points.Max(p => p.Y))];
                    area = PictureAreas.Area("polygon", box, points.Select(p => (box.X + (p.X - view[0]) / view[2] * box.W, box.Y + (p.Y - view[1]) / view[3] * box.H)), link);
                    break;
                default:
                    continue;
            }
            void Say(string name, string? value)
            {
                if (value is { Length: > 0 })
                    area.SetAttributeValue(name, value);
            }
            Say("name", (string?)said.Attribute(OdfNs.Office + "name"));
            Say("target", (string?)said.Attribute(OdfNs.Office + "target-frame-name"));
            Say("off", said.Attribute(Draw("nohref")) != null ? "1" : null);
            Say("title", (string?)said.Element(Svg("title")));
            Say("descr", (string?)said.Element(Svg("desc")));
            areas.Add(area);
        }
        return areas.Count > 0 ? PictureAreas.Extension(areas) : null;
    }

    /// <summary>The areas of a picture as the file has them; null for none.</summary>
    /// <param name="address">Where a link leads.</param>
    public static XElement? Write(XElement? identity, (double Width, double Height) size, Func<XElement, string?> address)
    {
        var areas = PictureAreas.Of(identity).ToList();
        if (areas.Count == 0)
            return null;
        XAttribute Length(string name, double points) => new(Svg(name), OdfUnits.PointText(points));
        return new XElement(Draw("image-map"), areas.Select(area =>
        {
            var (x, y, w, h) = PictureAreas.Box(area);
            (x, y, w, h) = (x * size.Width, y * size.Height, w * size.Width, h * size.Height);
            var kind = (string?)area.Attribute("kind");
            object[] place;
            if (kind == "circle")
                place = [Length("cx", x + w / 2), Length("cy", y + h / 2), Length("r", w / 2)];
            else
                place = [Length("x", x), Length("y", y), Length("width", w), Length("height", h)];
            if (kind == "polygon")
            {
                string Hundredths(double points) => OdfUnits.Text(Math.Round(points * 100), 0);
                place = [.. place, new XAttribute(Svg("viewBox"), $"0 0 {Hundredths(w)} {Hundredths(h)}"),
                    new XAttribute(Draw("points"), string.Join(' ', PictureAreas.Points(area).Select(p => Hundredths(p.X * size.Width - x) + "," + Hundredths(p.Y * size.Height - y))))];
            }
            var to = area.Element(Ns.A + "hlinkClick") is { } link ? address(link) : null;
            string? Said(string name) => (string?)area.Attribute(name);
            return new XElement(Draw(kind switch { "circle" => "area-circle", "polygon" => "area-polygon", _ => "area-rectangle" }),
                to != null ? (object[])[new XAttribute(OdfNs.XLink + "type", "simple"), new XAttribute(OdfNs.XLink + "href", to)] : null,
                Said("target") is { } target ? (object[])[new XAttribute(OdfNs.Office + "target-frame-name", target), new XAttribute(OdfNs.XLink + "show", target == "_blank" ? "new" : "replace")] : null,
                Said("name") is { } name ? new XAttribute(OdfNs.Office + "name", name) : null, Said("off") == "1" || to == null ? new XAttribute(Draw("nohref"), "nohref") : null, place,
                Said("title") is { } title ? new XElement(Svg("title"), title) : null, Said("descr") is { } description ? new XElement(Svg("desc"), description) : null);
        }));
    }
}
