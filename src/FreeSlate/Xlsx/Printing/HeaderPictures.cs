using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The pictures of a sheet's headers and footers (&amp;G): the shapes of its VML drawing (legacyDrawingHF), named by the
/// section they stand in, LH, CH and RH for the header's, LF, CF and RF for the footer's, with FIRST or EVEN after the
/// name for the first page's and the even pages'; each with its picture as a data URI and its size in points. Measured with
/// n-heads: a crop leaves the size as it is, the rest of the picture fills it; brightness and contrast, grayscale and
/// black and white change the picture as DrawingML's do (see BlipEffects); a turn or a flip of the shape changes nothing.
/// </summary>
sealed class HeaderPictures
{
    /// <summary>A picture and the size the drawing gives it, in points; the shape that draws one that is cropped or changed in its colors.</summary>
    public sealed record Picture(string Uri, double Width, double Height, XElement? Changed = null);

    static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
    static readonly XNamespace O = "urn:schemas-microsoft-com:office:office";
    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    readonly Dictionary<string, Picture> pictures = new(StringComparer.OrdinalIgnoreCase);

    SheetDrawings? changed;

    /// <summary>The picture of a section ("LH", "CFFIRST", ...), or null.</summary>
    public Picture? Of(string name) => pictures.GetValueOrDefault(name);

    /// <summary>What keeps the pictures <see cref="Render"/> drew, or null.</summary>
    public object? Kept => changed?.Pictures;

    /// <summary>A picture at a place of the page, in points.</summary>
    public List<SceneItem> Render(Picture picture, SvgPaint paint, double x, double y, double width, double height) =>
        picture.Changed is { } shape && changed != null
            ? changed.Render(new SheetDrawings.Anchor(0, 0, 0, 0, 0, 0, 0, 0, false, 0, 0, shape), paint, x, y, width, height)
            : [new ImageItem(picture.Uri, x * 96 / 72, y * 96 / 72, width * 96 / 72, height * 96 / 72)];

    /// <summary>The pictures of a sheet's drawing for its headers and footers, none where it has none or they cannot be read.</summary>
    /// <param name="black">Whether the sheet prints in black and white: then they are gray.</param>
    public static HeaderPictures Read(Worksheet sheet, string? relationship, bool black = false)
    {
        var result = new HeaderPictures();
        var package = sheet.Workbook.Package;
        if (relationship == null || sheet.Part is not { } part || package.Relationship(part, relationship) is not { External: false } link
            || !package.Exists(link.Target))
            return result;
        XDocument drawing;
        try
        {
            drawing = package.ReadXml(link.Target);
        }
        catch (XmlException)
        {
            return result;
        }
        foreach (var shape in drawing.Descendants(V + "shape"))
        {
            var name = (string?)shape.Attribute("id");
            var data = shape.Element(V + "imagedata");
            var id = (string?)data?.Attribute(O + "relid") ?? (string?)data?.Attribute(R + "id");
            if (name == null || id == null || package.Relationship(link.Target, id) is not { External: false } image || !package.Exists(image.Target))
                continue;
            var (width, height) = Size((string?)shape.Attribute("style"));
            if (width <= 0 || height <= 0)
                continue;
            var uri = $"data:{package.ContentType(image.Target)};base64,{Convert.ToBase64String(package.ReadBytes(image.Target))}";
            var fill = Vml.PictureFill(Ns.A + "blipFill", data!, id);
            // One color of it may be transparent.
            if (SheetNotes.Color((string?)data!.Attribute("chromakey")) is { } clear)
            {
                XElement Rgb(params object[] inside) => new(Ns.A + "srgbClr", new XAttribute("val", clear.ToHex().TrimStart('#')), inside);
                fill.Element(Ns.A + "blip")!.AddFirst(new XElement(Ns.A + "clrChange",
                    new XElement(Ns.A + "clrFrom", Rgb()), new XElement(Ns.A + "clrTo", Rgb(new XElement(Ns.A + "alpha", new XAttribute("val", 0))))));
            }
            if (black)
                BlackShapes.Gray(fill.Element(Ns.A + "blip")!);
            var plain = fill.Element(Ns.A + "srcRect") == null && !fill.Element(Ns.A + "blip")!.HasElements;
            if (!plain)
                result.changed ??= SheetDrawings.Of(sheet, link.Target);
            result.pictures[name] = new Picture(uri, width, height, plain ? null : SheetDrawings.Rectangle(fill, new XElement(Ns.A + "ln", new XElement(Ns.A + "noFill"))));
        }
        return result;
    }

    /// <summary>The width and height of a VML shape's style in points.</summary>
    internal static (double Width, double Height) Size(string? style)
    {
        double width = 0, height = 0;
        foreach (var declaration in (style ?? "").Split(';'))
        {
            var colon = declaration.IndexOf(':');
            if (colon < 0)
                continue;
            var property = declaration[..colon].Trim();
            var points = Points(declaration[(colon + 1)..].Trim());
            if (property.Equals("width", StringComparison.OrdinalIgnoreCase))
                width = points;
            else if (property.Equals("height", StringComparison.OrdinalIgnoreCase))
                height = points;
        }
        return (width, height);
    }

    /// <summary>A CSS length in points: pt, in, cm, mm, pc and px (at 96 to the inch); a bare number counts as pixels.</summary>
    static double Points(string length)
    {
        var (unit, factor) = length.EndsWith("pt", StringComparison.OrdinalIgnoreCase) ? (2, 1.0)
            : length.EndsWith("in", StringComparison.OrdinalIgnoreCase) ? (2, 72.0)
            : length.EndsWith("cm", StringComparison.OrdinalIgnoreCase) ? (2, 72 / 2.54)
            : length.EndsWith("mm", StringComparison.OrdinalIgnoreCase) ? (2, 72 / 25.4)
            : length.EndsWith("pc", StringComparison.OrdinalIgnoreCase) ? (2, 12.0)
            : length.EndsWith("px", StringComparison.OrdinalIgnoreCase) ? (2, 0.75) : (0, 0.75);
        return double.TryParse(length[..^unit], NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value * factor : 0;
    }
}
