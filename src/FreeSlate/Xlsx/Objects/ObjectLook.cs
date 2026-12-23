using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The ground an embedded object's picture lies on and the line around it, as its shape in the VML says them: Excel gives
/// a new object a white ground and a black line of 0.75 points (measured).
/// </summary>
/// <param name="Width">The line's width in points.</param>
/// <param name="Dash">The dashes of the line by the name the drawing has for them; null for a line without.</param>
sealed record ObjectLook(uint? Ground, uint? Line, double Width, string? Dash)
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main", Xdr = DrawingMarkup.DrawingNamespace;

    /// <summary>
    /// The dashes of the VML (ECMA-376 Part 4, 19.1.2.21) by the names the drawing has for them, the ones Excel writes first
    /// (measured with the lines of embedded files in each of the eight dashes its interface offers).
    /// </summary>
    static readonly (string Legacy, string Name)[] Dashes =
    [
        ("1 1", "sysDot"), ("dash", "dash"), ("dashDot", "dashDot"), ("longDash", "lgDash"), ("longDashDot", "lgDashDot"), ("longDashDotDot", "lgDashDotDot"),
        ("shortDot", "sysDot"), ("shortDash", "sysDash"), ("shortDashDot", "sysDashDot"), ("shortDashDotDot", "sysDashDotDot"), ("dot", "dot"),
    ];

    /// <summary>The name the drawing has for dashes of the VML; null for a line without any.</summary>
    public static string? DashName(string? legacy) => Array.Find(Dashes, d => d.Legacy.Equals(legacy, StringComparison.OrdinalIgnoreCase)).Name;

    /// <summary>What the VML says for dashes of the drawing; null for a line without any.</summary>
    public static string? LegacyDash(string? name) => Array.Find(Dashes, d => d.Name == name).Legacy;

    /// <summary>The look of an object; null for one without ground and line, as ActiveX controls are, and for form controls, which have one of their own.</summary>
    public static ObjectLook? Of(KeptObject kept)
    {
        if (kept.Kind is not (KeptKind.Embedded or KeptKind.Picture) || kept.Shape?.Element is not { } shape)
            return null;
        // The type of a picture's shape has neither, unless the shape says that it has.
        static bool On(XElement shape, string name) => (string?)shape.Attribute(name) is { } said && !said.StartsWith('f');
        var stroke = shape.Elements(LegacyDrawing.V + "stroke").FirstOrDefault();
        uint? ground = On(shape, "filled") ? Color((string?)shape.Attribute("fillcolor"), 0xFFFFFF) : null, line = On(shape, "stroked") ? Color((string?)shape.Attribute("strokecolor") ?? (string?)stroke?.Attribute("color"), 0) : null;
        if (ground == null && line == null)
            return null;
        var width = (string?)shape.Attribute("strokeweight") is { } said && said.EndsWith("pt", StringComparison.Ordinal) && double.TryParse(said.AsSpan(0, said.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out var points) && points is >= 0 and < 1600 ? points : 0.75;
        return new ObjectLook(ground, line, width, DashName((string?)stroke?.Attribute("dashstyle")));

        uint Color(string? said, uint usual)
        {
            if (said == null)
                return usual;
            var book = kept.Sheet.Workbook;
            return LegacyColors.Read(said, book) is { } known && book.Styles.Resolve(known) is { } rgb ? rgb & 0xFFFFFF : said.Contains("windowText", StringComparison.OrdinalIgnoreCase) ? 0 : said.Contains("window", StringComparison.OrdinalIgnoreCase) ? 0xFFFFFF : usual;
        }
    }

    /// <summary>A picture of the drawing with this ground and line, which it is drawn by on paper.</summary>
    public XElement Around(XElement picture)
    {
        static XElement Solid(uint rgb) => new(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", rgb.ToString("X6", CultureInfo.InvariantCulture))));
        var made = new XElement(picture);
        var look = made.Element(Xdr + "spPr")!;
        if (Ground is { } ground)
            look.Add(Solid(ground));
        if (Line is { } line)
            look.Add(new XElement(A + "ln", new XAttribute("w", ((long)Math.Round(Width * 12700)).ToString(CultureInfo.InvariantCulture)), Solid(line), Dash == null ? null : new XElement(A + "prstDash", new XAttribute("val", Dash)), new XElement(A + "miter", new XAttribute("lim", "800000"))));
        return made;
    }
}
