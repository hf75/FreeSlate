using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Drawing;
using FreeSlate.Metafiles;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Xls;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The fill of a shape of the older markup (VML, ECMA-376 Part 4, 14.1.2.5) in the markup of newer ones, where it is read and changed like theirs, and back. How each of the gradients macros number
/// stands there was read from what Excel writes for the boxes of notes: all ways of two colors, of one color that gets darker or lighter, and of the 24 it has ready.
/// </summary>
static partial class LegacyFill
{
    static readonly XNamespace V = LegacyDrawing.V, O = LegacyDrawing.O, A = Dml.A;
    static readonly XNamespace R = DrawingMarkup.OfficeRelationships;

    /// <summary>The numbered ways along a line: the angle each is said by, and the focus of its four variants in percent.</summary>
    static readonly (int Angle, int[] Focus)[] Lines = [(0, [100, 0, 50, -50]), (-90, [100, 0, -50, 50]), (-135, [100, 0, -50, 50]), (-45, [0, 100, -50, 50])];

    const int FromCorner = 5, FromMiddle = 7;

    [GeneratedRegex(@"^fill(?:\s+(darken|lighten)\((\d+)\))?$", RegexOptions.IgnoreCase)]
    private static partial Regex Tinted();

    static double? Number(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : null;

    static string Text(double value) => value.ToString("0.####", CultureInfo.InvariantCulture);

    static int Bgr(RgbColor color)
    {
        static int Byte(double part) => (int)Math.Round(Math.Clamp(part, 0, 1) * 255);
        return Byte(color.R) | Byte(color.G) << 8 | Byte(color.B) << 16;
    }

    /// <summary>The color behind as macros have it: one that is made of the color in front is told by the number Office Art has for it (measured: 0.2 of it is 6685168).</summary>
    static int Behind(string? second, RgbColor fore)
    {
        if (second != null && Tinted().Match(second) is { Success: true } match)
            return Number(match.Groups[2].Value) is { } part ? (int)Math.Clamp(part, 0, 255) << 16 | (match.Groups[1].Value.StartsWith("l", StringComparison.OrdinalIgnoreCase) ? 0x2F0 : 0x1F0) : 0xFF00F0;
        return Bgr(SheetNotes.Color(second) ?? SheetNotes.Color(Vml.Color(second, fore.ToHex().TrimStart('#')[..6]) is { } mixed ? "#" + mixed : null) ?? RgbColor.White);
    }

    /// <summary>
    /// Tells the fill of a shape in the properties of a newer one, with the two colors it keeps whatever it shows (<see cref="FormatPlace.IsNote"/>). One that is not seen stands where Excel keeps
    /// those of newer shapes.
    /// </summary>
    /// <param name="picture">Reads a picture the shape names.</param>
    public static void Tell(XElement properties, XElement shape, XElement? type, Func<string, byte[]?> picture)
    {
        var look = SheetNotes.LookOf(shape, type);
        var fill = shape.Element(V + "fill") ?? type?.Element(V + "fill");
        var fore = SheetNotes.Color((string?)shape.Attribute("fillcolor")) ?? SheetNotes.Color((string?)fill?.Attribute("color")) ?? RgbColor.White;
        var second = (string?)fill?.Attribute("color2");
        var back = Behind(second, fore);
        properties.SetAttributeValue(FillFormat.ForeName, Bgr(fore));
        properties.SetAttributeValue(FillFormat.BackName, back);

        XElement Seen(int color)
        {
            var element = DrawingColors.Rgb(color);
            DrawingColors.SetAlpha(element, look.Opacity);
            return element;
        }
        var kind = (string?)fill?.Attribute("type");
        XElement said;
        if (kind is "gradient" or "gradientRadial" && Numbered(fill!, kind) is var (style, variant))
        {
            var steps = Steps((string?)fill!.Attribute("colors"));
            said = steps.Count >= 2 ? FillFormat.Numbered(style, variant, [.. steps.Select(s => FillFormat.Stop(s.At, Seen(Bgr(s.Color))))])
                : FillFormat.Numbered(style, variant, Seen(Bgr(fore)), Seen(back), Degree(second));
        }
        else if (kind == "pattern" && Relation(fill!) is { } id && picture(id) is { } bits && Pattern(bits) is { } name)
            said = new XElement(A + "pattFill", new XAttribute("prst", name), new XElement(A + "fgClr", Seen(Bgr(fore))), new XElement(A + "bgClr", Seen(back)));
        else
        {
            said = kind is null or "solid" or "background" ? new XElement(A + "solidFill", Seen(Bgr(fore))) : new XElement(Vml.Fill(shape, type));
            if (said.Element(A + "blip") is { } blip && look.Opacity < 1)
                blip.AddFirst(new XElement(A + "alphaModFix", new XAttribute("amt", Dml.Text(look.Opacity * 100000))));
        }
        FillFormat.Lay(properties, said, look.Fill != null);
    }

    static string? Relation(XElement fill) => (string?)fill.Attribute(O + "relid") ?? (string?)fill.Attribute(R + "id");

    /// <summary>How dark or light the second color is made of the first, as macros say it: 0 black, 0.5 the same, 1 white; null for a color of its own.</summary>
    static double? Degree(string? second)
    {
        if (second == null || Tinted().Match(second) is not { Success: true } match)
            return null;
        var part = Number(match.Groups[2].Value) is { } number ? Math.Clamp(number, 0, 255) / 510 : 0.5;
        return match.Groups[1].Value.StartsWith("l", StringComparison.OrdinalIgnoreCase) ? 1 - part : part;
    }

    /// <summary>The colors of a gradient and where each stands, from 0 to 1.</summary>
    static List<(double At, RgbColor Color)> Steps(string? text)
    {
        var steps = new List<(double At, RgbColor Color)>();
        foreach (var step in (text ?? "").Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            if (step.Split(' ', 2) is [var place, var name] && Vml.Fraction(place) is { } at && SheetNotes.Color(name) is { } color)
                steps.Add((at, color));
        }
        return steps;
    }

    /// <summary>The numbers of the way a gradient goes (MsoGradientStyle and which of its variants); null for one that has none, a variant of 0 for a gradient from the middle that has no number of its own.</summary>
    static (int Style, int Variant)? Numbered(XElement fill, string kind)
    {
        var focus = (int)Math.Round((Vml.Fraction((string?)fill.Attribute("focus")) ?? 0) * 100);
        if (kind == "gradient")
        {
            var angle = Number((string?)fill.Attribute("angle")) ?? 0;
            var style = Array.FindIndex(Lines, l => l.Angle == angle);
            return style >= 0 && Array.IndexOf(Lines[style].Focus, focus) is >= 0 and var variant ? (style + 1, variant + 1) : null;
        }
        var place = ((string?)fill.Attribute("focusposition") ?? "").Split(',');
        double Side(int i) => i < place.Length ? Vml.Fraction(place[i].Trim()) ?? 0 : 0;
        return (Side(0), Side(1)) switch
        {
            (0.5, 0.5) => (FromMiddle, focus switch { 100 => 1, 0 => 2, _ => 0 }),
            (0 or 1, 0 or 1) and var (x, y) when focus == 100 => (FromCorner, 1 + (int)x + 2 * (int)y),
            _ => null,
        };
    }

    /// <summary>The name of the pattern a picture of eight by eight points shows, the white ones in the color in front; null for another picture.</summary>
    static string? Pattern(byte[] picture)
    {
        if (PicturePixels.Decode(picture) is not (8, 8, var pixels))
            return null;
        var rows = new byte[8];
        for (var i = 0; i < 64; i++)
        {
            if (pixels[i * 4] >= 128)
                rows[i / 8] |= (byte)(0x80 >> i % 8);
        }
        foreach (var (name, tile) in PatternPresets.Tiles)
        {
            if (Enumerable.Range(0, 8).All(i => tile[i % tile.Length] == rows[i]))
                return name;
        }
        return null;
    }

    static readonly XName[] Said =
    [
        "type", "angle", "focus", "focusposition", "focussize", "colors", "method", "opacity", O + "opacity2", O + "relid", O + "title", O + "href", O + "althref", R + "id", R + "pict", R + "href", "src", "on", "color",
        "aspect", "origin", "position", "size", "alignshape",
    ];

    /// <summary>Gives a shape the fill that newer markup says.</summary>
    /// <param name="part">The part the shape stands in, which names the pictures.</param>
    public static void Give(LegacyShape shape, XElement properties, Workbook book, string part)
    {
        var said = Dml.Fill(properties);
        var seen = said is { Name.LocalName: not "noFill" };
        if (!seen)
            said = FillFormat.Unseen(properties);
        shape.Changed();
        var element = shape.Element!;
        shape.Put("filled", !seen ? "f" : new LegacyForm(element, null).IsOpen ? "t" : null);
        var fill = element.Element(V + "fill");
        if (fill == null)
            element.AddFirst(fill = new XElement(V + "fill"));
        fill.SetAttributeValue("on", null);
        if (said == null)
            return;
        foreach (var name in Said)
            fill.SetAttributeValue(name, null);
        fill.RemoveNodes();

        int Color(XElement? color) => DrawingColors.Value(book.DrawingColors, color ?? DrawingColors.Rgb(0xFFFFFF));
        int Kept(string name) => (int?)properties.Attribute(name) ?? 0xFFFFFF;
        var (fore, back, opacity) = (Kept(FillFormat.ForeName), Kept(FillFormat.BackName), 1.0);
        double? last = null;
        double? degree = null;
        switch (said.Name.LocalName)
        {
            case "solidFill":
                (fore, opacity) = (Color(Dml.Color(said)), DrawingColors.Alpha(Dml.Color(said)));
                break;
            case "pattFill":
                var (ink, ground) = (Dml.Color(said.Element(A + "fgClr")), Dml.Color(said.Element(A + "bgClr")));
                (fore, back, opacity) = (Color(ink), Color(ground), DrawingColors.Alpha(ink));
                if (ShapeLooks.Painted((string?)said.Attribute("prst") ?? "") is { } tile)
                    Pictured(DrawingMarkup.AddPicture(book.Package, part, tile), "pattern");
                break;
            case "blipFill":
                if ((string?)said.Element(A + "blip")?.Attribute(R + "embed") is { } id)
                    Pictured(id, said.Element(A + "tile") != null ? "tile" : "frame");
                opacity = Dml.Number(said.Element(A + "blip")?.Element(A + "alphaModFix"), "amt", 100000) / 100000;
                break;
            case "gradFill":
                var stops = said.Element(A + "gsLst")?.Elements(A + "gs").Select(s => (At: Dml.Number(s, "pos", 0) / 100000, Color: Dml.Color(s))).ToList() ?? [];
                if (stops.Count == 0)
                    break;
                var way = FillFormat.WayOf(said);
                if (way is null or { Colors: 3 })
                {
                    stops = [.. stops.OrderBy(s => s.At)];
                    (fore, back) = (Color(stops[0].Color), Color(stops[^1].Color));
                    if (stops.Count > 2 || stops[0].At > 0 || stops[^1].At < 1)
                        fill.SetAttributeValue("colors", string.Join(";", stops.Select(s => Place(s.At) + " " + Hex(Color(s.Color)))));
                    fill.SetAttributeValue("method", "none");
                }
                (opacity, last, degree) = (DrawingColors.Alpha(stops[0].Color), DrawingColors.Alpha(stops[^1].Color), way?.Colors == 1 ? way.Degree : null);
                Directed(way, said);
                break;
        }
        if (SheetNotes.Color((string?)element.Attribute("fillcolor")) is not { } now || Bgr(now) != fore)
            shape.Put("fillcolor", Hex(fore));
        if (degree is { } part1)
        {
            // The second color is so much of the first one that it is told by, whatever that becomes.
            fill.SetAttributeValue("color2", part1 switch
            {
                0.5 => "fill",
                < 0.5 => "fill darken(" + Dml.Text(part1 * 510) + ")",
                _ => "fill lighten(" + ((int)Math.Round((1 - part1) * 510, MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture) + ")",
            });
            fill.SetAttributeValue("method", "linear sigma");
        }
        else if (fill.Attribute("color2") is not { } behind || Behind(behind.Value, SheetNotes.Color(Hex(fore))!.Value) != back)
            fill.SetAttributeValue("color2", Hex(back));
        if (opacity < 1)
            fill.SetAttributeValue("opacity", Part(opacity));
        if (last is { } end && Math.Abs(end - opacity) > 1e-6)
            fill.SetAttributeValue(O + "opacity2", Part(end));

        void Pictured(string id, string type)
        {
            fill.SetAttributeValue(O + "relid", id);
            fill.SetAttributeValue(O + "title", "");
            fill.SetAttributeValue("type", type);
        }

        void Directed(FillFormat.NumberedWay? way, XElement gradient)
        {
            void Focus(int percent) => fill.SetAttributeValue("focus", percent == 0 ? null : percent.ToString(CultureInfo.InvariantCulture) + "%");
            void From(double x, double y, double across, double down)
            {
                static string Two(double a, double b) => (a == 0 ? "" : Short(a)) + (b == 0 ? "" : "," + Short(b));
                if (Two(x, y) is { Length: > 0 } position)
                {
                    fill.SetAttributeValue("focusposition", position);
                    fill.SetAttributeValue("focussize", Two(across, down));
                }
                fill.SetAttributeValue("type", "gradientRadial");
            }
            if (way is { Style: >= 1 and <= 4 })
            {
                var (angle, focus) = Lines[way.Style - 1];
                if (angle != 0)
                    fill.SetAttributeValue("angle", angle.ToString(CultureInfo.InvariantCulture));
                Focus(focus[Math.Clamp(way.Variant, 1, 4) - 1]);
                fill.SetAttributeValue("type", "gradient");
            }
            else if (way is { Style: FromCorner })
            {
                From((way.Variant - 1) % 2, (way.Variant - 1) / 2, 0, 0);
                Focus(100);
            }
            else if (way != null)
            {
                From(0.5, 0.5, 0, 0);
                Focus(way.Variant switch { 1 => 100, 2 => 0, _ => 50 });
            }
            else if (gradient.Element(A + "path") is { } path)
            {
                var inner = path.Element(A + "fillToRect");
                double Side(string name) => Dml.Number(inner, name, 0) / 100000;
                From(Side("l"), Side("t"), Math.Max(0, 1 - Side("l") - Side("r")), Math.Max(0, 1 - Side("t") - Side("b")));
                Focus(100);
            }
            else
            {
                // The angle counts the other way round and from a gradient that runs down.
                var angle = ((90 - Dml.Number(gradient.Element(A + "lin"), "ang", 0) / 60000) % 360 + 360) % 360;
                if (angle != 0)
                    fill.SetAttributeValue("angle", Text(angle));
                Focus(100);
                fill.SetAttributeValue("type", "gradient");
            }
            // From a corner or an edge the colors go to the far side of the shape and not to the nearest one.
            if (way is { Style: FromCorner })
                fill.Add(new XElement(O + "fill", new XAttribute(V + "ext", "view"), new XAttribute("type", "gradientCenter")));
        }
    }

    static string Hex(int bgr) => "#" + ((bgr & 0xFF) << 16 | bgr & 0xFF00 | bgr >> 16 & 0xFF).ToString("x6", CultureInfo.InvariantCulture);

    /// <summary>A part of a whole as Excel writes it: ".25", or in 65,536ths where it is not so round.</summary>
    static string Part(double value) => value * 100 == Math.Round(value * 100) ? Short(value) : Math.Round(value * 65536).ToString(CultureInfo.InvariantCulture) + "f";

    static string Place(double at) => at is 0 or 0.25 or 0.5 or 0.75 or 1 ? Short(at) : Math.Round(at * 65536).ToString(CultureInfo.InvariantCulture) + "f";

    static string Short(double value) => Text(value) is ['0', '.', .. var rest] ? "." + rest : Text(value);
}
