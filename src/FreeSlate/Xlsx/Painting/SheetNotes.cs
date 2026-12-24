using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The boxes of a sheet's notes as its VML drawing keeps them: where each lies, its fill, line and shadow, and its text
/// with the fonts of its runs. A run that names no font, or a text without runs, is in the workbook's default font
/// (measured). The comments of threads have no box.
/// </summary>
sealed partial class SheetNotes
{
    /// <summary>The box of a note.</summary>
    /// <param name="Anchor">Where it lies, as objects of the sheet do.</param>
    /// <param name="Shown">Whether it always shows, not only while the pointer rests on its cell.</param>
    /// <param name="Turn">How its text is turned: 0, 90 (from bottom to top), -90 (from top to bottom) or 255 (stacked).</param>
    /// <param name="Fitted">Whether the box is as large as its text rather than as its anchor says; its lines do not wrap then.</param>
    /// <param name="Plain">Whether some of the text says nothing of its font: the blanks its lines break after take room then (measured).</param>
    public sealed record Box(CellRef Cell, SheetDrawings.Anchor Anchor, bool Shown, List<RichTextRun> Runs, HorizontalAlignment Horizontal, VerticalAlignment Vertical, int Turn, bool Fitted, bool Plain, Look Look);

    /// <summary>How a box looks.</summary>
    /// <param name="Fill">Its color; null for a box that is not filled.</param>
    /// <param name="Opacity">How much of what lies below the fill covers, from 0 to 1.</param>
    /// <param name="Line">The color of its outline; null without one, and then no arrow leads to the cell either.</param>
    /// <param name="Weight">The outline's width in points.</param>
    /// <param name="Dash">How the outline is broken, as DrawingML names it; null for a solid one.</param>
    /// <param name="Shadow">Its shadow, black whatever color the file gives it (measured), or as much of it as covers what lies below; null without one.</param>
    /// <param name="Across">How far the shadow lies right of the box and below it, in points.</param>
    /// <param name="Special">A fill that is no plain color, in DrawingML: of two colors or a picture.</param>
    public sealed record Look(RgbColor? Fill, double Opacity, RgbColor? Line, double Weight, string? Dash, RgbColor? Shadow, double Across, double Down, XElement? Special);

    const double Emu = 9525;

    readonly SheetDrawings? special;

    /// <summary>The boxes, in the order they lie over each other: those in front last.</summary>
    public List<Box> Boxes { get; } = [];

    /// <summary>Whether the text of one of them has letters that go from right to left.</summary>
    public bool RightToLeft => rightToLeft ??= Boxes.Exists(b => b.Runs.Exists(r => Bidi.HasRightToLeft(r.Text)));

    bool? rightToLeft;

    /// <summary>What keeps the pictures the boxes are filled with, for the scenes that show them.</summary>
    public object? Pictures => special?.Pictures;

    SheetNotes(SheetDrawings? special) => this.special = special;

    /// <summary>The boxes of a sheet's notes; null for a sheet without any.</summary>
    public static SheetNotes? Read(Worksheet sheet)
    {
        if (!sheet.HasCells || sheet.Part is not { } part)
            return null;
        var notes = CommentEdits.Notes(sheet, new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1));
        if (notes.Count == 0)
            return null;
        var drawing = sheet.Workbook.Package.Relationships(part).FirstOrDefault(r => r.Is("vmlDrawing") && !r.External)?.Target;
        var read = new SheetNotes(drawing == null ? null : SheetDrawings.Of(sheet, drawing));
        var font = sheet.Workbook.Styles.DefaultFont;
        var order = new List<(int At, Box Box)>();
        foreach (var note in notes)
        {
            if (Parse(note.Shape) is { } shape && BoxOf(note, shape, font) is { } box)
                order.Add((ZOrder(shape), box));
        }
        read.Boxes.AddRange(order.OrderBy(b => b.At).Select(b => b.Box));
        return read.Boxes.Count > 0 ? read : null;
    }

    static readonly XNamespace V = "urn:schemas-microsoft-com:vml", O = "urn:schemas-microsoft-com:office:office", X = "urn:schemas-microsoft-com:office:excel";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    [GeneratedRegex(@"<br\s*/?>", RegexOptions.IgnoreCase)]
    private static partial Regex Break();

    /// <summary>A shape's markup as an element, which stands in the manner of an old HTML page; null where it cannot be read.</summary>
    static XElement? Parse(string markup)
    {
        try
        {
            return XElement.Parse($"<xml xmlns:v=\"{V}\" xmlns:o=\"{O}\" xmlns:x=\"{X}\" xmlns:r=\"{R}\">" + Break().Replace(markup, "<br/>").Replace("&nbsp;", "&#160;", StringComparison.Ordinal) + "</xml>").Elements().FirstOrDefault();
        }
        catch (XmlException)
        {
            return null;
        }
    }

    static int ZOrder(XElement shape) => Style(shape, "z-index") is { } text && int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var at) ? at : 0;

    /// <summary>What an element's style says of a property; null where it says nothing.</summary>
    static string? Style(XElement? element, string property)
    {
        foreach (var declaration in ((string?)element?.Attribute("style") ?? "").Split(';'))
        {
            if (declaration.IndexOf(':') is >= 0 and var colon && declaration.AsSpan(0, colon).Trim().Equals(property, StringComparison.OrdinalIgnoreCase))
                return declaration[(colon + 1)..].Trim();
        }
        return null;
    }

    static Box? BoxOf(CommentEdits.Note note, XElement shape, CellFont font)
    {
        if (shape.Elements(X + "ClientData").FirstOrDefault() is not { } data)
            return null;
        string? Field(string name) => data.Elements(X + name).FirstOrDefault()?.Value.Trim();
        if (Anchor(Field("Anchor"), shape) is not { } anchor)
            return null;
        var text = shape.Elements(V + "textbox").FirstOrDefault();
        var flow = Style(text, "layout-flow");
        var turn = Style(text, "mso-layout-flow-alt") switch
        {
            "bottom-to-top" => 90,
            "top-to-bottom" => 255,
            _ => flow is "vertical" or "vertical-ideographic" ? -90 : 0,
        };
        return new Box(note.Cell, anchor, data.Elements(X + "Visible").FirstOrDefault() is { } visible && visible.Value.Trim() is not ("False" or "f"), Runs(note.Comment, font),
            Field("TextHAlign") switch
            {
                "Center" => HorizontalAlignment.Center,
                "Right" => HorizontalAlignment.Right,
                "Justify" => HorizontalAlignment.Justify,
                "Distributed" => HorizontalAlignment.Distributed,
                _ => HorizontalAlignment.Left,
            },
            Field("TextVAlign") switch
            {
                "Center" => VerticalAlignment.Center,
                "Bottom" => VerticalAlignment.Bottom,
                "Justify" => VerticalAlignment.Justify,
                "Distributed" => VerticalAlignment.Distributed,
                _ => VerticalAlignment.Top,
            },
            turn, Style(text, "mso-fit-shape-to-text") is "t" or "true",
            !note.Comment.Descendants().Where(e => e.Name.LocalName == "r").All(r => r.Elements().Any(e => e.Name.LocalName == "rPr")) || !note.Comment.Descendants().Any(e => e.Name.LocalName == "r"), LookOf(shape));
    }

    /// <summary>An anchor as VML writes it, the column and row of each corner and the pixels into them ("2, 15, 1, 10, 4, 15, 5, 14"); null for another text.</summary>
    static SheetDrawings.Anchor? Anchor(string? text, XElement shape)
    {
        var numbers = (text ?? "").Split(',').Select(t => int.TryParse(t, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : -1).ToArray();
        if (numbers.Length != 8 || numbers.Any(n => n < 0))
            return null;
        static long Offset(int pixels) => (long)(pixels * Emu);
        return new SheetDrawings.Anchor(Math.Min(numbers[0], Grid.Columns - 1), Offset(numbers[1]), Math.Min(numbers[2], Grid.Rows - 1), Offset(numbers[3]),
            Math.Min(numbers[4], Grid.Columns - 1), Offset(numbers[5]), Math.Min(numbers[6], Grid.Rows - 1), Offset(numbers[7]), false, 0, 0, shape);
    }

    /// <summary>
    /// The box of a hidden note as it shows while the pointer rests on its cell: as large as it is, but where that of a new
    /// note lies, whatever its own place is. Not measured: Excel shows it so only under the user's own pointer.
    /// </summary>
    public static Box Pointed(Worksheet sheet, Box box)
    {
        var geometry = new DrawingEdits.Geometry(sheet);
        var (left, top) = geometry.Place((box.Anchor.Column, box.Anchor.ColumnOffset, box.Anchor.Row, box.Anchor.RowOffset));
        var (right, bottom) = geometry.Place((box.Anchor.ToColumn, box.Anchor.ToColumnOffset, box.Anchor.ToRow, box.Anchor.ToRowOffset));
        static int Pixels(long length) => (int)Math.Clamp(Math.Round(length / Emu), 1, 20000);
        return Anchor(CommentEdits.Beside(box.Cell, Pixels(right - left), Pixels(bottom - top), geometry), box.Anchor.Shape) is { } anchor ? box with { Anchor = anchor, Shown = true } : box;
    }

    /// <summary>The runs of a comment's text; what one leaves out of its font is as in the workbook's default font.</summary>
    static List<RichTextRun> Runs(XElement comment, CellFont font)
    {
        if (comment.Elements().FirstOrDefault(e => e.Name.LocalName == "text") is not { } text)
            return [];
        using var reader = text.CreateReader();
        reader.MoveToContent();
        var read = RichText.Read(reader);
        var runs = read is RichText rich ? rich.Runs(font, font) : [new RichTextRun(read as string ?? "", font)];
        // A tab takes no room (measured).
        return runs.ConvertAll(r => r.Text.AsSpan().ContainsAny('\r', '\t')
            ? r with { Text = r.Text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').Replace("\t", "", StringComparison.Ordinal) } : r);
    }

    // ---------------------------------------------------------------- the look

    static bool? Flag(string? text) => text switch { null => null, "t" or "true" or "1" or "True" => true, _ => false };

    /// <summary>A number VML writes as a part of 65536 ("32768f") or as it is; null for none.</summary>
    static double? Part(string? text)
    {
        if (string.IsNullOrEmpty(text))
            return null;
        var fixedPoint = text.EndsWith('f');
        return double.TryParse(fixedPoint ? text.AsSpan(0, text.Length - 1) : text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? fixedPoint ? value / 65536 : value : null;
    }

    /// <summary>A length of VML in points; a bare number is one of pixels, as in CSS.</summary>
    static double? Length(string? text) => text == null ? null : Docx.Vml.Length(text);

    /// <summary>A color of VML: "#ffffe1", "red", or a name of Windows with the number of the workbook's palette behind it ("infoBackground [80]").</summary>
    public static RgbColor? Color(string? text)
    {
        if (text == null)
            return null;
        var name = text.Split(' ')[0].ToLowerInvariant();
        if (name.StartsWith('#') && name.Length is 4 or 7 && uint.TryParse(name.AsSpan(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb))
        {
            if (name.Length == 4)
                rgb = (rgb >> 8 & 15) * 0x110000 | (rgb >> 4 & 15) * 0x1100 | (rgb & 15) * 0x11;
            return Rgb(rgb);
        }
        uint? known = name switch
        {
            "infobackground" => 0xFFFFE1, "infotext" or "windowtext" or "black" or "auto" => 0x000000, "window" or "white" => 0xFFFFFF, "red" => 0xFF0000, "yellow" => 0xFFFF00, "blue" => 0x0000FF,
            "green" => 0x008000, "lime" => 0x00FF00, "gray" => 0x808080, "silver" => 0xC0C0C0, "navy" => 0x000080, "maroon" => 0x800000, "olive" => 0x808000, "purple" => 0x800080,
            "teal" => 0x008080, "fuchsia" => 0xFF00FF, "aqua" => 0x00FFFF, "buttonface" => 0xF0F0F0, "buttontext" => 0x000000,
            _ => null,
        };
        return known is { } value ? Rgb(value) : null;
    }

    static RgbColor Rgb(uint rgb) => new((rgb >> 16 & 0xFF) / 255.0, (rgb >> 8 & 0xFF) / 255.0, (rgb & 0xFF) / 255.0);

    internal static Look LookOf(XElement shape)
    {
        XElement? Child(string name) => shape.Elements(V + name).FirstOrDefault();
        var (fill, stroke, shadow) = (Child("fill"), Child("stroke"), Child("shadow"));
        var filled = Flag((string?)fill?.Attribute("on")) ?? Flag((string?)shape.Attribute("filled")) ?? true;
        var color = Color((string?)shape.Attribute("fillcolor")) ?? Color((string?)fill?.Attribute("color")) ?? RgbColor.White;
        var opacity = Math.Clamp(Part((string?)fill?.Attribute("opacity")) ?? 1, 0, 1);
        var lined = Flag((string?)stroke?.Attribute("on")) ?? Flag((string?)shape.Attribute("stroked")) ?? true;
        var line = Color((string?)shape.Attribute("strokecolor")) ?? Color((string?)stroke?.Attribute("color")) ?? RgbColor.Black;
        var weight = Math.Clamp(Length((string?)shape.Attribute("strokeweight")) ?? Length((string?)stroke?.Attribute("weight")) ?? 0.75, 0, 100);
        var dash = (string?)stroke?.Attribute("dashstyle") switch
        {
            null or "solid" => null,
            "shortdash" or "ShortDash" => "sysDash",
            "shortdot" or "1 1" or "ShortDot" => "sysDot",
            "shortdashdot" => "sysDashDot",
            "shortdashdotdot" => "sysDashDotDot",
            "dot" => "dot",
            "dashdot" or "dashDot" => "dashDot",
            "longdash" or "longDash" => "lgDash",
            "longdashdot" or "longDashDot" => "lgDashDot",
            "longdashdotdot" or "longDashDotDot" => "lgDashDotDot",
            _ => "dash",
        };
        // A shadow lies 2 points off its shape where it does not say how far (measured).
        var offsets = ((string?)shadow?.Attribute("offset"))?.Split(',').Select(Length).ToArray();
        var cast = Flag((string?)shadow?.Attribute("on")) ?? false;
        return new Look(filled ? color : null, opacity, lined ? line : null, weight, dash,
            cast ? RgbColor.Black.WithAlpha(Part((string?)shadow!.Attribute("opacity")) ?? 1) : null, offsets is [{ } across, ..] ? across : 2, offsets is [_, { } down, ..] ? down : 2,
            filled ? Special(fill, color, Color((string?)fill?.Attribute("color2")) ?? RgbColor.White) : null);
    }

    /// <summary>
    /// A fill that is no plain color, as DrawingML writes it: from the second color at the top to the first at the bottom
    /// where it names no angle, or a picture stretched over the box (measured); null for a plain one.
    /// </summary>
    static XElement? Special(XElement? fill, RgbColor first, RgbColor second)
    {
        XElement Named(RgbColor color) => new(A + "srgbClr", new XAttribute("val", color.ToHex().TrimStart('#')));
        switch ((string?)fill?.Attribute("type"))
        {
            case "gradient" or "gradientUnscaled":
            {
                // The angle counts from the bottom up, turning as a clock's hand does not; a focus puts the second color between two of the first.
                var angle = Part((string?)fill!.Attribute("angle")) ?? 0;
                var focus = ((string?)fill.Attribute("focus"))?.TrimEnd('%') is { } text && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var percent) ? Math.Clamp(percent, -100, 100) : 0;
                var (from, to) = (second, first);
                var stops = new List<(double At, RgbColor Color)>();
                if (focus is 0 or 100 or -100)
                    stops.AddRange(focus == 0 ? [(0, from), (100, to)] : [(0, to), (100, from)]);
                else
                    stops.AddRange(focus > 0 ? [(0, to), (focus, from), (100, to)] : [(0, from), (-focus, to), (100, from)]);
                var degrees = ((90 + angle) % 360 + 360) % 360;
                return new XElement(A + "gradFill", new XElement(A + "gsLst", stops.Select(s => new XElement(A + "gs", new XAttribute("pos", (long)(s.At * 1000)), Named(s.Color)))),
                    new XElement(A + "lin", new XAttribute("ang", (long)(degrees * 60000)), new XAttribute("scaled", 0)));
            }
            case "frame" or "tile" when ((string?)fill!.Attribute(O + "relid") ?? (string?)fill.Attribute(R + "id")) is { } id:
                return new XElement(A + "blipFill", new XElement(A + "blip", new XAttribute(R + "embed", id)),
                    (string?)fill.Attribute("type") == "tile" ? new XElement(A + "tile", new XAttribute("sx", 100000), new XAttribute("sy", 100000), new XAttribute("flip", "none"), new XAttribute("algn", "tl"))
                        : new XElement(A + "stretch", new XElement(A + "fillRect")));
            default:
                return null;
        }
    }

    /// <summary>
    /// A box filled with more than a plain color, or with an outline that is broken, without its text: drawn as a shape of
    /// the sheet at a rectangle in points.
    /// </summary>
    public List<SceneItem> Render(Box box, SvgPaint paint, double x, double y, double width, double height, double weight)
    {
        if (special == null)
            return [];
        var look = box.Look;
        XElement Solid(RgbColor color, double opacity) => new(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", color.ToHex().TrimStart('#')),
            opacity < 1 ? new XElement(A + "alpha", new XAttribute("val", (long)Math.Round(opacity * 100000))) : null));
        var shape = SheetDrawings.Rectangle(look.Special != null ? new XElement(look.Special) : look.Fill is { } fill ? Solid(fill, look.Opacity) : new XElement(A + "noFill"),
            look.Line is { } line ? new XElement(A + "ln", new XAttribute("w", (long)Math.Round(weight * 12700)), Solid(line, 1), look.Dash is { } dash ? new XElement(A + "prstDash", new XAttribute("val", dash)) : null, new XElement(A + "miter", new XAttribute("lim", 800000)))
                : new XElement(A + "ln", new XElement(A + "noFill")));
        return special.Render(box.Anchor with { Shape = shape }, paint, x, y, width, height);
    }
}
