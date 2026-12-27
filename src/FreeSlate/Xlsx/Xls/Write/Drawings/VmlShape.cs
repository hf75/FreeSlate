using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// A shape of the older markup (VML), in which .xlsx keeps the boxes of notes, form controls, embedded objects and the
/// pictures of headers, as the properties Office Art has for it. The two say the same in other words: VML was made from
/// these properties. Measured with the notes of 90 workbooks and the controls of 30.
/// </summary>
sealed class VmlShape
{
    const int Turn = 0x04, Lock = 0x7F, Left = 0x81, Top = 0x82, Right = 0x83, Bottom = 0x84, Wrap = 0x85, Anchor = 0x87, Flow = 0x88, Direction = 0x8B, TextMarks = 0xBF,
        CropTop = 0x100, CropBottom = 0x101, CropLeft = 0x102, CropRight = 0x103, Blip = 0x104, BlipName = 0x105, Contrast = 0x108, Brightness = 0x109, BlipMarks = 0x13F,
        Adjust = 0x147, Sites = 0x158, Outline = 0x17F,
        FillType = 0x180, FillColor = 0x181, FillOpacity = 0x182, FillBack = 0x183, FillBackOpacity = 0x184, FillMade = 0x185, FillBlip = 0x186, FillName = 0x187, FillAngle = 0x18B, FillFocus = 0x18C, FillToLeft = 0x18D, FillToTop = 0x18E, FillToRight = 0x18F, FillToBottom = 0x190,
        FillShades = 0x197, FillShadeType = 0x19C, FillMarks = 0x1BF,
        LineColor = 0x1C0, LineOpacity = 0x1C1, LineMade = 0x1C3, LineWidth = 0x1CB, LineStyle = 0x1CD, LineDash = 0x1CE, LineStart = 0x1D0, LineEnd = 0x1D1,
        LineStartWidth = 0x1D2, LineStartLength = 0x1D3, LineEndWidth = 0x1D4, LineEndLength = 0x1D5, LineJoin = 0x1D6, LineCap = 0x1D7, LineMarks = 0x1FF,
        ShadowColor = 0x201, ShadowMade = 0x203, ShadowOpacity = 0x204, ShadowX = 0x205, ShadowY = 0x206, ShadowMarks = 0x23F,
        ShapeMarks = 0x33F, CalloutMarks = 0x37F, Description = 0x381, GroupMarks = 0x3BF;

    /// <summary>Colors by their places among those of the workbook: the text and background of notes, and what the format calls the color itself.</summary>
    const int Scheme = 0x0800_0000, NoteBack = Scheme | 80, NoteText = Scheme | 81, Itself = 0x1000_00F4;

    readonly Dictionary<string, string> style;

    VmlShape(XElement element, XElement? type, VmlShape? group = null)
    {
        (Element, Type, Group) = (element, type, group);
        style = StyleOf(element);
        Client = Child("ClientData");
        Box = BoxIn(group);
        group?.Members.Add(this);
    }

    /// <summary>The group the shape belongs to; null for one that stands by itself.</summary>
    public VmlShape? Group { get; }

    /// <summary>The shapes and groups of a group, in their order.</summary>
    public List<VmlShape> Members { get; } = [];

    /// <summary>A shape by itself, without a type of others.</summary>
    public static VmlShape Of(XElement element) => new(element, null);

    public XElement Element { get; }

    /// <summary>The type it names (v:shapetype), which says what it does not say itself.</summary>
    public XElement? Type { get; }

    /// <summary>What Excel knows of it (x:ClientData).</summary>
    public XElement? Client { get; }

    /// <summary>What Excel takes it for: Note, Button, Checkbox, Pict, ...; null for a shape of no kind of its own.</summary>
    public string? Kind => BookWriter.Text(Client, "ObjectType");

    /// <summary>The number of its form. A rectangle, one with round corners and an ellipse are elements of their own.</summary>
    public int Form => Element.Name.LocalName switch { "rect" => ShapeForms.Rectangle, "roundrect" => Rounded, "oval" => ShapeForms.Ellipse, _ => Numbered };

    const int Rounded = 2;

    int Numbered => (Number(Attribute("spt")) ?? Number(Local(Type, "spt")) ?? Number(Attribute("type")?.Split("_t")[^1])) is >= 1 and <= 202 and var form ? (int)form : 0;

    /// <summary>What an object of the workbook names it by: the number of its shape.</summary>
    public string Name => Attribute("spid") ?? Attribute("id") ?? "";

    /// <summary>The shapes of a part, those within groups too, each with the type it names.</summary>
    public static List<VmlShape> Read(XElement? root)
    {
        const int Most = 100_000;
        var types = new Dictionary<string, XElement>(StringComparer.Ordinal);
        var groups = new Dictionary<XElement, VmlShape>();
        var shapes = new List<VmlShape>();
        VmlShape? GroupOf(XElement element) => element.Parent is { } parent ? groups.GetValueOrDefault(parent) : null;
        foreach (var element in root?.Descendants() ?? [])
        {
            switch (element.Name.LocalName)
            {
                case "group" when groups.Count < Most:
                    groups.Add(element, new VmlShape(element, null, GroupOf(element)));
                    break;
                case "shapetype" when Local(element, "id") is { } id:
                    types.TryAdd(id, element);
                    break;
                case "shape" or "rect" or "roundrect" or "oval" or "line" or "polyline" or "arc" or "image" when shapes.Count < Most:
                    shapes.Add(new VmlShape(element, types.GetValueOrDefault((Local(element, "type") ?? "").TrimStart('#')), GroupOf(element)));
                    break;
            }
        }
        return shapes;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Reading

    static string? Local(XElement? element, string name) => element?.Attributes().FirstOrDefault(a => a.Name.LocalName == name && !a.IsNamespaceDeclaration)?.Value;

    /// <summary>An attribute of the shape by its name without the namespace.</summary>
    public string? Attribute(string name) => Local(Element, name);

    public XElement? Child(string name) => Element.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    static Dictionary<string, string> StyleOf(XElement? element)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var part in (Local(element, "style") ?? "").Split(';'))
        {
            if (part.IndexOf(':') is > 0 and var colon)
                result[part[..colon].Trim()] = part[(colon + 1)..].Trim();
        }
        return result;
    }

    /// <summary>What the shape's style says of a name ("visibility"); null for nothing.</summary>
    public string? Style(string name) => style.GetValueOrDefault(name);

    /// <summary>A line of what Excel knows of the shape (x:TextHAlign); null where it is missing.</summary>
    public string? Fact(string name) => BookWriter.Child(Client, name)?.Value.Trim();

    /// <summary>Whether Excel knows something of the shape: there and not said to be false.</summary>
    public bool Is(string name) => Fact(name) is { } fact && !fact.Equals("False", StringComparison.OrdinalIgnoreCase) && fact is not "0";

    static double? Number(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? value : null;

    static bool? Yes(string? text) => text?.Trim() switch { null or "" => null, "t" or "true" or "1" or "True" => true, _ => false };

    /// <summary>A part of a whole: a fraction, or 65,536ths of it with an f behind.</summary>
    static double? Part(string? text) => text is not { Length: > 0 } ? null : text.EndsWith('f') ? Number(text[..^1]) / 65_536 : text.EndsWith('%') ? Number(text[..^1]) / 100 : Number(text);

    /// <summary>An angle in degrees, or in 65,536ths of one with fd behind.</summary>
    static double? Degrees(string? text) => text is not { Length: > 0 } ? null : text.EndsWith("fd", StringComparison.Ordinal) ? Number(text[..^2]) / 65_536 : Number(text);

    /// <summary>
    /// A length in EMU. A number without a unit counts pixels; the height of a letter (em, ex) is 10,160 EMU for Excel
    /// (measured: 67.5ex are 685,800).
    /// </summary>
    static double? Length(string? text)
    {
        text = text?.Trim();
        if (text is not { Length: > 0 })
            return null;
        var unit = text.Length;
        while (unit > 0 && char.IsAsciiLetter(text[unit - 1]))
            unit--;
        if (Number(text[..unit]) is not { } value)
            return null;
        return Math.Clamp(value * text[unit..].ToLowerInvariant() switch
        {
            "pt" => 12_700,
            "in" => 914_400,
            "cm" => 360_000,
            "mm" => 36_000,
            "pc" => 152_400,
            "emu" => 1,
            "em" or "ex" => 10_160,
            _ => 9_525,
        }, int.MinValue / 2, int.MaxValue / 2);
    }

    /// <summary>
    /// A color: red, green and blue, a color of the computer's by its name, or with a number behind it in brackets the one
    /// of that number among the workbook's, which is what counts then. Null where it says none.
    /// </summary>
    static int? Color(string? text)
    {
        text = text?.Trim();
        if (text is not { Length: > 0 })
            return null;
        if (text.EndsWith(']') && text.LastIndexOf('[') is >= 0 and var bracket && Number(text[(bracket + 1)..^1]) is >= 0 and < 0x10000 and var index)
            return Scheme | (int)index;
        if (text[0] == '#')
        {
            var digits = text[1..].Trim();
            if (digits.Length == 3)
                digits = string.Concat(digits.Select(c => new string(c, 2)));
            return digits.Length == 6 && int.TryParse(digits, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb) ? (rgb & 0xFF) << 16 | rgb & 0xFF00 | rgb >> 16 : null;
        }
        if (text == "fill")
            return 0x1000_00F0;
        // A color made from another one of the shape: "fill darken(118)".
        if (text.Split(' ') is [("fill" or "line" or "this") and var of, var made] && made.IndexOf('(') is > 0 and var open && Number(made[(open + 1)..].TrimEnd(')')) is >= 0 and <= 255 and var by
            && made[..open] switch { "darken" => 1, "lighten" => 2, "add" => 3, "subtract" => 4, "reversesubtract" => 5, "blackwhite" => 6, _ => 0 } is > 0 and var how)
        {
            return 0x1000_0000 | (int)by << 16 | how << 8 | of switch { "fill" => 0xF0, "line" => 0xF2, _ => 0xF4 };
        }
        // The HTML names, and those of the system's colors with their numbers there.
        return text.ToLowerInvariant() switch
        {
            "black" => 0,
            "white" => 0xFFFFFF,
            "red" => 0x0000FF,
            "lime" => 0x00FF00,
            "blue" => 0xFF0000,
            "yellow" => 0x00FFFF,
            "aqua" => 0xFFFF00,
            "fuchsia" => 0xFF00FF,
            "gray" => 0x808080,
            "silver" => 0xC0C0C0,
            "maroon" => 0x000080,
            "green" => 0x008000,
            "navy" => 0x800000,
            "olive" => 0x008080,
            "teal" => 0x808000,
            "purple" => 0x800080,
            "buttonface" or "threedface" => 0x1000_0000,
            "windowtext" => 0x1000_0001,
            "menu" => 0x1000_0002,
            "highlight" => 0x1000_0003,
            "highlighttext" => 0x1000_0004,
            "captiontext" => 0x1000_0005,
            "activecaption" => 0x1000_0006,
            "buttonhighlight" or "threedhighlight" => 0x1000_0007,
            "buttonshadow" or "threedshadow" => 0x1000_0008,
            "buttontext" => 0x1000_0009,
            "graytext" => 0x1000_000A,
            "inactivecaption" => 0x1000_000B,
            "inactivecaptiontext" => 0x1000_000C,
            "infobackground" => 0x1000_000D,
            "infotext" => 0x1000_000E,
            "menutext" => 0x1000_000F,
            "scrollbar" => 0x1000_0010,
            "window" => 0x1000_0011,
            "windowframe" => 0x1000_0012,
            "threedlightshadow" => 0x1000_0013,
            "threeddarkshadow" => 0x1000_0014,
            _ => null,
        };
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Writing

    /// <summary>What the shape is mirrored by, as marks of a shape.</summary>
    public (bool Across, bool Down) Flipped => Style("flip") is { } flip ? (flip.Contains('x'), flip.Contains('y')) : (false, false);

    /// <summary>How the text of the shape is turned: 0 not, 1 letter below letter, 2 upwards, 3 downwards.</summary>
    public int Turned
    {
        get
        {
            var box = StyleOf(Child("textbox"));
            return (box.GetValueOrDefault("layout-flow"), box.GetValueOrDefault("mso-layout-flow-alt")) switch
            {
                ("vertical-ideographic", _) => 1,
                ({ } flow, var other) when flow.StartsWith("vertical", StringComparison.Ordinal) => other switch { "top-to-bottom" => 1, "bottom-to-top" => 2, _ => 3 },
                _ => 0,
            };
        }
    }

    /// <summary>
    /// How the text is aligned and whether it is locked, as its record begins ([MS-XLS] 2.4.329 TxO). What the markup says
    /// of the paragraphs themselves (div) counts for nothing: Excel asks its own words.
    /// </summary>
    public int Alignment
    {
        get
        {
            static int Side(string? name) => name?.ToLowerInvariant() switch { "center" => 2, "right" or "bottom" => 3, "justify" => 4, "distributed" => 7, _ => 1 };
            return Side(Fact("TextHAlign")) << 1 | Side(Fact("TextVAlign")) << 4 | (Fact("LockText") == null || Is("LockText") ? 0x200 : 0);
        }
    }

    /// <summary>
    /// Where the shape lies, of which the cells and the pixels within them count (x:Anchor); null where that is not said.
    /// Whoever moves with its cells and grows with them says so, too.
    /// </summary>
    public (int Column, double ColumnOffset, int Row, double RowOffset, int ToColumn, double ToColumnOffset, int ToRow, double ToRowOffset)? Cells
    {
        get
        {
            if (Fact("Anchor")?.Split(',').Select(n => Number(n.Trim())).ToArray() is not { Length: 8 } parts || parts.Any(n => n is not (>= -1e6 and <= 1e7)))
                return null;
            static int Cell(double? n) => (int)Math.Max(0, n!.Value);
            return (Cell(parts[0]), parts[1]!.Value, Cell(parts[2]), parts[3]!.Value, Cell(parts[4]), parts[5]!.Value, Cell(parts[6]), parts[7]!.Value);
        }
    }

    /// <summary>What becomes of the shape when cells move, as its place says it: 1 it moves with them, 2 it also grows with them.</summary>
    /// <remarks>The marks stand for "do not": whoever says nothing moves and grows.</remarks>
    public int Moving => (Is("MoveWithCells") ? 1 : 0) | (Is("SizeWithCells") ? 2 : 0);

    /// <summary>
    /// How the sheet treats the shape, as its record has it: locked, printed, filled and lined as Excel chooses, all of which
    /// goes without saying; as large as it came, switched off, and made by Excel for its own use.
    /// </summary>
    public int Marks
    {
        get
        {
            int Said(string name, int mark) => Fact(name) == null || Is(name) ? mark : 0;
            return Said("Locked", 0x0001) | Said("PrintObject", 0x0010) | Said("AutoFill", 0x2000) | Said("AutoLine", 0x4000) | (Is("DefaultSize") ? 0x0004 : 0) | (Is("Disabled") ? 0x0080 : 0) | (Is("UIObj") ? 0x0100 : 0);
        }
    }

    /// <summary>How large the shape's style says it is, in EMU; null where it does not.</summary>
    public (double Width, double Height)? Size => Length(Style("width")) is > 0 and var width && Length(Style("height")) is > 0 and var height ? (width, height) : null;

    /// <summary>Where the shape's style puts it, in EMU from the sheet's corner; null where it does not.</summary>
    public (double Left, double Top, double Width, double Height)? Box { get; }

    /// <summary>The numbers of a shape in a group: its place in the group's coordinates.</summary>
    public (double Left, double Top, double Width, double Height)? Inner =>
        Number(Style("left")) is { } left && Number(Style("top")) is { } top && Number(Style("width")) is { } width && Number(Style("height")) is { } height ? (left, top, width, height) : null;

    /// <summary>The coordinates a group's shapes count in.</summary>
    public (double Left, double Top, double Width, double Height) Frame
    {
        get
        {
            static (double X, double Y)? Pair(string? text) => text?.Split(',') is [var x, var y] && Number(x) is { } across && Number(y) is { } down ? (across, down) : null;
            var (from, size) = (Pair(Attribute("coordorigin")) ?? (0, 0), Pair(Attribute("coordsize")) ?? (1000, 1000));
            return (from.X, from.Y, size.X, size.Y);
        }
    }

    /// <summary>The place of the shape: its own, or in a group that of its numbers in the group's coordinates.</summary>
    (double Left, double Top, double Width, double Height)? BoxIn(VmlShape? group)
    {
        if (group == null)
            return Length(Style("margin-left") ?? Style("left")) is { } left && Length(Style("margin-top") ?? Style("top")) is { } top && Size is var (width, height) ? (left, top, width, height) : null;
        if (group.Box is not { } outer || group.Frame is not { Width: not 0, Height: not 0 } frame || Inner is not { } inner)
            return null;
        var (scaleX, scaleY) = (outer.Width / frame.Width, outer.Height / frame.Height);
        const double Far = 1e12;
        static double Near(double value) => double.IsFinite(value) ? Math.Clamp(value, -Far, Far) : 0;
        return (Near(outer.Left + (inner.Left - frame.Left) * scaleX), Near(outer.Top + (inner.Top - frame.Top) * scaleY), Near(inner.Width * scaleX), Near(inner.Height * scaleY));
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Text

    /// <summary>
    /// The text of the shape's box as the page of old HTML it is: parts in one font each, a line feed for a br and between
    /// two paragraphs, one blank for any run of them but in a span that says to keep them (mso-spacerun). Null for a shape
    /// without a box for text.
    /// </summary>
    public List<(string Text, CellFont Font)>? Lines
    {
        get
        {
            if (Child("textbox") is not { } box)
                return null;
            var runs = new List<(string Text, CellFont Font)>();
            var last = '\n';
            void Add(string text, CellFont font)
            {
                if (text.Length == 0)
                    return;
                last = text[^1];
                if (runs.Count > 0 && runs[^1].Font == font)
                    runs[^1] = (runs[^1].Text + text, font);
                else
                    runs.Add((text, font));
            }
            void Read(XElement element, CellFont font, int depth)
            {
                const int Deepest = 64;
                if (depth > Deepest)
                    return;
                foreach (var node in element.Nodes())
                {
                    if (node is XText words)
                    {
                        var text = new StringBuilder();
                        foreach (var c in words.Value)
                        {
                            var blank = c is ' ' or '\t' or '\r' or '\n';
                            // Blanks at the start of a line and behind another blank belong to the markup.
                            if (!blank || (text.Length > 0 ? text[^1] : last) is not (' ' or '\n'))
                                text.Append(blank ? ' ' : c);
                        }
                        Add(text.ToString(), font);
                    }
                    if (node is not XElement part)
                        continue;
                    var name = part.Name.LocalName.ToLowerInvariant();
                    switch (name)
                    {
                        case "br":
                            Add("\n", font);
                            break;
                        case "span" when Local(part, "style")?.Contains("mso-spacerun:yes", StringComparison.OrdinalIgnoreCase) == true:
                            Add(part.Value.Replace('\r', ' ').Replace('\n', ' '), font);
                            break;
                        default:
                            if (name is "div" or "p" && runs.Count > 0)
                                Add("\n", font);
                            Read(part, name switch
                            {
                                "font" => font with
                                {
                                    Name = Local(part, "face") is { Length: > 0 } face ? face : font.Name, Size = Number(Local(part, "size")) is > 0 and <= 8_180 and var size ? size / 20 : font.Size,
                                    Color = Local(part, "color") is { } color ? Ink(color) : font.Color,
                                },
                                "b" => font with { Bold = true },
                                "i" => font with { Italic = true },
                                // A line of another kind than the usual one is a class of the page.
                                "u" => font with { Underline = Local(part, "class") is { Length: > 0 } || Local(part, "style")?.Contains("double", StringComparison.OrdinalIgnoreCase) == true ? UnderlineStyle.Double : UnderlineStyle.Single },
                                "s" or "strike" => font with { Strike = true },
                                "sup" => font with { VerticalAlign = FontVerticalAlign.Superscript },
                                "sub" => font with { VerticalAlign = FontVerticalAlign.Subscript },
                                _ => font,
                            }, depth + 1);
                            break;
                    }
                }
            }
            Read(box, new CellFont { Name = "Segoe UI", Size = 8 }, 0);
            // Blanks before the end are those of the markup.
            while (runs.Count > 0 && runs[^1].Text.TrimEnd(' ') is var text && text.Length < runs[^1].Text.Length)
            {
                var font = runs[^1].Font;
                runs.RemoveAt(runs.Count - 1);
                if (text.Length > 0)
                    runs.Add((text, font));
            }
            return [.. runs.Select(r => (r.Text.Replace('\u00A0', ' '), r.Font))];
        }
    }

    /// <summary>The color of a text: one of the workbook's or red, green and blue; null for the one that Excel chooses.</summary>
    static StyleColor? Ink(string text) => Color(text) switch
    {
        null => null,
        var color when (color & 0x1000_0000) != 0 => null,
        var color when (color & Scheme) != 0 => new StyleColor(ColorKind.Indexed, (uint)(color & 0xFFFF)!),
        var color => StyleColor.FromRgb((uint)((color & 0xFF) << 16 | color & 0xFF00 | color >> 16 & 0xFF)!),
    };

    /// <summary>Says how the shape looks.</summary>
    /// <param name="picture">The number of a picture by its relationship, 0 for one that is missing.</param>
    public void Set(ShapeProperties properties, Func<string, int> picture)
    {
        if (Degrees(Style("rotation")) is { } degrees && degrees % 360 != 0)
            properties.Set(Turn, (int)Math.Round(degrees % 360 * 65_536));
        Locks(properties);
        Words(properties);
        Proportions(properties);
        Paths(properties);
        // The box of a note as older versions of Excel and most others write it is the usual one, whatever else they say of its colors.
        var usual = Kind == "Note" && (Attribute("fillcolor") ?? "").Equals("#ffffe1", StringComparison.OrdinalIgnoreCase);
        Fill(properties, usual, picture);
        Line(properties, usual);
        Shadow(properties, usual);
        Picture(properties, picture);

        if (Attribute("alt") is { Length: > 0 } words)
            properties.Text(Description, words);
        if (Style("visibility") is { } visible)
            properties.Marks(GroupMarks, visible == "hidden" ? 0x0002_0002u : 0x0002_0000u);
        if (Yes(Attribute("button")) is { } button)
            properties.Marks(GroupMarks, button ? 0x0008_0008u : 0x0008_0000u);
        if (Yes(Attribute("print")) == false)
            properties.Marks(GroupMarks, 0x0001_0000);
        if (Yes(Attribute("allowincell")) == false)
            properties.Marks(GroupMarks, 0x8000_0000, recent: true);
    }

    void Locks(ShapeProperties properties)
    {
        var locks = Child("lock");
        foreach (var (name, mark) in ((string, uint)[])[("grouping", 0x001), ("adjusthandles", 0x002), ("text", 0x004), ("verticies", 0x008), ("cropping", 0x010), ("selection", 0x020),
            ("position", 0x040), ("aspectratio", 0x080), ("rotation", 0x100), ("ungrouping", 0x200)])
        {
            if (Yes(Local(locks, name)) is { } locked)
                properties.Marks(Lock, mark << 16 | (locked ? mark : 0));
        }
        if (Yes(Local(locks, "shapetype")) is { } type)
            properties.Marks(ShapeMarks, type ? 0x0008_0008u : 0x0008_0000u);
        if (Yes(Attribute("preferrelative")) == false)
            properties.Marks(ShapeMarks, 0x0010_0000);
    }

    void Words(ShapeProperties properties)
    {
        if (Style("mso-wrap-style") is { } wrap && wrap switch { "tight" => 1, "none" => 2, "square" => 0, _ => 0 } is > 0 and var wraps)
            properties.Set(Wrap, wraps);
        if (Style("v-text-anchor") is { } anchor && anchor switch { "middle" => 1, "bottom" => 2, "top-center" => 3, "middle-center" => 4, "bottom-center" => 5, _ => 0 } is > 0 and var place)
            properties.Set(Anchor, place);
        var box = Child("textbox");
        var look = StyleOf(box);
        // The two ways of the Far East count apart (measured).
        if (look.GetValueOrDefault("layout-flow") switch { "vertical-ideographic" => 1, "horizontal-ideographic" => 4, _ => Turned switch { 0 => 0, 1 => 5, 2 => 2, _ => 3 } } is > 0 and var flow)
            properties.Set(Flow, flow);
        if (look.GetValueOrDefault("mso-direction-alt") == "auto")
            properties.Set(Direction, 2);
        var insets = Attribute("insetmode");
        // Those a box says stay with it also where Excel does not go by them (measured).
        if (Local(box, "inset") is { } inset)
        {
            var sides = inset.Split(',');
            foreach (var (at, number) in ((int, int)[])[(0, Left), (1, Top), (2, Right), (3, Bottom)])
            {
                if (at < sides.Length && Length(sides[at]) is { } length)
                    properties.Set(number, (int)length);
            }
        }
        if (insets != null)
            properties.Marks(TextMarks, insets == "auto" ? 0x0008_0008u : 0x0008_0000u);
        if (look.GetValueOrDefault("mso-fit-shape-to-text") == "t")
            properties.Marks(TextMarks, 0x0002_0002);
        if (Yes(Local(box, "singleclick")) is { } single)
            properties.Marks(TextMarks, single ? 0x0010_0010u : 0x0010_0000u);
    }

    /// <summary>The numbers that say the proportions of its form, where it has other ones than those the form has of its own accord, and to which side a line of a callout runs.</summary>
    void Proportions(ShapeProperties properties)
    {
        if (Element.Name.LocalName == "roundrect")
        {
            const int Usual = 3600;
            if (Part(Attribute("arcsize")) is { } arc && (int)Math.Round(Math.Clamp(arc, 0, 0.5) * 21_600) is var round && round != Usual)
                properties.Set(Adjust, round);
        }
        else
        {
            var numbers = (Attribute("adj") ?? "").Split(',');
            for (var i = 0; i < Math.Min(numbers.Length, 8); i++)
            {
                if (Number(numbers[i]) is >= int.MinValue and <= int.MaxValue and var number)
                    properties.Set(Adjust + i, (int)number);
            }
        }
        foreach (var (name, mark) in ((string, uint)[])[("minusy", 0x04), ("minusx", 0x08)])
        {
            if (Yes(Local(Child("callout"), name)) is { } other)
                properties.Marks(CalloutMarks, mark << 16 | (other ? mark : 0));
        }
    }

    void Paths(ShapeProperties properties)
    {
        var path = Child("path");
        if (Local(path, "connecttype") is { } sites && sites switch { "none" => 0, "segments" => 1, "custom" => 3, _ => -1 } is >= 0 and var kind)
            properties.Set(Sites, kind);
        foreach (var (name, mark) in ((string, uint)[])[("fillok", 0x01), ("strokeok", 0x08), ("shadowok", 0x20)])
        {
            if (Yes(Local(path, name)) == true)
                properties.Marks(Outline, mark << 16 | mark);
        }
    }

    void Fill(ShapeProperties properties, bool usual, Func<string, int> picture)
    {
        var fill = Child("fill");
        if (usual)
            properties.Set(FillColor, NoteBack).Set(FillBack, NoteBack);
        else
        {
            if (Color(Attribute("fillcolor") ?? Local(fill, "color")) is { } color)
                properties.Set(FillColor, color);
            if (Color(Local(fill, "color2")) is { } back)
                properties.Set(FillBack, back);
        }
        if (Kind == "Note")
            properties.Set(FillMade, Itself);
        if (Part(Local(fill, "opacity")) is { } opacity && opacity < 1)
            properties.Set(FillOpacity, (int)Math.Round(Math.Max(0, opacity) * 65_536));
        if (Part(Local(fill, "opacity2")) is { } opacity2 && opacity2 < 1)
            properties.Set(FillBackOpacity, (int)Math.Round(Math.Max(0, opacity2) * 65_536));
        var type = Local(fill, "type");
        if ((type is "frame" or "tile" or "pattern") && (Local(fill, "relid") ?? Local(fill, "id")) is { } relationship && picture(relationship) is > 0 and var number)
        {
            properties.Set(FillType, type switch { "frame" => 3, "tile" => 2, _ => 1 }).Picture(FillBlip, number);
            // One that is said to have no name has none, one of which nothing is said is called as its part is (measured).
            if ((Local(fill, "title") ?? relationship) is { Length: > 0 } title)
                properties.Text(FillName, title);
            if (Yes(Local(fill, "recolor")) == true)
                properties.Marks(FillMarks, 0x0040_0040, recent: true);
            if (Yes(Local(fill, "rotate")) is { } turns)
                properties.Marks(FillMarks, turns ? 0x0020_0020u : 0x0020_0000u, recent: true);
        }
        else if (type is "gradient" or "gradientRadial")
        {
            // Beside the kinds of VML stands the kind of Office Art, where the two differ (o:fill).
            var own = Local(fill!.Elements().FirstOrDefault(e => e.Name.LocalName == "fill"), "type");
            properties.Set(FillType, own switch { "gradientUnscaled" => 4, "gradientCenter" => 5, _ => type == "gradient" ? 7 : 6 });
            if (Degrees(Local(fill, "angle")) is { } angle && angle != 0)
                properties.Set(FillAngle, (int)Math.Round(Math.Clamp(angle, -32_767, 32_767) * 65_536));
            if (Part(Local(fill, "focus")) is { } focus && focus != 0)
                properties.Set(FillFocus, (int)Math.Round(Math.Clamp(focus, -1, 1) * 100));
            // The inner field a gradient begins or ends at: its corner and its size here, its four sides there.
            var (corner, size) = (Two(Local(fill, "focusposition")), Two(Local(fill, "focussize")));
            foreach (var (id, side) in ((int, double)[])[(FillToLeft, corner.X), (FillToTop, corner.Y), (FillToRight, corner.X + size.X), (FillToBottom, corner.Y + size.Y)])
            {
                if (side != 0)
                    properties.Set(id, (int)Math.Round(Math.Clamp(side, -100, 100) * 65_536));
            }
            Shades(properties, Local(fill, "colors"));
            // How the colors between are reckoned: evenly, or as Office does, which knows of one color that gets darker or lighter besides.
            const int Evenly = 0, Usual = 0x4000_0003, OfOneColor = 0x08;
            if (Local(fill, "method") == "none")
                properties.Set(FillShadeType, Evenly);
            else if (Color(Local(fill, "color2")) is { } made && (made & 0x1000_00FF) == 0x1000_00F0)
                properties.Set(FillShadeType, Usual | OfOneColor);
        }
        if ((Yes(Local(fill, "on")) ?? Yes(Attribute("filled"))) is { } filled)
            properties.Marks(FillMarks, filled ? 0x0010_0010u : 0x0010_0000u);
        if (Yes(Local(fill, "detectmouseclick")) is { } hit)
            properties.Marks(FillMarks, hit ? 0x0001_0001u : 0x0001_0000u);
    }

    /// <summary>Two parts of a whole, of which nothing said is nothing: "1", ",.5".</summary>
    static (double X, double Y) Two(string? text)
    {
        var parts = (text ?? "").Split(',');
        return (Part(parts[0].Trim()) ?? 0, parts.Length > 1 ? Part(parts[1].Trim()) ?? 0 : 0);
    }

    /// <summary>The colors of a gradient of more than two and where each stands: "0 #03d4a8;.25 #21d6e0;1 #005cbf".</summary>
    static void Shades(ShapeProperties properties, string? colors)
    {
        var list = new BiffWriter();
        var count = 0;
        foreach (var shade in (colors ?? "").Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            if (count < 1000 && shade.Split(' ', 2) is [var at, var name] && Part(at) is { } place && Color(name) is { } color)
            {
                list.I32(color).I32((int)Math.Round(Math.Clamp(place, 0, 1) * 65_536));
                count++;
            }
        }
        if (count > 0)
            properties.List(FillShades, count, 8, list.Written);
    }

    void Line(ShapeProperties properties, bool usual)
    {
        var stroke = Child("stroke");
        if (usual)
            properties.Set(LineColor, NoteText);
        else if (Color(Attribute("strokecolor") ?? Local(stroke, "color")) is { } color)
            properties.Set(LineColor, color);
        if (Kind == "Note")
            properties.Set(LineMade, Itself);
        if (Part(Local(stroke, "opacity")) is { } opacity && opacity < 1)
            properties.Set(LineOpacity, (int)Math.Round(Math.Max(0, opacity) * 65_536));
        if (Length(Attribute("strokeweight") ?? Local(stroke, "weight")) is >= 0 and var weight && (int)weight != 9_525)
            properties.Set(LineWidth, (int)weight);
        void Choose(int id, string name, int usually, params string[] words)
        {
            if (Local(stroke, name) is { } word && Array.FindIndex(words, w => w.Equals(word, StringComparison.OrdinalIgnoreCase)) is >= 0 and var at && at != usually)
                properties.Set(id, at);
        }
        Choose(LineStyle, "linestyle", 0, "single", "thinThin", "thickThin", "thinThick", "thickBetweenThin");
        Choose(LineDash, "dashstyle", 0, "solid", "shortDash", "shortDot", "shortDashDot", "shortDashDotDot", "dot", "dash", "longDash", "dashDot", "longDashDot", "longDashDotDot");
        Choose(LineStart, "startarrow", 0, "none", "block", "classic", "diamond", "oval", "open");
        Choose(LineEnd, "endarrow", 0, "none", "block", "classic", "diamond", "oval", "open");
        Choose(LineStartWidth, "startarrowwidth", 1, "narrow", "medium", "wide");
        Choose(LineStartLength, "startarrowlength", 1, "short", "medium", "long");
        Choose(LineEndWidth, "endarrowwidth", 1, "narrow", "medium", "wide");
        Choose(LineEndLength, "endarrowlength", 1, "short", "medium", "long");
        // The corners of boxes are sharp where nothing says otherwise.
        Choose(LineJoin, "joinstyle", 1, "bevel", "miter", "round");
        Choose(LineCap, "endcap", 2, "round", "square", "flat");
        if ((Yes(Local(stroke, "on")) ?? Yes(Attribute("stroked"))) is { } drawn)
            properties.Marks(LineMarks, drawn ? 0x0008_0008u : 0x0008_0000u);
    }

    void Shadow(ShapeProperties properties, bool usual)
    {
        var shadow = Child("shadow");
        if (Kind != "Note" && shadow == null)
            return;
        if (usual)
            properties.Set(ShadowColor, NoteText);
        else if (Color(Local(shadow, "color")) is { } color)
            properties.Set(ShadowColor, color);
        if (Kind == "Note")
            properties.Set(ShadowMade, Itself);
        if (Part(Local(shadow, "opacity")) is { } opacity && opacity < 1)
            properties.Set(ShadowOpacity, (int)Math.Round(Math.Max(0, opacity) * 65_536));
        if (Local(shadow, "offset")?.Split(',') is [var across, var down, ..])
        {
            if (Length(across) is { } x && (int)x != 25_400)
                properties.Set(ShadowX, (int)x);
            if (Length(down) is { } y && (int)y != 25_400)
                properties.Set(ShadowY, (int)y);
        }
        properties.Marks(ShadowMarks, Yes(Local(shadow, "on")) == true ? 0x0002_0002u : 0x0002_0000u);
        if (Yes(Local(shadow, "obscured")) is { } obscured)
            properties.Marks(ShadowMarks, obscured ? 0x0001_0001u : 0x0001_0000u);
    }

    /// <summary>The picture a shape shows (v:imagedata), and what is cut off it.</summary>
    void Picture(ShapeProperties properties, Func<string, int> picture)
    {
        var image = Child("imagedata");
        if ((Local(image, "relid") ?? Local(image, "id") ?? Local(image, "pict")) is not { } relationship || picture(relationship) is not (> 0 and var number))
            return;
        properties.Picture(Blip, number);
        if (Local(image, "title") is { Length: > 0 } title)
            properties.Text(BlipName, title);
        foreach (var (name, id) in ((string, int)[])[("croptop", CropTop), ("cropbottom", CropBottom), ("cropleft", CropLeft), ("cropright", CropRight)])
        {
            if (Part(Local(image, name)) is { } cut && cut != 0)
                properties.Set(id, (int)Math.Round(Math.Clamp(cut, -100, 100) * 65_536));
        }
        if (Part(Local(image, "gain")) is >= 0 and <= 32_767 and var gain && gain != 1)
            properties.Set(Contrast, (int)Math.Round(gain * 65_536));
        if (Part(Local(image, "blacklevel")) is >= -1 and <= 1 and var level && level != 0)
            properties.Set(Brightness, (int)Math.Round(level * 65_536));
        if (Yes(Local(image, "bilevel")) == true)
            properties.Marks(BlipMarks, 0x0002_0002);
        if (Yes(Local(image, "grayscale")) == true)
            properties.Marks(BlipMarks, 0x0004_0004);
    }
}
