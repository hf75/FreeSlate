using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>What a fill is, by the numbers macros have for it (MsoFillType).</summary>
enum FillSort { Mixed = -2, Solid = 1, Patterned = 2, Gradient = 3, Textured = 4, Background = 5, Picture = 6 }

/// <summary>The fill at a place: solid, a pattern, a gradient or a picture, seen or not. What was measured of Excel stands in questions/vba/vbaexcel3/02-fills.</summary>
sealed class FillFormat(FormatPlace place)
{
    static readonly XNamespace A = Dml.A;
    const string HiddenFill = "{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}";

    /// <summary>The patterns by their numbers for macros (MsoPatternType), from 1 on.</summary>
    static readonly string[] Patterns =
    [
        "pct5", "pct10", "pct20", "pct25", "pct30", "pct40", "pct50", "pct60", "pct70", "pct75", "pct80", "pct90", "dkHorz", "dkVert", "dkDnDiag", "dkUpDiag", "smCheck", "trellis",
        "ltHorz", "ltVert", "ltDnDiag", "ltUpDiag", "smGrid", "dotDmnd", "wdDnDiag", "wdUpDiag", "dashUpDiag", "dashDnDiag", "narVert", "narHorz", "dashVert", "dashHorz", "lgConfetti", "lgGrid", "horzBrick", "lgCheck",
        "smConfetti", "zigZag", "solidDmnd", "diagBrick", "openDmnd", "plaid", "sphere", "weave", "dotGrid", "divot", "shingle", "wave", "horz", "vert", "cross", "dnDiag", "upDiag", "diagCross",
    ];

    /// <summary>The stops of the gradients that have numbers (MsoPresetGradientType), from 1 on: positions in thousandths of a percent and colors, as read from what Excel makes of each.</summary>
    static readonly string[] Presets =
    [
        "0 000082 30000 66008F 64999 BA0066 89999 FF0000 100000 FF8200",
        "0 000000 20000 000040 50000 400040 75000 8F0040 89999 F27300 100000 FFBF00",
        "0 000000 39999 0A128C 70000 181CC7 88000 7005D4 100000 8C3D91",
        "0 5E9EFF 39999 85C2FF 70000 C4D6EB 100000 FFEBFA",
        "0 DCEBF5 8000 83A7C3 13000 768FB9 21001 83A7C3 52000 FFFFFF 56000 9C6563 58000 80302D 71001 C0524E 94000 EBDAD4 100000 55261C",
        "0 FC9FCB 13000 F8B049 21001 F8B049 63000 FEE7F2 67000 F952A0 69000 C50849 82001 B43E85 100000 F8B049",
        "0 03D4A8 25000 21D6E0 75000 0087E6 100000 005CBF",
        "0 CCCCFF 17999 99CCFF 36000 9966FF 61000 CC99FF 82001 99CCFF 100000 CCCCFF",
        "0 FFF200 45000 FF7A00 70000 FF0300 100000 4D0808",
        "0 8488C4 53000 D4DEFF 83000 D4DEFF 100000 96AB94",
        "0 DDEBCF 50000 9CB86E 100000 156B13",
        "0 3399FF 16000 00CCCC 47000 9999FF 60001 2E6792 71001 3333CC 81000 1170FF 100000 006699",
        "0 FBEAC7 17999 FEE7F2 36000 FAC77D 61000 FBA97D 82001 FBD49C 100000 FEE7F2",
        "0 FFEFD1 64999 F0EBD5 100000 D1C39F",
        "0 D6B19C 30000 D49E6C 70000 A65528 100000 663012",
        "0 A603AB 21001 0819FB 35001 1A8D48 52000 FFFF00 73000 EE3F17 88000 E81766 100000 A603AB",
        "0 FF3399 25000 FF6633 50000 FFFF00 75000 01A78F 100000 3366FF",
        "0 E6DCAC 12000 E6D78A 30000 C7AC4C 45000 E6D78A 77000 C7AC4C 100000 E6DCAC",
        "0 FBE4AE 13000 BD922A 21001 BD922A 63000 FBE4AE 67000 BD922A 69000 835E17 82001 A28949 100000 FAE3B7",
        "0 825600 13000 FFA800 28000 825600 42999 FFA800 58000 825600 72000 FFA800 87000 825600 100000 FFA800",
        "0 FFFFFF 16000 1F1F1F 17999 FFFFFF 42000 636363 53000 CFCFCF 66000 CFCFCF 75999 1F1F1F 78999 FFFFFF 100000 7F7F7F",
        "0 CBCBCB 13000 5F5F5F 21001 5F5F5F 63000 FFFFFF 67000 B2B2B2 69000 292929 82001 777777 100000 EAEAEA",
        "0 FFFFFF 7001 E6E6E6 32001 7D8496 47000 E6E6E6 85001 7D8496 100000 E6E6E6",
        "0 000082 13000 0047FF 28000 000082 42999 0047FF 58000 000082 72000 0047FF 87000 000082 100000 0047FF",
    ];

    public FormatPlace Place => place;

    XElement? Own => Dml.Fill(place.Properties);

    // ---- The boxes of notes

    /// <summary>The colors in front and behind that the fill of a note's box keeps beside what it shows, as attributes of its properties.</summary>
    internal const string ForeName = "fore", BackName = "back";

    /// <summary>The attribute of a gradient in a note's box that says which of the numbered ways it goes.</summary>
    const string WayName = "way";

    /// <summary>One of the gradients that have numbers.</summary>
    /// <param name="Colors">Of how many colors it is: one that gets lighter or darker, two, or 3 for one of the ready ones.</param>
    /// <param name="Degree">How dark or light the only color gets.</param>
    internal sealed record NumberedWay(int Style, int Variant, int Colors, double Degree);

    internal static NumberedWay? WayOf(XElement? fill) => ((string?)fill?.Attribute(WayName))?.Split(' ') is [var style, var variant, var colors, var degree]
        ? new NumberedWay(int.Parse(style, CultureInfo.InvariantCulture), int.Parse(variant, CultureInfo.InvariantCulture), int.Parse(colors, CultureInfo.InvariantCulture), double.Parse(degree, CultureInfo.InvariantCulture)) : null;

    static XElement Numbered(XElement gradient, NumberedWay way)
    {
        gradient.SetAttributeValue(WayName, string.Create(CultureInfo.InvariantCulture, $"{way.Style} {way.Variant} {way.Colors} {way.Degree:R}"));
        return gradient;
    }

    /// <summary>A gradient of two colors, or of one that gets darker or lighter, in a note's box.</summary>
    internal static XElement Numbered(int style, int variant, XElement fore, XElement back, double? degree) =>
        Numbered(Gradient(style, variant, Two(style, variant, fore, back)), new NumberedWay(style, variant, degree != null ? 1 : 2, degree ?? 0));

    /// <summary>A gradient of many colors in a note's box.</summary>
    internal static XElement Numbered(int style, int variant, XElement[] stops) => Numbered(Gradient(style, variant, stops), new NumberedWay(style, variant, 3, 0));

    XElement? Kept(string name) => (int?)place.Properties?.Attribute(name) is { } color ? DrawingColors.Rgb(color) : null;

    /// <summary>Gives the fill of a note's box another color in front or behind, whether it shows it or not.</summary>
    void Keep(string name, XElement color)
    {
        place.Made.SetAttributeValue(name, DrawingColors.Value(place.Colors, color));
        var fore = name == ForeName;
        if (Said is { Name.LocalName: "pattFill" } pattern)
            Write(Recolored(pattern, fore ? "fgClr" : "bgClr", color));
        else if (Said is { Name.LocalName: "gradFill" } gradient && WayOf(gradient) is { Colors: 1 or 2 } way)
        {
            var one = way.Colors == 1 && fore;
            var (front, behind) = (Color(Fore), one ? new XElement(color) : Color(Back));
            if (one)
                DrawingColors.SetTint(behind, way.Degree * 2 - 1);
            Write(Numbered(way.Style, way.Variant, front, behind, one ? way.Degree : null));
        }
        else if (fore && Said is null or { Name.LocalName: "solidFill" })
            Write(Solid(color));
    }

    /// <summary>What is kept of a fill that is not seen.</summary>
    internal static XElement? Unseen(XElement properties) => Dml.Fill(Dml.Extension(properties, HiddenFill));

    /// <summary>Puts a fill into the properties of a shape: in its place, or where Excel keeps one that is not seen.</summary>
    internal static void Lay(XElement properties, XElement fill, bool seen)
    {
        Clear(properties);
        Dml.Put(properties, seen ? fill : new XElement(A + "noFill"), Dml.ShapeOrder);
        if (!seen)
            Hide(properties, fill, Dml.ShapeOrder);
    }

    static void Hide(XElement properties, XElement fill, string[] order) =>
        Dml.Extend(properties, HiddenFill, new XElement(Dml.A14 + "hiddenFill", new XAttribute(XNamespace.Xmlns + "a14", Dml.A14.NamespaceName), fill), order);

    // ---- What is said

    /// <summary>The fill as it is said, or kept while it is not seen, or given by the style; null where there is none at all.</summary>
    public XElement? Said => Own is { } own
        ? own.Name.LocalName != "noFill" ? own : Dml.Fill(Dml.Extension(place.Properties, HiddenFill))
        : place.StyledFill is { Name.LocalName: not "noFill" } styled ? styled : null;

    public bool Visible
    {
        get => Own is { } own ? own.Name.LocalName != "noFill" : place.StyledFill is { Name.LocalName: not "noFill" };
        set
        {
            if (value == Visible)
                return;
            place.Change(() =>
            {
                if (value)
                    // What never had a fill gets the light blue Office 97 filled with (measured on a label).
                    Write(Said is { } kept ? new XElement(kept) : Solid(DrawingColors.Rgb(0xE3E0BB)));
                else
                {
                    // Excel keeps the fill in an extension and shows it again when it is made visible.
                    var kept = Said is { } said ? new XElement(said) : null;
                    var properties = place.Made;
                    Clear(properties);
                    Dml.Put(properties, new XElement(A + "noFill"), place.Order);
                    if (kept != null && !place.IsText)
                        Hide(properties, kept, place.Order);
                }
            });
        }
    }

    static void Clear(XElement properties) => properties.Elements().Where(Dml.IsFill).Remove();

    /// <summary>Writes a fill, which is seen then; called within a change.</summary>
    void Write(XElement fill)
    {
        var properties = place.Made;
        Clear(properties);
        Dml.Extend(properties, HiddenFill, null, place.Order);
        Dml.Put(properties, fill, place.Order);
    }

    /// <summary>Gives the place a fill.</summary>
    public void Set(XElement fill) => place.Change(() => Write(fill));

    /// <summary>Changes the fill there is: what the style gives is written out first.</summary>
    public void Alter(Action<XElement> change) => place.Change(() =>
    {
        var fill = Said is { } said ? new XElement(said) : Solid(DrawingColors.Rgb(0xFFFFFF));
        change(fill);
        Write(fill);
    });

    static XElement Solid(XElement color) => new(A + "solidFill", color);

    /// <summary>Fills the place with a picture, as large as it is, or as a texture of many side by side.</summary>
    /// <param name="picture">The bytes of its file.</param>
    /// <exception cref="InvalidOperationException">Nothing here can be filled with a picture.</exception>
    public void MakePicture(byte[] picture, bool tiled)
    {
        if (place.PicturePart is not { } part)
            throw new InvalidOperationException("This cannot be filled with a picture.");
        place.Change(() =>
        {
            XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            Write(new XElement(A + "blipFill", new XAttribute("dpi", "0"), new XAttribute("rotWithShape", "1"),
                new XElement(A + "blip", new XAttribute(XNamespace.Xmlns + "r", r.NamespaceName), new XAttribute(r + "embed", DrawingMarkup.AddPicture(place.Book.Package, part, picture))), new XElement(A + "srcRect"),
                tiled ? new XElement(A + "tile", new XAttribute("tx", "0"), new XAttribute("ty", "0"), new XAttribute("sx", "100000"), new XAttribute("sy", "100000"), new XAttribute("flip", "none"), new XAttribute("algn", "tl"))
                    : new XElement(A + "stretch", new XElement(A + "fillRect"))));
        });
    }

    public FillSort Kind => Said?.Name.LocalName switch
    {
        "solidFill" => FillSort.Solid,
        "pattFill" => FillSort.Patterned,
        "gradFill" => FillSort.Gradient,
        "blipFill" => Said.Element(A + "tile") != null ? FillSort.Textured : FillSort.Picture,
        _ => FillSort.Mixed,
    };

    /// <summary>The color in front: of a gradient that of its first stop.</summary>
    public ColorSlot Fore => place.IsNote ? new(place, () => Kept(ForeName), color => Keep(ForeName, color)) : new(place, () => Said is not { } fill ? null : fill.Name.LocalName switch
    {
        "solidFill" => Dml.Color(fill),
        "pattFill" => Dml.Color(fill.Element(A + "fgClr")),
        "gradFill" => Dml.Color(Stops(fill).FirstOrDefault()),
        _ => null,
    }, color =>
    {
        switch (Said?.Name.LocalName)
        {
            case "pattFill":
                Write(Recolored(Said, "fgClr", color));
                break;
            case "gradFill":
                var fill = new XElement(Said);
                Stops(fill).FirstOrDefault()?.ReplaceNodes(new XElement(color));
                Write(fill);
                break;
            case "blipFill":
                break;
            default:
                Write(Solid(color));
                break;
        }
    });

    /// <summary>The color behind: a pattern's, or that of a gradient's last stop, which is the first color again where the gradient comes back to it. A solid fill has none: it is told to be white, and does not take another.</summary>
    public ColorSlot Back => place.IsNote ? new(place, () => Kept(BackName), color => Keep(BackName, color)) : new(place, () => Said is not { } fill ? null : fill.Name.LocalName switch
    {
        "pattFill" => Dml.Color(fill.Element(A + "bgClr")),
        "gradFill" => Dml.Color(Stops(fill).LastOrDefault()),
        _ => null,
    }, color =>
    {
        switch (Said?.Name.LocalName)
        {
            case "pattFill":
                Write(Recolored(Said, "bgClr", color));
                break;
            case "gradFill":
                var fill = new XElement(Said);
                Stops(fill).LastOrDefault()?.ReplaceNodes(new XElement(color));
                Write(fill);
                break;
        }
    });

    static XElement Recolored(XElement fill, string part, XElement color)
    {
        var made = new XElement(fill);
        Dml.Child(made, part, ["fgClr", "bgClr"]).ReplaceNodes(color);
        return made;
    }

    /// <summary>How much of the fill is not seen, 1 for nothing of it.</summary>
    public double Transparency
    {
        get => Said is not { } fill ? 1 : fill.Name.LocalName == "blipFill"
            ? 1 - Dml.Number(fill.Element(A + "blip")?.Element(A + "alphaModFix"), "amt", 100000) / 100000
            : 1 - DrawingColors.Alpha(fill.DescendantsAndSelf().Select(Dml.Color).FirstOrDefault(c => c != null));
        set => Alter(fill =>
        {
            if (fill.Name.LocalName == "blipFill")
            {
                if (fill.Element(A + "blip") is { } blip)
                {
                    blip.Elements(A + "alphaModFix").Remove();
                    if (value > 0)
                        blip.AddFirst(new XElement(A + "alphaModFix", new XAttribute("amt", Dml.Text((1 - value) * 100000))));
                }
                return;
            }
            foreach (var color in fill.Descendants().Where(Dml.IsColor))
                DrawingColors.SetAlpha(color, 1 - value);
        });
    }

    /// <summary>Makes the fill solid in the color in front.</summary>
    public void MakeSolid()
    {
        var color = Fore.Element is { } fore ? new XElement(fore) : DrawingColors.Rgb(0xFFFFFF);
        Set(Solid(color));
    }

    // ---- Patterns

    /// <summary>The number of the pattern (MsoPatternType), 0 where there is none.</summary>
    public int Pattern => Said is { Name.LocalName: "pattFill" } fill ? Array.IndexOf(Patterns, (string?)fill.Attribute("prst")) + 1 : 0;

    /// <summary>The name of a pattern's number; null for a number that has none.</summary>
    public static string? PatternName(int number) => number >= 1 && number <= Patterns.Length ? Patterns[number - 1] : null;

    public static int PatternNumber(string? name) => Array.IndexOf(Patterns, name) + 1;

    /// <summary>Lays a pattern in the color in front over the color behind.</summary>
    public void MakePattern(string name)
    {
        var (fore, back) = (Color(Fore), Color(Back));
        Set(new XElement(A + "pattFill", new XAttribute("prst", name), new XElement(A + "fgClr", fore), new XElement(A + "bgClr", back)));
    }

    static XElement Color(ColorSlot slot) => slot.Element is { } color ? new XElement(color) : DrawingColors.Rgb(0xFFFFFF);

    // ---- Gradients

    static IEnumerable<XElement> Stops(XElement? fill) => fill?.Element(A + "gsLst")?.Elements(A + "gs") ?? [];

    /// <summary>The stops of a gradient as the file lists them: Excel counts them so, not by their places.</summary>
    public IReadOnlyList<XElement> GradientStops => Said is { Name.LocalName: "gradFill" } fill ? [.. Stops(fill)] : [];

    internal static XElement Stop(double position, XElement color) => new(A + "gs", new XAttribute("pos", Dml.Text(position * 100000)), color);

    /// <summary>Fills with two colors that go over into one another.</summary>
    /// <param name="style">How: 1 from top to bottom, 2 from side to side, 3 and 4 aslant, 5 from a corner, 7 from the middle (MsoGradientStyle).</param>
    /// <param name="variant">Which of the four ways the style has.</param>
    /// <param name="second">The other color; the one behind where it is left out.</param>
    public void MakeGradient(int style, int variant, XElement? second = null)
    {
        var (fore, back) = (Color(Fore), second ?? Color(Back));
        if (place.IsNote)
            Set(Numbered(style, variant, fore, back, second != null ? (1 + DrawingColors.Tint(second)) / 2 : null));
        else
            Set(Gradient(style, variant, Two(style, variant, fore, back)));
    }

    static XElement[] Two(int style, int variant, XElement fore, XElement back) => (style, variant) switch
        {
            // From the middle the second way is the first with the colors exchanged, and from a corner all four have two.
            (7, 2) => [Stop(1, fore), Stop(0, back)],
            (5, _) or (_, 1 or 2) => [Stop(0, fore), Stop(1, back)],
            (_, 3) => [Stop(0, fore), Stop(0.5, back), Stop(1, new XElement(fore))],
            _ => [Stop(0.5, fore), Stop(0, back), Stop(1, new XElement(back))],
        };

    /// <summary>One of the gradients that have numbers.</summary>
    public void MakePreset(int style, int variant, int preset)
    {
        var text = Presets[preset - 1].Split(' ');
        XElement[] stops = [.. Enumerable.Range(0, text.Length / 2).Select(i => new XElement(A + "gs", new XAttribute("pos", text[i * 2]), new XElement(A + "srgbClr", new XAttribute("val", text[i * 2 + 1]))))];
        if (!place.IsNote)
            Set(Gradient(style, variant, stops));
        else
            place.Change(() =>
            {
                place.Made.SetAttributeValue(ForeName, DrawingColors.Value(place.Colors, Dml.Color(stops[0])!));
                place.Made.SetAttributeValue(BackName, DrawingColors.Value(place.Colors, Dml.Color(stops[^1])!));
                Write(Numbered(style, style == 7 && variant > 2 ? 0 : variant, stops));
            });
    }

    public static int PresetCount => Presets.Length;

    /// <summary>The number of the gradient whose stops these are; 0 for none.</summary>
    public int Preset
    {
        get
        {
            var text = string.Join(' ', GradientStops.Select(s => $"{(string?)s.Attribute("pos")} {(string?)Dml.Color(s)?.Attribute("val")}"));
            return Array.IndexOf(Presets, text) + 1;
        }
    }

    static XElement Gradient(int style, int variant, XElement[] stops)
    {
        XElement[] way;
        var made = new XElement(A + "tileRect");
        static XAttribute[] Sides(string first, string second, int part) => [new(first, part.ToString(CultureInfo.InvariantCulture)), new(second, part.ToString(CultureInfo.InvariantCulture))];
        if (style is 5 or 7)
        {
            var inner = new XElement(A + "fillToRect");
            if (style == 7)
                inner.Add(Sides("l", "t", 50000), Sides("r", "b", 50000));
            else
            {
                var (own, beyond) = variant switch { 1 => ("r b", "l t"), 2 => ("l b", "t r"), 3 => ("t r", "l b"), _ => ("l t", "r b") };
                inner.Add(Sides(own[..1], own[2..], 100000));
                made.Add(Sides(beyond[..1], beyond[2..], -100000));
            }
            way = [new XElement(A + "path", new XAttribute("path", "rect"), inner)];
        }
        else
        {
            var angle = style switch { 1 => 90, 2 => 0, 3 => 45, _ => 135 } + (variant is 2 or 4 ? 180 : 0);
            way = [new XElement(A + "lin", new XAttribute("ang", Dml.Text(angle * 60000.0)), new XAttribute("scaled", "1"))];
        }
        return new XElement(A + "gradFill", new XAttribute("flip", "none"), new XAttribute("rotWithShape", "1"), new XElement(A + "gsLst", stops), way, made);
    }

    /// <summary>How the gradient goes and which way (MsoGradientStyle and the variant from 1 to 4); null for one macros have no number for.</summary>
    public (int Style, int Variant)? Way
    {
        get
        {
            if (Said is not { Name.LocalName: "gradFill" } fill)
                return null;
            if (WayOf(fill) is { } way)
                return (way.Style, way.Variant);
            var stops = GradientStops;
            // Which way the stops go: three of them, the first in the middle of the list's places, is the fourth way.
            var (three, first) = (stops.Count == 3 && Dml.Color(stops[0])?.ToString() is { } color && (color == Dml.Color(stops[2])?.ToString() || Dml.Color(stops[1])?.ToString() == Dml.Color(stops[2])?.ToString()),
                Dml.Number(stops.FirstOrDefault(), "pos", 0));
            if (fill.Element(A + "lin") is { } line)
            {
                var angle = Dml.Number(line, "ang", 0) / 60000;
                var turned = angle >= 180;
                var style = (angle % 180) switch { 90 => 1, 0 => 2, 45 => 3, 135 => 4, > 0 and < 90 => 3, _ => 4 };
                return (style, (three ? 3 : 1) + (turned ? 1 : 0));
            }
            if (fill.Element(A + "path")?.Element(A + "fillToRect") is not { } inner)
                return null;
            var (l, t, r, b) = (Dml.Number(inner, "l", 0), Dml.Number(inner, "t", 0), Dml.Number(inner, "r", 0), Dml.Number(inner, "b", 0));
            if (l == 50000 && r == 50000)
                return (7, three ? 3 : 1);
            return (r, b, l, t) switch { (100000, 100000, _, _) => (5, 1), (_, 100000, 100000, _) => (5, 2), (100000, _, _, 100000) => (5, 3), _ => (5, 4) };
        }
    }

    /// <summary>The direction of a gradient along a line, in degrees; null for another.</summary>
    public double? Angle
    {
        get => Said?.Name.LocalName == "gradFill" && Said.Element(A + "lin") is { } line ? Dml.Number(line, "ang", 0) / 60000 : null;
        set => Alter(fill =>
        {
            if (fill.Element(A + "lin") is { } line && value is { } degrees)
                line.SetAttributeValue("ang", Dml.Text(degrees * 60000));
        });
    }

    /// <summary>
    /// How dark or light a gradient of one color ends: 0 black, 0.5 the color itself, 1 white. Null for one of two colors.
    /// </summary>
    public double? Degree
    {
        get
        {
            if (WayOf(Said) is { } way)
                return way.Colors == 1 ? way.Degree : null;
            var stops = GradientStops;
            if (stops.Count is not (2 or 3) || Dml.Color(stops[0]) is not { } first || Dml.Color(stops[^1]) is not { } second || first.Name != second.Name || (string?)first.Attribute("val") != (string?)second.Attribute("val"))
                return null;
            var change = DrawingColors.Tint(second) - DrawingColors.Tint(first);
            return (1 + change) / 2;
        }
    }

    /// <summary>Of how many colors the gradient is (MsoGradientColorType): one that gets darker or lighter, two, or 3 for one of the ready ones; 0 for no gradient.</summary>
    public int ColorType => Kind != FillSort.Gradient ? 0 : WayOf(Said) is { } way ? way.Colors : Preset > 0 ? 3 : Degree != null && GradientStops.Count == 2 ? 1 : 2;

    /// <summary>Adds a stop at a place of the list, at its end where none is given.</summary>
    public void Insert(XElement color, double position, int index) => Alter(fill =>
    {
        var stop = Stop(position, color);
        if (fill.Element(A + "gsLst") is { } list)
        {
            if (index > 0 && list.Elements(A + "gs").ElementAtOrDefault(index - 1) is { } next)
                next.AddBeforeSelf(stop);
            else
                list.Add(stop);
        }
    });

    public void RemoveStop(int index) => Alter(fill => Stops(fill).ElementAtOrDefault(index)?.Remove());

    /// <summary>Changes one stop, counted from 0 as the file lists them.</summary>
    public void AlterStop(int index, Action<XElement> change) => Alter(fill =>
    {
        if (Stops(fill).ElementAtOrDefault(index) is { } stop)
            change(stop);
    });

    public ColorSlot StopColor(int index) => new(place, () => Dml.Color(GradientStops.ElementAtOrDefault(index)), color => AlterStop(index, stop => stop.ReplaceNodes(color)));

    /// <summary>Whether the fill turns with what it fills.</summary>
    public bool Turns
    {
        get => (string?)Said?.Attribute("rotWithShape") is "1" or "true";
        set => Alter(fill =>
        {
            if (fill.Name.LocalName is "gradFill" or "blipFill")
                fill.SetAttributeValue("rotWithShape", value ? "1" : "0");
        });
    }
}
