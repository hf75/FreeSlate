using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Metafiles;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// How a shape is filled, lined, shadowed and made solid, turned from DrawingML into properties of Office Art. What the
/// older versions cannot show at all (glow, soft edges, reflections, newer cameras) and what they show without its source
/// (colors of the theme, styles) is noted, so that the shape's own markup is kept beside it. The numbers are those Excel
/// 16 writes for shapes that differ in one trait each.
/// </summary>
/// <param name="properties">The shape's properties.</param>
/// <param name="colors">The colors of the workbook's theme.</param>
/// <param name="picture">The number of a picture by the name of its relationship, of the drawing's part or of the theme's where the markup is the theme's; 0 for none.</param>
/// <param name="pixels">The number of a picture of the store by its data.</param>
sealed class ShapeLooks(ShapeProperties properties, ColorContext colors, Func<string, XElement, int> picture, Func<byte[], int> pixels)
{
    const int
        PictureDouble = 0x10C, PictureMarks = 0x13F,
        FillType = 0x180, FillColor = 0x181, FillOpacity = 0x182, FillBackColor = 0x183, FillBackOpacity = 0x184, FillPicture = 0x186, FillAngle = 0x18B, FillFocus = 0x18C,
        FillToLeft = 0x18D, FillToTop = 0x18E, FillToRight = 0x18F, FillToBottom = 0x190, FillStops = 0x197, FillMarks = 0x1BF,
        LineColor = 0x1C0, LineOpacity = 0x1C1, LineBackColor = 0x1C2, LineType = 0x1C4, LinePicture = 0x1C5, LineWidth = 0x1CB, LineMiter = 0x1CC, LineCompound = 0x1CD, LineDash = 0x1CE,
        LineStart = 0x1D0, LineEnd = 0x1D1, LineStartWidth = 0x1D2, LineStartLength = 0x1D3, LineEndWidth = 0x1D4, LineEndLength = 0x1D5, LineJoin = 0x1D6, LineCap = 0x1D7, LineMarks = 0x1FF,
        ShadowType = 0x200, ShadowColor = 0x201, ShadowLight = 0x202, ShadowOpacity = 0x204, ShadowX = 0x205, ShadowY = 0x206, SecondX = 0x207, SecondY = 0x208,
        ShadowScaleX = 0x209, ShadowSkewX = 0x20A, ShadowScaleY = 0x20C, ShadowPerspective = 0x20E, ShadowOriginX = 0x210, ShadowOriginY = 0x211, ShadowBlur = 0x21C, ShadowMarks = 0x23F,
        Depth = 0x285, DepthColor = 0x287, SolidMarks = 0x2BF, ViewX = 0x2CB, ViewY = 0x2CC, OriginX = 0x2CE, OriginY = 0x2CF, SkewAngle = 0x2D0, SkewAmount = 0x2D1, ViewMarks = 0x2FF;

    /// <summary>One as the parts of a whole are kept: with 16 bits behind the point.</summary>
    const int One = 0x10000;

    const int White = 0xFFFFFF;

    /// <summary>Whether something of the markup is not in the properties.</summary>
    public bool Lost { get; private set; }

    /// <summary>A color as red, green and blue from the lowest byte up.</summary>
    static int Color(RgbColor color)
    {
        static int Byte(double part) => (int)Math.Round(Math.Clamp(part, 0, 1) * 255, MidpointRounding.AwayFromZero);
        return Byte(color.R) | Byte(color.G) << 8 | Byte(color.B) << 16;
    }

    static int Part(double value) => (int)Math.Clamp(Math.Round(value * One, MidpointRounding.AwayFromZero), int.MinValue, int.MaxValue);

    static double Share(XElement? element, string name, double usual = 0) => BookWriter.Number(element, name) is { } value ? value / 100_000 : usual;

    static XElement? Child(XElement? element, string name) => BookWriter.Child(element, name);

    /// <summary>The element that says how something is filled, among the children of another.</summary>
    static XElement? FillOf(XElement? container) =>
        container?.Elements().FirstOrDefault(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill");

    /// <summary>
    /// The fill, line or effects a shape would have if it showed them: Office keeps them where it reads files of older
    /// versions, whose shapes always had them, in an extension.
    /// </summary>
    static XElement? Hidden(XElement? own, string name) =>
        Child(own, "extLst")?.Elements().SelectMany(e => e.Elements()).FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>The color of an element that holds one; a color the theme names is told with its source lost.</summary>
    RgbColor Ink(XElement? holder, ColorContext context)
    {
        var element = holder?.Elements().FirstOrDefault(e => e.Name.LocalName is "schemeClr" or "srgbClr" or "sysClr" or "scrgbClr" or "prstClr" or "hslClr");
        if (element?.Name.LocalName == "schemeClr")
            Lost = true;
        return Shaded(element, context) ?? context.ResolveChild(holder) ?? RgbColor.Black;
    }

    /// <summary>The color a color's element says.</summary>
    public static RgbColor ColorOf(XElement element, ColorContext context) => Shaded(element, context) ?? context.Resolve(element);

    /// <summary>The color an element holds; null where it holds none.</summary>
    public static RgbColor? ColorIn(XElement? holder, ColorContext context) =>
        holder?.Elements().FirstOrDefault(e => e.Name.LocalName is "schemeClr" or "srgbClr" or "sysClr" or "scrgbClr" or "prstClr" or "hslClr") is { } element ? ColorOf(element, context) : null;

    /// <summary>
    /// A color with what is done to it one after the other, or null where that is nothing special. Excel shades, tints and
    /// inverts in light as sRGB defines it: 5B9BD5 shaded to a half is 41719C, 3070C0 inverted FCECB7; gray weighs the
    /// parts as they are written: 3070C0 becomes 686868.
    /// </summary>
    static RgbColor? Shaded(XElement? element, ColorContext context)
    {
        if (element?.Elements().Any(e => e.Name.LocalName is "shade" or "tint" or "inv" or "gray" or "gamma" or "invGamma") != true)
            return null;
        static double Light(double part) => part <= 0.04045 ? part / 12.92 : Math.Pow((part + 0.055) / 1.055, 2.4);
        static double Part(double light) => light <= 0.0031308 ? light * 12.92 : 1.055 * Math.Pow(light, 1 / 2.4) - 0.055;
        static RgbColor Each(RgbColor c, Func<double, double> change) => new RgbColor(change(c.R), change(c.G), change(c.B), c.A).Clamp();
        var color = context.Resolve(new XElement(element.Name, element.Attributes()));
        foreach (var change in element.Elements())
        {
            var value = Share(change, "val");
            color = change.Name.LocalName switch
            {
                "shade" => Each(color, c => Part(Light(c) * value)),
                "tint" => Each(color, c => Part(1 - (1 - Light(c)) * value)),
                "inv" => Each(color, c => Part(1 - Light(c))),
                "gamma" => Each(color, Part),
                "invGamma" => Each(color, Light),
                "gray" when 0.2126 * color.R + 0.7152 * color.G + 0.0722 * color.B is var gray => Each(color, _ => gray),
                _ => ColorContext.ApplyTransforms(color, [change]),
            };
        }
        return color;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Fills

    /// <summary>The shape's fill: its own, or the one of the theme its style names.</summary>
    /// <param name="own">What holds the shape's own fill (xdr:spPr).</param>
    /// <param name="style">The shape's style.</param>
    public void Fill(XElement? own, XElement? style)
    {
        var (fill, context) = (FillOf(own), colors);
        if (style != null)
        {
            Lost = true;
            if (fill == null && Child(style, "fillRef") is { } reference)
            {
                fill = colors.Theme.FillStyle(BookWriter.Whole(reference, "idx", 0, 2000) ?? 0);
                context = colors.WithPlaceholder(colors.ResolveChild(reference));
            }
        }
        switch (fill?.Name.LocalName)
        {
            case null or "noFill":
            {
                var lost = Lost;
                if (FillOf(Hidden(own, "hiddenFill")) is { } hidden)
                    Filled(hidden, colors);
                properties.Marks(FillMarks, 0x0010_0000);
                Lost = lost;
                break;
            }
            case var _ when Filled(fill, context):
                break;
            // A fill of the group's, of which the format knows nothing, or a picture it cannot hold.
            default:
                properties.Marks(FillMarks, 0x0010_0000);
                Lost = true;
                break;
        }
    }

    /// <summary>A fill of a kind the format has; false for another.</summary>
    bool Filled(XElement fill, ColorContext context)
    {
        switch (fill.Name.LocalName)
        {
            case "solidFill":
                Solid(Ink(fill, context));
                return true;
            case "gradFill":
                Gradient(fill, context);
                return true;
            case "pattFill":
                Pattern(fill, context);
                return true;
            case "blipFill":
                return Picture(fill);
            default:
                return false;
        }
    }

    void Solid(RgbColor color)
    {
        // White is what a fill is without a word.
        if (Color(color) is not White and var ink)
            properties.Set(FillColor, ink);
        properties.Marks(FillMarks, 0x0010_0010);
        if (color.A < 1)
            properties.Set(FillOpacity, Part(color.A));
    }

    void Gradient(XElement fill, ColorContext context)
    {
        var stops = BookWriter.Children(Child(fill, "gsLst"), "gs").Select(s => (At: Math.Clamp(Share(s, "pos"), 0, 1), Color: Ink(s, context))).OrderBy(s => s.At).Take(1000).ToList();
        if (stops.Count == 0)
        {
            properties.Marks(FillMarks, 0x0010_0000);
            return;
        }
        var (first, last) = (stops[0].Color, stops[^1].Color);
        var focus = 100;
        // A middle between two equal ends has a word of its own; other steps stand in a list.
        if (stops.Count == 3 && stops[0].At == 0 && Math.Abs(stops[1].At - 0.5) < 1e-9 && stops[2].At >= 1 && first == last)
            (focus, last) = (50, stops[1].Color);
        else if (stops.Count > 2 || stops[0].At > 0 || stops[^1].At < 1)
        {
            var list = new BiffWriter();
            foreach (var stop in stops)
                list.I32(Color(stop.Color)).I32(Part(stop.At));
            properties.List(FillStops, stops.Count, 8, list.Written);
            // How clear each step is has no place there.
            Lost |= stops.Exists(s => s.Color.A < 1);
        }
        properties.Set(FillColor, Color(first)).Set(FillBackColor, Color(last)).Set(FillFocus, focus).Marks(FillMarks, 0x0010_0010);
        if (first.A < 1)
            properties.Set(FillOpacity, Part(first.A));
        if (last.A < 1)
            properties.Set(FillBackOpacity, Part(last.A));
        if (Child(fill, "lin") is { } line)
        {
            // The angle counts the other way round and from a gradient that runs down.
            var angle = (90 - (BookWriter.Number(line, "ang") ?? 0) / 60_000) % 360;
            if (angle < 0)
                angle += 360;
            properties.Set(FillType, BookWriter.Flag(line, "scaled") ? 7 : 4);
            if (angle != 0)
                properties.Set(FillAngle, Part(angle));
        }
        else if (Child(fill, "path") is { } path)
        {
            var kind = BookWriter.Text(path, "path");
            properties.Set(FillType, kind == "rect" ? 5 : 6);
            // Circles become gradients that follow the shape.
            Lost |= kind == "circle";
            var focal = Child(path, "fillToRect");
            foreach (var (id, side) in ((int, double)[])[(FillToLeft, Share(focal, "l")), (FillToTop, Share(focal, "t")), (FillToRight, 1 - Share(focal, "r")), (FillToBottom, 1 - Share(focal, "b"))])
            {
                if (side != 0)
                    properties.Set(id, Part(side));
            }
        }
        Turning(fill);
    }

    /// <summary>Whether a fill turns with the shape.</summary>
    void Turning(XElement fill)
    {
        if (BookWriter.Text(fill, "rotWithShape") != null)
            properties.Marks(FillMarks, BookWriter.Flag(fill, "rotWithShape") ? 0x0020_0020u : 0x0020_0000u, recent: true);
    }

    void Pattern(XElement fill, ColorContext context)
    {
        var name = BookWriter.Text(fill, "prst") ?? "pct5";
        var (ink, ground) = (Child(fill, "fgClr"), Child(fill, "bgClr"));
        var number = Tile(name);
        properties.Set(FillType, 1).Set(FillColor, ink == null ? 0 : Color(Ink(ink, context))).Set(FillBackColor, ground == null ? 0xFFFFFF : Color(Ink(ground, context)));
        if (number > 0)
            properties.Picture(FillPicture, number);
        properties.Marks(FillMarks, 0x0010_0010);
        // Six patterns were not in Office 97.
        Lost |= name is "horz" or "vert" or "cross" or "dnDiag" or "upDiag" or "diagCross";
    }

    /// <summary>
    /// The picture a pattern is painted from: white where its color shows, black where the ground does. Excel has a PNG for
    /// fills and for lines a bitmap of one bit for each pixel, without which it does not know the pattern again.
    /// </summary>
    int Tile(string name, bool line = false) => Painted(name, line) is { } picture ? pixels(picture) : 0;

    /// <summary>The picture a pattern is painted from; null for a pattern that is not known.</summary>
    public static byte[]? Painted(string name, bool line = false)
    {
        if (!PatternPresets.Tiles.TryGetValue(name, out var rows))
            return null;
        if (line)
        {
            // Two colors, 72 pixels to an inch, eight rows of four bytes from the lowest up.
            var bits = new BiffWriter().I32(40).I32(8).I32(8).U16(1).U16(1).I32(0).I32(32).I32(0xB89).I32(0xB89).I32(2).I32(2).U32(0xFFFFFF).U32(0);
            for (var row = 7; row >= 0; row--)
                bits.U8(~rows[row % rows.Length] & 0xFF).Zeros(3);
            return bits.ToArray();
        }
        var rgba = new byte[8 * 8 * 4];
        for (var i = 0; i < 64; i++)
        {
            var ink = (rows[(i / 8) % rows.Length] & 0x80 >> i % 8) != 0;
            rgba[i * 4] = rgba[i * 4 + 1] = rgba[i * 4 + 2] = ink ? (byte)0xFF : (byte)0;
            rgba[i * 4 + 3] = 0xFF;
        }
        return Png.Encode(8, 8, rgba);
    }

    /// <summary>A picture that fills the shape; false for one that is not there or cannot be kept.</summary>
    bool Picture(XElement fill)
    {
        var blip = Child(fill, "blip");
        var number = BookWriter.RelationshipId(blip, "embed") is { Length: > 0 } id ? picture(id, fill) : 0;
        var tile = Child(fill, "tile");
        properties.Set(FillType, tile != null ? 2 : 3).Marks(PictureMarks, 0x0006_0000);
        properties.Marks(FillMarks, BookWriter.Flag(fill, "rotWithShape", true) ? 0x0060_0060u : 0x0060_0040u, recent: true);
        if (number == 0)
            return false;
        properties.Picture(FillPicture, number).Marks(FillMarks, 0x0010_0010);
        if (Child(blip, "alphaModFix") is { } alpha && Share(alpha, "amt", 1) is < 1 and var opacity)
            properties.Set(FillOpacity, Part(opacity));
        // Where a picture lies within the shape, and how its tiles are moved and sized, is not kept.
        Lost |= Child(fill, "srcRect")?.HasAttributes == true || Child(Child(fill, "stretch"), "fillRect")?.HasAttributes == true || tile != null
            && (Share(tile, "sx", 1) != 1 || Share(tile, "sy", 1) != 1 || BookWriter.Number(tile, "tx") is not (null or 0) || BookWriter.Number(tile, "ty") is not (null or 0) || BookWriter.Text(tile, "flip") is not (null or "none"));
        return true;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Lines

    /// <summary>The shape's line: what the shape says of it, the rest from the line of the theme its style names.</summary>
    /// <param name="own">What holds the shape's own line (xdr:spPr).</param>
    /// <param name="style">The shape's style.</param>
    /// <param name="open">Whether the shape is a line itself or has an outline of its own, which may end in arrows.</param>
    /// <param name="locked">Whether the user may not change its arrows.</param>
    public void Line(XElement? own, XElement? style, bool open, bool locked = false)
    {
        var arrows = locked ? 0x0010_0000u : open ? 0x0010_0010u : 0;
        var line = Child(own, "ln");
        XElement? themed = null;
        var context = colors;
        if (Child(style, "lnRef") is { } reference)
        {
            Lost = true;
            themed = colors.Theme.LineStyle(BookWriter.Whole(reference, "idx", 0, 1000) ?? 0);
            context = colors.WithPlaceholder(colors.ResolveChild(reference));
        }
        var (fill, inks) = FillOf(line) is { } said ? (said, colors) : (FillOf(themed), context);
        if (fill == null || fill.Name.LocalName == "noFill")
        {
            // A line that is not shown keeps how wide it is and how it is drawn.
            var lost = Lost;
            if (Hidden(own, "hiddenLine") is { } hidden && FillOf(hidden) is { } unseen && unseen.Name.LocalName != "noFill")
            {
                Lined(hidden, null, unseen, colors);
                properties.Marks(LineMarks, arrows);
            }
            else if (line != null || themed != null)
                Lined(line, themed, null, colors);
            properties.Marks(LineMarks, 0x0008_0000);
            Lost = lost;
            return;
        }
        Lined(line, themed, fill, inks);
        properties.Marks(LineMarks, 0x0008_0008 | arrows);
    }

    void Lined(XElement? line, XElement? themed, XElement? fill, ColorContext inks)
    {
        switch (fill?.Name.LocalName)
        {
            case null:
                break;
            case "solidFill":
            {
                var ink = Ink(fill, inks);
                if (Color(ink) is not 0 and var color)
                    properties.Set(LineColor, color);
                if (ink.A < 1)
                    properties.Set(LineOpacity, Part(ink.A));
                break;
            }
            case "pattFill":
            {
                var (front, back) = (Child(fill, "fgClr"), Child(fill, "bgClr"));
                properties.Set(LineColor, front == null ? 0 : Color(Ink(front, inks))).Set(LineBackColor, back == null ? 0xFFFFFF : Color(Ink(back, inks)));
                if (Tile(BookWriter.Text(fill, "prst") ?? "pct5", line: true) is > 0 and var number)
                    properties.Set(LineType, 1).Picture(LinePicture, number);
                break;
            }
            // Lines of several colors are black.
            default:
                properties.Set(LineColor, 0);
                Lost = true;
                break;
        }
        string? Said(string name) => BookWriter.Text(line, name) ?? BookWriter.Text(themed, name);
        XElement? Told(params string[] names) => line?.Elements().FirstOrDefault(e => names.Contains(e.Name.LocalName)) ?? themed?.Elements().FirstOrDefault(e => names.Contains(e.Name.LocalName));
        const int Usual = 9525, Widest = 20_116_800;
        var width = BookWriter.Whole(line, "w", 0, Widest) ?? BookWriter.Whole(themed, "w", 0, Widest) ?? Usual;
        if (width != Usual)
            properties.Set(LineWidth, width);
        if (Said("cap") switch { "rnd" => 0, "sq" => 1, _ => -1 } is >= 0 and var cap)
            properties.Set(LineCap, cap);
        if (Said("cmpd") switch { "dbl" => 1, "thickThin" => 2, "thinThick" => 3, "tri" => 4, _ => 0 } is > 0 and var compound)
            properties.Set(LineCompound, compound);
        if (Said("algn") is { } align)
            properties.Marks(LineMarks, align == "in" ? 0x0040_0040u : 0x0040_0000u, recent: true);
        var dash = Told("prstDash", "custDash");
        if (dash?.Name.LocalName == "custDash")
            Lost = true;
        else if (BookWriter.Text(dash, "val") switch
        {
            "sysDash" => 1, "sysDot" => 2, "sysDashDot" => 3, "sysDashDotDot" => 4, "dot" => 5, "dash" => 6, "lgDash" => 7, "dashDot" => 8, "lgDashDot" => 9, "lgDashDotDot" => 10, _ => 0,
        } is > 0 and var dashes)
            properties.Set(LineDash, dashes);
        var join = Told("round", "bevel", "miter");
        switch (join?.Name.LocalName)
        {
            case "round":
                properties.Set(LineJoin, 2);
                break;
            case "bevel":
                properties.Set(LineJoin, 0);
                break;
            case "miter" when Share(join, "lim", 8) is var limit && limit != 8:
                properties.Set(LineMiter, Part(limit));
                break;
        }
        End(Told("headEnd"), LineStart, LineStartWidth, LineStartLength);
        End(Told("tailEnd"), LineEnd, LineEndWidth, LineEndLength);
    }

    /// <summary>What a line ends with: its kind, how wide and how long.</summary>
    void End(XElement? end, int kindId, int widthId, int lengthId)
    {
        if (BookWriter.Text(end, "type") switch { "triangle" => 1, "stealth" => 2, "diamond" => 3, "oval" => 4, "arrow" => 5, _ => 0 } is > 0 and var kind)
            properties.Set(kindId, kind);
        void Size(string name, int id)
        {
            if (BookWriter.Text(end, name) switch { "sm" => 0, "lg" => 2, _ => 1 } is not 1 and var size)
                properties.Set(id, size);
        }
        Size("w", widthId);
        Size("len", lengthId);
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Shadows and 3-D

    /// <summary>The shape's shadow, its own or its style's; the other effects are lost.</summary>
    public void Effects(XElement? own, XElement? style)
    {
        var (effects, context) = (Child(own, "effectLst"), colors);
        if (Child(own, "effectDag") != null)
            Lost = true;
        if (effects == null && Child(style, "effectRef") is { } reference && BookWriter.Whole(reference, "idx", 0, 1000) is > 0 and var index && index <= colors.Theme.EffectStyles.Count)
        {
            effects = Child(colors.Theme.EffectStyles[index - 1], "effectLst");
            context = colors.WithPlaceholder(colors.ResolveChild(reference));
        }
        if (effects?.HasElements != true && Child(Hidden(own, "hiddenEffects"), "effectLst") is { } hidden && Child(hidden, "outerShdw") is { } unseen)
        {
            var lost = Lost;
            Shadow(unseen, colors);
            properties.Marks(ShadowMarks, 0x0003_0000);
            Lost = lost;
        }
        foreach (var effect in effects?.Elements() ?? [])
        {
            switch (effect.Name.LocalName)
            {
                case "outerShdw":
                    Shadow(effect, context);
                    break;
                case "prstShdw":
                    PresetShadow(effect, context);
                    break;
                default:
                    Lost = true;
                    break;
            }
        }
    }

    void Tone(XElement shadow, ColorContext context)
    {
        const int Usual = 0x808080;
        var color = Ink(shadow, context);
        if (Color(color) is not Usual and var ink)
            properties.Set(ShadowColor, ink);
        if (color.A < 1)
            properties.Set(ShadowOpacity, Part(color.A));
        var distance = BookWriter.Number(shadow, "dist") ?? 0;
        var (sine, cosine) = Math.SinCos((BookWriter.Number(shadow, "dir") ?? 0) / 60_000 * Math.PI / 180);
        properties.Set(ShadowX, (int)Math.Round(distance * cosine)).Set(ShadowY, (int)Math.Round(distance * sine)).Marks(ShadowMarks, 0x0003_0002);
    }

    void Shadow(XElement shadow, ColorContext context)
    {
        Tone(shadow, context);
        var align = BookWriter.Text(shadow, "algn") ?? "b";
        const int Half = One / 2;
        if (align is "tl" or "l" or "bl" or "tr" or "r" or "br")
            properties.Set(ShadowOriginX, align.EndsWith('l') ? -Half : Half);
        if (align is "tl" or "t" or "tr" or "bl" or "b" or "br")
            properties.Set(ShadowOriginY, align[0] == 't' ? -Half : Half);
        if (BookWriter.Whole(shadow, "blurRad", 0) is > 0 and var blur)
        {
            properties.Set(ShadowBlur, blur);
            Lost = true;
        }
        var (sx, sy) = (Share(shadow, "sx", 1), Share(shadow, "sy", 1));
        var (kx, ky) = (BookWriter.Number(shadow, "kx") ?? 0, BookWriter.Number(shadow, "ky") ?? 0);
        if (sx == 1 && sy == 1 && kx == 0 && ky == 0)
            return;
        properties.Set(ShadowType, 2);
        if (sx != 1)
            properties.Set(ShadowScaleX, Part(sx));
        if (sy != 1)
            properties.Set(ShadowScaleY, Part(sy));
        if (kx != 0)
            properties.Set(ShadowSkewX, Part(Math.Tan(Math.Clamp(kx / 60_000, -89, 89) * Math.PI / 180)));
        Lost |= ky != 0;
    }

    /// <summary>The twenty shadows of Office 97 to 2003, which DrawingML keeps by their numbers.</summary>
    void PresetShadow(XElement shadow, ColorContext context)
    {
        Tone(shadow, context);
        var name = BookWriter.Text(shadow, "prst") ?? "";
        _ = int.TryParse(name.AsSpan(Math.Min(4, name.Length)), out var number);
        const int Half = One / 2, Skew = 0xDDB4, Steep = 0x16A08, Lighter = 0x106603F3;
        void Leaning(int skew, int height, int? originX, int far = 0)
        {
            properties.Set(ShadowType, 2).Set(ShadowOriginY, Half);
            if (skew != 0)
                properties.Set(ShadowSkewX, skew);
            if (height != One)
                properties.Set(ShadowScaleY, height);
            if (originX is { } x)
                properties.Set(ShadowOriginX, x);
            if (far != 0)
                properties.Set(ShadowPerspective, far);
        }
        switch (number)
        {
            case 3 or 7:
                Leaning(Skew, number == 3 ? Half : -Half, null);
                break;
            case 4 or 8:
                Leaning(-Skew, number == 4 ? Half : -Half, null);
                break;
            case 9 or 10:
            {
                var (scale, origin) = number == 9 ? (0xC000, -Half) : (0x14000, Half);
                properties.Set(ShadowType, 2).Set(ShadowScaleX, scale).Set(ShadowScaleY, scale).Set(ShadowOriginX, origin).Set(ShadowOriginY, origin);
                break;
            }
            case 11 or 15:
                Leaning(Steep, number == 11 ? One : -One, -Half, -16);
                break;
            case 12 or 16:
                Leaning(-Steep, number == 12 ? One : -One, Half, -16);
                break;
            case 13:
                properties.Set(ShadowType, 1).Set(ShadowLight, Lighter).Set(SecondX, 0x25350).Set(SecondY, 0x25350);
                break;
            case 17 or 18:
                properties.Set(ShadowType, 5).Set(PictureDouble, 0x103303F3).Set(ShadowLight, Lighter).Set(SecondX, -76_200).Set(SecondY, -76_200);
                break;
            case 19:
                Leaning(0, Half, null, -8);
                break;
            case 20:
                Leaning(0, -One, null);
                break;
        }
        properties.Marks(SolidMarks, 0x0008_0000).Marks(ShadowMarks, 0x0004_0000, recent: true);
    }

    /// <summary>A solid shape: what Office 97 to 2003 could make has its settings (the cameras named "legacy"), the rest is lost.</summary>
    public void Solid(XElement? own)
    {
        var (scene, solid) = (Child(own, "scene3d"), Child(own, "sp3d"));
        if (scene == null && solid == null)
            return;
        var camera = BookWriter.Text(Child(scene, "camera"), "prst") ?? "";
        var place = camera.StartsWith("legacyOblique", StringComparison.Ordinal) ? camera["legacyOblique".Length..]
            : camera.StartsWith("legacyPerspective", StringComparison.Ordinal) ? camera["legacyPerspective".Length..] : null;
        if (place == null)
        {
            // A camera that looks straight at a flat shape changes nothing.
            Lost |= solid != null || camera != "orthographicFront";
            return;
        }
        const int Beside = 1_250_000, Half = One / 2, UsualDepth = 457_200;
        // Whether the solid runs to the left or up; to neither side for a view from the front.
        var across = place.EndsWith("Left", StringComparison.Ordinal) ? -1 : place.EndsWith("Right", StringComparison.Ordinal) ? 1 : 0;
        var down = place.StartsWith("Top", StringComparison.Ordinal) ? -1 : place.StartsWith("Bottom", StringComparison.Ordinal) ? 1 : 0;
        if (across < 1)
            properties.Set(ViewX, across * Beside).Set(OriginX, across * Half);
        if (down > -1)
            properties.Set(ViewY, down * Beside).Set(OriginY, down * Half);
        int[] angles = [-45, -90, -135, -360, 0, 180, 45, 90, 135];
        if ((across, down) != (1, -1))
            properties.Set(SkewAngle, angles[(down + 1) * 3 + across + 1] * One);
        if (across == 0 && down == 0)
            properties.Set(SkewAmount, 0);
        properties.Marks(ViewMarks, camera.StartsWith("legacyO", StringComparison.Ordinal) ? 0x0004_0004u : 0x0004_0000u);
        if (solid == null)
            return;
        // Measured: the solid itself is written only where its light and its material are ones of those versions too.
        var (light, material) = (Child(scene, "lightRig"), BookWriter.Text(solid, "prstMaterial") ?? "");
        if (!material.StartsWith("legacy", StringComparison.Ordinal) || BookWriter.Text(light, "rig")?.StartsWith("legacy", StringComparison.Ordinal) != true)
        {
            Lost = true;
            return;
        }
        // Office counts the depth with the bevels it gives such shapes.
        var depth = (BookWriter.Whole(solid, "extrusionH", 0) ?? 0) + 27_000;
        if (depth != UsualDepth)
            properties.Set(Depth, depth);
        if (Child(solid, "extrusionClr") is { } color)
            properties.Set(DepthColor, Color(Ink(color, colors)));
        properties.Marks(SolidMarks, 0x000E_000A);
        Lost |= material != "legacyMatte" || BookWriter.Text(light, "rig") != "legacyFlat3" || BookWriter.Text(light, "dir") != "b";
    }
}
