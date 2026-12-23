using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Styles;

/// <summary>
/// The formats of a workbook, read from its styles part: number formats, fonts, fills, borders, the cell formats that
/// combine them and that cells name by their place, named styles, the differential formats of conditional formatting
/// and tables, the palette of numbered colors and the colors of the theme.
/// </summary>
public sealed partial class Stylesheet
{
    readonly Dictionary<int, string> numberFormats = [];
    readonly List<string> numberFormatOrder = [];
    Dictionary<string, string>? replacedCodes;
    readonly List<CellFont> fonts = [];
    readonly List<CellFill> fills = [];
    readonly List<CellBorder> borders = [];
    readonly List<CellFormat> cellFormats = [];
    readonly List<CellFormat> namedFormats = [];
    readonly List<NamedStyle> namedStyles = [];
    readonly List<DifferentialFormat> differentialFormats = [];
    readonly List<XElement?> cellFormatMarkup = [];
    uint[] indexed = [.. Palette.Default];
    uint[] theme = [0xFFFFFF, 0x000000, 0xEEECE1, 0x1F497D, 0x4F81BD, 0xC0504D, 0x9BBB59, 0x8064A2, 0x4BACC6, 0xF79646, 0x0000FF, 0x800080];

    Stylesheet()
    {
    }

    /// <summary>The number formats the workbook defines, by their numbers; codes in the notation of files.</summary>
    public IReadOnlyDictionary<int, string> NumberFormats => numberFormats;

    public IReadOnlyList<CellFont> Fonts => fonts;
    public IReadOnlyList<CellFill> Fills => fills;
    public IReadOnlyList<CellBorder> Borders => borders;

    /// <summary>The cell formats; a cell names its format by the place here (see <see cref="Worksheet.StyleIndex"/>). The first is the format of cells that name none.</summary>
    public IReadOnlyList<CellFormat> CellFormats => cellFormats;

    /// <summary>The formats of the named styles.</summary>
    public IReadOnlyList<CellFormat> NamedFormats => namedFormats;

    public IReadOnlyList<NamedStyle> NamedStyles => namedStyles;

    /// <summary>The differential formats; conditional formats and table styles name them by their place here.</summary>
    public IReadOnlyList<DifferentialFormat> DifferentialFormats => differentialFormats;

    readonly List<TableStyle> tableStyles = [];

    /// <summary>The workbook's own styles for tables and pivot tables.</summary>
    public IReadOnlyList<TableStyle> TableStyles => tableStyles;

    /// <summary>The style new tables get, and new pivot tables; null where the workbook does not say.</summary>
    public string? DefaultTableStyle { get; private set; }
    public string? DefaultPivotStyle { get; private set; }

    /// <summary>A style for tables by its name, letters in either case: one of the workbook's own or of Excel's; null for a name of none.</summary>
    public TableStyle? TableStyle(string? name) => string.IsNullOrEmpty(name) ? null
        : tableStyles.Find(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) ?? BuiltinTableStyles.Find(name);

    /// <summary>The palette of numbered colors as red, green and blue (0xRRGGBB): Excel's own (<see cref="Palette.Default"/>) with the colors the workbook put in their place.</summary>
    public IReadOnlyList<uint> IndexedColors => indexed;

    /// <summary>
    /// The twelve colors of the theme as cell formats number them (0xRRGGBB): light 1, dark 1, light 2, dark 2, the six
    /// accents, hyperlink and followed hyperlink.
    /// </summary>
    public IReadOnlyList<uint> ThemeColors => theme;

    /// <summary>The theme's font for headings and its font for body text, as it names them for Latin text; null where the workbook has no theme.</summary>
    public string? MajorFont { get; private set; }

    /// <inheritdoc cref="MajorFont"/>
    public string? MinorFont { get; private set; }

    /// <summary>The font of the workbook's Normal style: columns are as wide as so many of its digits.</summary>
    public CellFont DefaultFont => namedFormats.Count > 0 ? namedFormats[0].Font : fonts.Count > 0 ? fonts[0] : Fallback.Font;

    /// <summary>The cell format of a place; the first one for a place the workbook does not have.</summary>
    public CellFormat CellFormat(int index) =>
        (uint)index < (uint)cellFormats.Count ? cellFormats[index] : cellFormats.Count > 0 ? cellFormats[0] : Fallback;

    CellFormat? fallback;

    /// <summary>The format of a workbook without cell formats.</summary>
    CellFormat Fallback => fallback ??= new CellFormat(this);

    /// <summary>
    /// The red, green and blue (0xRRGGBB) a color stands for in this workbook: a numbered color by the palette, a theme
    /// color lightened or darkened by its tint. Null for the automatic color.
    /// </summary>
    public uint? Resolve(StyleColor color)
    {
        switch (color.Kind)
        {
            case ColorKind.Rgb:
                return Tinted(color.Value & 0xFFFFFF, color.Tint);
            case ColorKind.Indexed:
                // 64 and 65 are the system's colors for text and background.
                return color.Value < (uint)indexed.Length ? Tinted(indexed[color.Value], color.Tint) : null;
            case ColorKind.Theme:
                return color.Value < (uint)theme.Length ? Tinted(theme[color.Value], color.Tint) : null;
            default:
                return null;
        }
    }

    /// <summary>
    /// A color made lighter (a tint above zero) or darker (below zero) the way Excel does it: by its lightness, hue and
    /// saturation kept. Excel counts all three in 240 whole steps and a tint in 32,767ths, so that 4472C4 with a tint of
    /// 0.8 is D9E1F2 where the exact arithmetic of the formulas would make it DAE3F3 (measured with 240 colors and tints:
    /// tests/corpus/xlsx/questions/make/p11, "colors with tints", "other colors with tints").
    /// </summary>
    static uint Tinted(uint rgb, double tint)
    {
        const int Steps = 240, Whole = 32767;
        if (tint == 0 || double.IsNaN(tint))
            return rgb;
        int r = (int)(rgb >> 16 & 0xFF), g = (int)(rgb >> 8 & 0xFF), b = (int)(rgb & 0xFF);
        int max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b)), sum = max + min, spread = max - min;
        var lightness = Nearest(sum * Steps, 510);
        // What the tint leaves of the lightness, and what it adds: parts of a step are dropped.
        var left = Whole - (int)(Math.Min(Math.Abs(tint), 1) * Whole + 1e-6);
        var lit = lightness * left / Whole + (tint > 0 ? Steps - Steps * left / Whole : 0);
        if (spread == 0)
        {
            var gray = (uint)Nearest(lit * 255, Steps);
            return gray << 16 | gray << 8 | gray;
        }
        var saturation = Nearest(spread * Steps, lightness <= Steps / 2 ? sum : 510 - sum);
        // The hue: a third of the steps for each of red, green and blue, and how far the others lie apart.
        const int Sixth = Steps / 6;
        int Below(int channel) => Nearest((max - channel) * Sixth, spread);
        var hue = r == max ? Below(b) - Below(g) : g == max ? 2 * Sixth + Below(r) - Below(b) : 4 * Sixth + Below(g) - Below(r);
        var high = lit <= Steps / 2 ? Nearest(lit * (Steps + saturation), Steps) : lit + saturation - Nearest(lit * saturation, Steps);
        var low = 2 * lit - high;
        return Channel(hue + 2 * Sixth) << 16 | Channel(hue) << 8 | Channel(hue - 2 * Sixth);

        uint Channel(int at)
        {
            at = (at + Steps) % Steps;
            var level = at < Sixth ? low + Nearest((high - low) * at, Sixth)
                : at < 3 * Sixth ? high
                : at < 4 * Sixth ? low + Nearest((high - low) * (4 * Sixth - at), Sixth)
                : low;
            return (uint)Math.Clamp(Nearest(level * 255, Steps), 0, 255);
        }

        static int Nearest(int number, int by) => (2 * number + by) / (2 * by);
    }

    /// <summary>The code of a number format in the notation of files: the workbook's own, or the one Excel reports for a built-in format.</summary>
    public string Code(int id) =>
        numberFormats.TryGetValue(id, out var code) ? code : Culture.EnUS.Words.BuiltIn.TryGetValue(id, out var builtIn) ? builtIn : "General";

    /// <summary>
    /// The number format of a number as a culture's Excel shows it: the code the workbook gives the number, else what
    /// stands behind the built-in format number in the culture. Where the workbook has two codes that are one format
    /// to Excel ("0;-0" and "0;-0;0": the second repeats its first section for zero), the format is the one of the
    /// code the file names first, as in Excel: with "0;-0" first, neither shows a zero in a sheet that hides its
    /// zeros, with "0;-0;0" first both do.
    /// </summary>
    public NumberFormat Format(int id, Culture culture)
    {
        if (!numberFormats.TryGetValue(id, out var code))
            return Formats.NumberFormat.BuiltIn(id, culture);
        var replaced = ReplacedCodes;
        if (replaced.Count > 0 && replaced.TryGetValue(code, out var first))
            code = first;
        return Formats.NumberFormat.Parse(code);
    }

    /// <summary>The codes that are one format with a code the file names before them, and that code.</summary>
    Dictionary<string, string> ReplacedCodes
    {
        get
        {
            if (replacedCodes is { } known)
                return known;
            var first = new Dictionary<string, string>(StringComparer.Ordinal);
            var replaced = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var code in numberFormatOrder)
            {
                var identity = Formats.NumberFormat.Parse(code).Identity;
                if (!first.TryAdd(identity, code) && first[identity] != code)
                    replaced[code] = first[identity];
            }
            return replacedCodes = replaced;
        }
    }

    /// <summary>Reads the styles part and the theme's colors; a workbook without styles has the formats Excel begins with.</summary>
    internal static Stylesheet Read(byte[]? styles, byte[]? themePart)
    {
        var sheet = new Stylesheet { hasPart = styles != null };
        if (themePart != null)
            sheet.ReadTheme(themePart);
        if (styles == null)
            return sheet;
        XElement root;
        try
        {
            using var stream = new MemoryStream(styles, false);
            root = XDocument.Load(stream).Root!;
        }
        catch (System.Xml.XmlException)
        {
            return sheet;
        }
        foreach (var format in Children(root, "numFmts", "numFmt"))
        {
            if (Int(format, "numFmtId") is { } id && (string?)format.Attribute("formatCode") is { } code)
            {
                sheet.numberFormats[id] = code;
                sheet.numberFormatOrder.Add(code);
            }
        }
        foreach (var font in Children(root, "fonts", "font"))
            sheet.fonts.Add(sheet.ReadFont(font));
        foreach (var fill in Children(root, "fills", "fill"))
            sheet.fills.Add(ReadFill(fill));
        foreach (var border in Children(root, "borders", "border"))
            sheet.borders.Add(ReadBorder(border));
        foreach (var format in Children(root, "cellStyleXfs", "xf"))
        {
            sheet.namedFormats.Add(sheet.ReadFormat(format, named: true));
            sheet.namedFormatMarkup.Add(format);
        }
        (sheet.readFonts, sheet.readFills, sheet.readBorders, sheet.readNamedFormats) = (sheet.fonts.Count, sheet.fills.Count, sheet.borders.Count, sheet.namedFormats.Count);
        foreach (var format in Children(root, "cellXfs", "xf"))
        {
            sheet.cellFormats.Add(sheet.ReadFormat(format, named: false));
            sheet.cellFormatMarkup.Add(format);
        }
        foreach (var style in Children(root, "cellStyles", "cellStyle"))
        {
            var index = Int(style, "xfId") ?? 0;
            sheet.namedStylePlaces.Add(sheet.namedStyles.Count);
            sheet.namedStyles.Add(new NamedStyle
            {
                Name = (string?)style.Attribute("name") ?? "",
                FormatIndex = index,
                Format = (uint)index < (uint)sheet.namedFormats.Count ? sheet.namedFormats[index] : null,
                BuiltinId = Int(style, "builtinId") ?? -1,
                OutlineLevel = Int(style, "iLevel") ?? 0,
                Hidden = Flag(style, "hidden"),
                CustomBuiltin = Flag(style, "customBuiltin"),
            });
        }
        foreach (var format in Children(root, "dxfs", "dxf"))
            sheet.differentialFormats.Add(sheet.ReadDifferential(format));
        foreach (var style in Children(root, "tableStyles", "tableStyle"))
            sheet.tableStyles.Add(Styles.TableStyle.Read(style, sheet.differentialFormats));
        if (Child(root, "tableStyles") is { } tableStyles)
            (sheet.DefaultTableStyle, sheet.DefaultPivotStyle) = ((string?)tableStyles.Attribute("defaultTableStyle"), (string?)tableStyles.Attribute("defaultPivotStyle"));
        // The workbook's own palette: its colors in the order of their numbers.
        if (Child(Child(root, "colors"), "indexedColors") is { } palette)
        {
            var colors = palette.Elements().Where(e => e.Name.LocalName == "rgbColor").Select(e => Hex((string?)e.Attribute("rgb")) & 0xFFFFFF).ToArray();
            if (colors.Length > sheet.indexed.Length)
                Array.Resize(ref sheet.indexed, colors.Length);
            colors.CopyTo(sheet.indexed, 0);
        }
        return sheet;
    }

    void ReadTheme(byte[] part)
    {
        try
        {
            using var stream = new MemoryStream(part, false);
            var root = XDocument.Load(stream).Root;
            if (root?.Descendants().FirstOrDefault(e => e.Name.LocalName == "fontScheme") is { } fontScheme)
            {
                MajorFont = (string?)Child(Child(fontScheme, "majorFont"), "latin")?.Attribute("typeface") is { Length: > 0 } major ? major : null;
                MinorFont = (string?)Child(Child(fontScheme, "minorFont"), "latin")?.Attribute("typeface") is { Length: > 0 } minor ? minor : null;
            }
            var scheme = root?.Descendants().FirstOrDefault(e => e.Name.LocalName == "clrScheme");
            if (scheme == null)
                return;
            // The scheme lists dark 1, light 1, dark 2, light 2; cell formats number light 1 first.
            int[] order = [1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11];
            var i = 0;
            foreach (var entry in scheme.Elements())
            {
                if (i >= order.Length)
                    break;
                var color = entry.Elements().FirstOrDefault();
                var value = color?.Name.LocalName == "sysClr" ? (string?)color.Attribute("lastClr") : (string?)color?.Attribute("val");
                if (value != null)
                    theme[order[i]] = Hex(value) & 0xFFFFFF;
                i++;
            }
        }
        catch (System.Xml.XmlException)
        {
        }
    }

    static XElement? Child(XElement? parent, string name) => parent?.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    static IEnumerable<XElement> Children(XElement root, string list, string item) =>
        Child(root, list)?.Elements().Where(e => e.Name.LocalName == item) ?? [];

    static int? Int(XElement? element, string attribute) =>
        int.TryParse((string?)element?.Attribute(attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;

    static double? Number(XElement? element, string attribute) =>
        double.TryParse((string?)element?.Attribute(attribute), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : null;

    static bool Flag(XElement? element, string attribute) => (string?)element?.Attribute(attribute) is "1" or "true" or "on";

    /// <summary>A property that is on by its presence alone (&lt;b/&gt;) and off with val="0".</summary>
    static bool On(XElement? element) => element != null && (string?)element.Attribute("val") is not ("0" or "false" or "off");

    static uint Hex(string? text) => uint.TryParse(text, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var value) ? value : 0;

    internal static StyleColor? ReadColor(XElement? color)
    {
        if (color == null)
            return null;
        var tint = Number(color, "tint") ?? 0;
        if ((string?)color.Attribute("rgb") is { } rgb)
            return new StyleColor(ColorKind.Rgb, Hex(rgb), tint);
        if (Int(color, "theme") is { } themed)
            return new StyleColor(ColorKind.Theme, (uint)Math.Max(0, themed), tint);
        if (Int(color, "indexed") is { } number)
            return new StyleColor(ColorKind.Indexed, (uint)Math.Max(0, number), tint);
        return new StyleColor(ColorKind.Automatic, 0, tint);
    }

    static UnderlineStyle Underline(XElement? element) => element == null ? UnderlineStyle.None : (string?)element.Attribute("val") switch
    {
        "none" => UnderlineStyle.None,
        "double" => UnderlineStyle.Double,
        "singleAccounting" => UnderlineStyle.SingleAccounting,
        "doubleAccounting" => UnderlineStyle.DoubleAccounting,
        _ => UnderlineStyle.Single,
    };

    /// <summary>
    /// A font. One of the theme (scheme) has the name the theme gives for Latin text, whatever name the file wrote
    /// beside it: that is the font Excel shows, and the name beside it is what the writer's language made of the theme.
    /// </summary>
    CellFont ReadFont(XElement font) => new()
    {
        Name = ((string?)Child(font, "scheme")?.Attribute("val") switch { "major" => MajorFont, "minor" => MinorFont, _ => null })
               ?? (string?)Child(font, "name")?.Attribute("val") ?? "Calibri",
        Size = Number(Child(font, "sz"), "val") ?? 11,
        Bold = On(Child(font, "b")),
        Italic = On(Child(font, "i")),
        Strike = On(Child(font, "strike")),
        Outline = On(Child(font, "outline")),
        Shadow = On(Child(font, "shadow")),
        Condense = On(Child(font, "condense")),
        Extend = On(Child(font, "extend")),
        Underline = Underline(Child(font, "u")),
        VerticalAlign = (string?)Child(font, "vertAlign")?.Attribute("val") switch
        {
            "superscript" => FontVerticalAlign.Superscript,
            "subscript" => FontVerticalAlign.Subscript,
            _ => FontVerticalAlign.Baseline,
        },
        Scheme = (string?)Child(font, "scheme")?.Attribute("val") switch
        {
            "major" => FontScheme.Major,
            "minor" => FontScheme.Minor,
            _ => FontScheme.None,
        },
        Color = ReadColor(Child(font, "color")),
        Family = Int(Child(font, "family"), "val") ?? 0,
        Charset = Int(Child(font, "charset"), "val") ?? -1,
    };

    static CellFill ReadFill(XElement fill)
    {
        if (Child(fill, "gradientFill") is { } gradient)
        {
            return new CellFill
            {
                Gradient = new GradientFill
                {
                    Path = (string?)gradient.Attribute("type") == "path",
                    Degree = Number(gradient, "degree") ?? 0,
                    Left = Number(gradient, "left") ?? 0,
                    Right = Number(gradient, "right") ?? 0,
                    Top = Number(gradient, "top") ?? 0,
                    Bottom = Number(gradient, "bottom") ?? 0,
                    Stops = gradient.Elements().Where(e => e.Name.LocalName == "stop")
                        .Select(s => new GradientStop(Number(s, "position") ?? 0, ReadColor(Child(s, "color")) ?? default)).ToList(),
                },
            };
        }
        var pattern = Child(fill, "patternFill");
        return new CellFill
        {
            Pattern = Enum.TryParse<FillPattern>((string?)pattern?.Attribute("patternType"), true, out var type) ? type : FillPattern.None,
            Foreground = ReadColor(Child(pattern, "fgColor")),
            Background = ReadColor(Child(pattern, "bgColor")),
        };
    }

    static BorderEdge ReadEdge(XElement? edge) => edge == null
        ? default
        : new BorderEdge(Enum.TryParse<BorderStyle>((string?)edge.Attribute("style"), true, out var style) ? style : BorderStyle.None, ReadColor(Child(edge, "color")));

    static CellBorder ReadBorder(XElement border) => new()
    {
        // Older files name the left and right edges start and end.
        Left = ReadEdge(Child(border, "left") ?? Child(border, "start")),
        Right = ReadEdge(Child(border, "right") ?? Child(border, "end")),
        Top = ReadEdge(Child(border, "top")),
        Bottom = ReadEdge(Child(border, "bottom")),
        Diagonal = ReadEdge(Child(border, "diagonal")),
        Vertical = ReadEdge(Child(border, "vertical")),
        Horizontal = ReadEdge(Child(border, "horizontal")),
        DiagonalUp = Flag(border, "diagonalUp"),
        DiagonalDown = Flag(border, "diagonalDown"),
    };

    static CellAlignment? ReadAlignment(XElement? alignment) => alignment == null
        ? null
        : new CellAlignment
        {
            Horizontal = Enum.TryParse<HorizontalAlignment>((string?)alignment.Attribute("horizontal"), true, out var horizontal) ? horizontal : HorizontalAlignment.General,
            Vertical = Enum.TryParse<VerticalAlignment>((string?)alignment.Attribute("vertical"), true, out var vertical) ? vertical : VerticalAlignment.Bottom,
            WrapText = Flag(alignment, "wrapText"),
            ShrinkToFit = Flag(alignment, "shrinkToFit"),
            Indent = Int(alignment, "indent") ?? 0,
            TextRotation = Int(alignment, "textRotation") ?? 0,
            ReadingOrder = Int(alignment, "readingOrder") ?? 0,
            JustifyLastLine = Flag(alignment, "justifyLastLine"),
        };

    static CellProtection? ReadProtection(XElement? protection) => protection == null
        ? null
        : new CellProtection
        {
            Locked = (string?)protection.Attribute("locked") is not ("0" or "false" or "off"),
            Hidden = Flag(protection, "hidden"),
        };

    CellFormat ReadFormat(XElement format, bool named)
    {
        var (font, fill, border) = (Int(format, "fontId") ?? 0, Int(format, "fillId") ?? 0, Int(format, "borderId") ?? 0);
        return new CellFormat(this)
        {
            NumberFormatId = Int(format, "numFmtId") ?? 0,
            FontId = font,
            FillId = fill,
            BorderId = border,
            Font = (uint)font < (uint)fonts.Count ? fonts[font] : fonts.Count > 0 ? fonts[0] : new CellFont(),
            Fill = (uint)fill < (uint)fills.Count ? fills[fill] : new CellFill(),
            Border = (uint)border < (uint)borders.Count ? borders[border] : new CellBorder(),
            Alignment = ReadAlignment(Child(format, "alignment")) ?? CellAlignment.Default,
            Protection = ReadProtection(Child(format, "protection")) ?? CellProtection.Default,
            NamedFormatIndex = named ? -1 : Int(format, "xfId") ?? 0,
            QuotePrefix = Flag(format, "quotePrefix"),
            PivotButton = Flag(format, "pivotButton"),
            ApplyNumberFormat = Applied("applyNumberFormat"),
            ApplyFont = Applied("applyFont"),
            ApplyFill = Applied("applyFill"),
            ApplyBorder = Applied("applyBorder"),
            ApplyAlignment = Applied("applyAlignment"),
            ApplyProtection = Applied("applyProtection"),
        };

        // A named style includes every part it does not exclude; a cell's format has no part of its own it does not name.
        bool Applied(string part) => named && format.Attribute(part) == null || Flag(format, part);
    }

    internal DifferentialFormat ReadDifferential(XElement format)
    {
        var font = Child(format, "font");
        var number = Child(format, "numFmt");
        return new DifferentialFormat
        {
            Font = font == null ? null : ReadFont(font),
            Bold = Child(font, "b") is { } bold ? On(bold) : null,
            Italic = Child(font, "i") is { } italic ? On(italic) : null,
            Strike = Child(font, "strike") is { } strike ? On(strike) : null,
            Underline = Child(font, "u") is { } underline ? Underline(underline) : null,
            FontColor = ReadColor(Child(font, "color")),
            FontName = (string?)Child(font, "name")?.Attribute("val"),
            FontSize = Number(Child(font, "sz"), "val"),
            NumberFormatId = Int(number, "numFmtId") ?? -1,
            NumberFormatCode = (string?)number?.Attribute("formatCode"),
            Fill = Child(format, "fill") is { } fill ? ReadFill(fill) : null,
            Border = Child(format, "border") is { } border ? ReadBorder(border) : null,
            Alignment = ReadAlignment(Child(format, "alignment")),
            Protection = ReadProtection(Child(format, "protection")),
            Scheme = Child(font, "scheme") == null ? null : ReadFont(font!).Scheme,
            VerticalAlign = Child(font, "vertAlign") == null ? null : ReadFont(font!).VerticalAlign,
            NamesPattern = Child(Child(format, "fill"), "patternFill")?.Attribute("patternType") != null,
            Lines = Lines(Child(format, "border")),
            EachCell = (string?)Child(format, "border")?.Attribute("outline") is "0" or "false",
            Rest = Named(Child(format, "alignment"), Child(format, "protection")),
        };
    }
}
