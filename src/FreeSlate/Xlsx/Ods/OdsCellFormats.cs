using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// The cell styles of an OpenDocument file as the cell formats of a workbook: the properties a cell style has and
/// takes from the styles it is built on (text properties: the font; table cell properties: the fill, the borders, the
/// vertical alignment, wrapping, rotation, protection; paragraph properties: the horizontal alignment and the indent)
/// and its data style as a number format.
/// </summary>
sealed class OdsCellFormats(OdsStyles styles, XlsxStyles xlsx)
{
    readonly Dictionary<string, int> byStyle = new(StringComparer.Ordinal);
    readonly Dictionary<string, int> emptyMerged = new(StringComparer.Ordinal);
    readonly Dictionary<string, string> codes = new(StringComparer.Ordinal);
    readonly Dictionary<string, int> languages = new(StringComparer.Ordinal);
    OdsStyle? defaultStyle;
    bool started;

    /// <summary>The style cells without a style of their own have: the named style "Default", else the family's default style.</summary>
    public OdsStyle? DefaultStyle => defaultStyle;

    /// <summary>Makes the default format (index 0) from the document's default cell style; to be called first.</summary>
    public void Start()
    {
        defaultStyle = styles.Named("Default", "table-cell") ?? styles.Default("table-cell");
        started = true;
        var index = Make(defaultStyle);
        if (index != 0)
            throw new InvalidOperationException("The default format is not the first.");
    }

    /// <summary>The cell formats by the styles of the file they were made of.</summary>
    public IReadOnlyDictionary<string, int> Known => byStyle;

    /// <summary>The index of the cell format of a cell style (the default format for none).</summary>
    public int Of(string? name)
    {
        if (!started)
            Start();
        if (name == null)
            return 0;
        if (byStyle.TryGetValue(name, out var index))
            return index;
        var style = styles.Find(name, "table-cell");
        index = style == null ? 0 : Make(style);
        byStyle[name] = index;
        return index;
    }

    /// <summary>
    /// The format Excel gives the cells of a merged range whose first cell is empty: the default format with the borders
    /// and the fill of the first cell's style.
    /// </summary>
    public int EmptyMerged(string? name)
    {
        if (!started)
            Start();
        if (emptyMerged.TryGetValue(name ?? "", out var index))
            return index;
        var style = name == null ? defaultStyle : styles.Find(name, "table-cell") ?? defaultStyle;
        var own = styles.Resolved(style, "cell");
        var normal = styles.Resolved(defaultStyle, "cell");
        var lines = Sizes == null ? default : Lines(own);
        for (var twin = 0; ; twin++)
        {
            index = xlsx.Format(NumberFormat(defaultStyle), Font(styles.Resolved(defaultStyle, "text")), Fill(own), Border(own, styles.ByOthers),
                Alignment(normal, styles.Resolved(defaultStyle, "paragraph")), Protection(normal), twin: twin);
            if (Sizes == null || Sizes.Keep(index, Printing.SaidRoom.Usual, lines))
                return emptyMerged[name ?? ""] = index;
        }
    }

    /// <summary>The number format code a cell style gives.</summary>
    public string NumberFormat(OdsStyle? style)
    {
        var name = styles.DataStyleOf(style) ?? styles.DataStyleOf(defaultStyle);
        if (name == null)
            return "General";
        if (codes.TryGetValue(name, out var code))
            return code;
        code = styles.DataStyle(name) is { } data ? OdsNumberFormats.Code(styles, data) : "General";
        return codes[name] = code;
    }

    /// <summary>The language of the separators in the numbers of a cell style where its format's code does not say it.</summary>
    int Separators(OdsStyle? style)
    {
        if (Sizes == null || (styles.DataStyleOf(style) ?? styles.DataStyleOf(defaultStyle)) is not { } name)
            return 0;
        if (!languages.TryGetValue(name, out var language))
            languages[name] = language = styles.DataStyle(name) is { } data ? OdsNumberFormats.Separators(styles, data) : 0;
        return language;
    }

    int Make(OdsStyle? style)
    {
        var text = styles.Resolved(style, "text");
        var cell = styles.Resolved(style, "cell");
        var paragraph = styles.Resolved(style, "paragraph");
        var (room, lines) = Sizes == null ? default : (Room(cell, paragraph) with { Language = Separators(style) }, Lines(cell));
        for (var twin = 0; ; twin++)
        {
            var index = xlsx.Format(NumberFormat(style), Font(text), Fill(cell), Border(cell, styles.ByOthers), Alignment(cell, paragraph, Sizes != null), Protection(cell), twin: twin);
            if (Sizes == null || Sizes.Keep(index, room, lines))
                return index;
        }
    }

    /// <summary>What the file says of sizes, where the workbook prints in those: formats that differ in the room around the text alone, or in how wide their lines are, are formats of their own.</summary>
    public Printing.SaidSizes? Sizes { get; init; }

    /// <summary>
    /// The room a style keeps around a cell's text (measured with LibreOffice 26.8): 0.35 millimeters at the sides it does not speak
    /// of, and the indent, which goes for cells aligned to the left or right and is a margin on the left for both.
    /// </summary>
    static Printing.SaidRoom Room(Dictionary<string, string> cell, Dictionary<string, string> paragraph)
    {
        double Side(string side) => Math.Max(0, OdsUnits.Points(cell.GetValueOrDefault("fo:padding-" + side)) ?? OdsUnits.Points(cell.GetValueOrDefault("fo:padding")) ?? Printing.SaidSizes.Margin);
        var side = cell.GetValueOrDefault("style:text-align-source") == "value-type" ? null : paragraph.GetValueOrDefault("fo:text-align");
        var indent = Math.Max(0, Indent(paragraph, side is "end" or "right", true) ?? 0);
        return new(Side("left") + (side is "start" or "left" ? indent : 0), Side("top"), Side("right") + (side is "end" or "right" ? indent : 0), Side("bottom"))
        {
            AtBottom = cell.GetValueOrDefault("style:vertical-align") == "bottom",
            Indent = side is "start" or "left" or "end" or "right" ? indent : 0,
            Edge = Angle(cell) is 0 or 90 or 270 ? Printing.SaidEdge.Inside : Goes(cell.GetValueOrDefault("style:rotation-align") ?? ""),
            Unprinted = cell.GetValueOrDefault("style:print-content") == "false",
        };
    }

    /// <summary>What a style says of that, of the lines and of whether its cells print, for where it is laid over the format of a cell.</summary>
    public static Printing.SaidLook Look(Dictionary<string, string> cell, Dictionary<string, string> paragraph)
    {
        double? Side(string side) => (OdsUnits.Points(cell.GetValueOrDefault("fo:padding-" + side)) ?? OdsUnits.Points(cell.GetValueOrDefault("fo:padding"))) is { } points ? Math.Max(0, points) : null;
        bool Names(string side) => cell.ContainsKey("fo:border-" + side) || cell.ContainsKey("fo:border");
        var horizontal = Aligned(cell, paragraph);
        var indent = Indent(paragraph, horizontal == HorizontalAlignment.Right, true);
        return new()
        {
            Left = Side("left"), Top = Side("top"), Right = Side("right"), Bottom = Side("bottom"), Indent = indent is { } margin ? Math.Max(0, margin) : null, Horizontal = horizontal,
            AtBottom = cell.GetValueOrDefault("style:vertical-align") is { } vertical ? vertical == "bottom" : null,
            Edge = cell.GetValueOrDefault("style:rotation-align") is { } edge ? Goes(edge) : Turned(cell) is null or 0 or 90 or -90 or 255 ? null : Goes(""),
            Printed = cell.GetValueOrDefault("style:print-content") is { } printed ? printed != "false" : null,
            Lines = (Names("left") ? BorderSides.Left : 0) | (Names("right") ? BorderSides.Right : 0) | (Names("top") ? BorderSides.Top : 0) | (Names("bottom") ? BorderSides.Bottom : 0)
                | (cell.ContainsKey("style:diagonal-bl-tr") || cell.ContainsKey("style:diagonal-tl-br") ? BorderSides.DiagonalUp | BorderSides.DiagonalDown : 0),
            Border = Lines(cell),
        };
    }

    /// <summary>How a style aligns the text across its cell; null where it says nothing of it.</summary>
    public static HorizontalAlignment? Aligned(Dictionary<string, string> cell, Dictionary<string, string> paragraph) =>
        cell.GetValueOrDefault("style:repeat-content") == "true" ? HorizontalAlignment.Fill
        : cell.GetValueOrDefault("style:text-align-source") == "value-type" ? HorizontalAlignment.General
        : paragraph.GetValueOrDefault("fo:text-align") switch
        {
            "start" or "left" => HorizontalAlignment.Left,
            "end" or "right" => HorizontalAlignment.Right,
            "center" => HorizontalAlignment.Center,
            "justify" => paragraph.GetValueOrDefault("css3t:text-justify") == "distribute" ? HorizontalAlignment.Distributed : HorizontalAlignment.Justify,
            _ => null,
        };

    /// <summary>How it aligns the text up and down; null where it says nothing of it.</summary>
    public static VerticalAlignment? Standing(Dictionary<string, string> cell) => cell.GetValueOrDefault("style:vertical-align") switch
    {
        "top" => VerticalAlignment.Top,
        "middle" => VerticalAlignment.Center,
        "justify" => cell.GetValueOrDefault("loext:vertical-justify") == "distribute" ? VerticalAlignment.Distributed : VerticalAlignment.Justify,
        null => null,
        _ => VerticalAlignment.Bottom,
    };

    /// <summary>How it turns the text, from 90 degrees up to 90 down, or 255 for letters one below the other; null where it says nothing of it.</summary>
    public static int? Turned(Dictionary<string, string> cell) =>
        cell.GetValueOrDefault("style:direction") == "ttb" ? 255 : !cell.ContainsKey("style:rotation-angle") ? null
        : Angle(cell) is var degrees && degrees <= 90 ? degrees : degrees >= 270 ? degrees - 360 : 0;

    static Printing.SaidEdge Goes(string align) => align switch
    {
        "none" => Printing.SaidEdge.Inside,
        "top" => Printing.SaidEdge.Top,
        "center" => Printing.SaidEdge.Center,
        _ => Printing.SaidEdge.Bottom,
    };

    /// <summary>The lines around a cell as wide as its style says.</summary>
    static Printing.SaidBorder Lines(Dictionary<string, string> cell)
    {
        Printing.SaidLine Side(string side) => Said(cell.GetValueOrDefault("fo:border-" + side) ?? cell.GetValueOrDefault("fo:border"),
            cell.GetValueOrDefault("style:border-line-width-" + side) ?? cell.GetValueOrDefault("style:border-line-width"));
        var across = cell.GetValueOrDefault("style:diagonal-bl-tr") is { } up && Line(up) != null ? "bl-tr" : "tl-br";
        return new(Side("left"), Side("right"), Side("top"), Side("bottom"), Said(cell.GetValueOrDefault("style:diagonal-" + across), cell.GetValueOrDefault("style:diagonal-" + across + "-widths")));
    }

    /// <summary>
    /// A line as LibreOffice 26.8 draws it (measured): in whole twentieths of a point; the lines of a double one and the room
    /// between them are alike, those of a thin double one half a point wide, unless the file says of each how wide it is.
    /// </summary>
    static Printing.SaidLine Said(string? value, string? widths)
    {
        if (value == null || Line(value) == null)
            return default;
        static double Whole(double points) => Math.Max(1, Math.Round(points * 20)) / 20;
        var parts = value.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var width = parts.Select(p => OdsUnits.Points(p) ?? p switch { "thin" => 0.75, "medium" => 1.75, "thick" => 2.5, _ => null }).FirstOrDefault(p => p != null) ?? 0.75;
        var pen = parts.Select(p => p switch
        {
            "double" or "double-thin" => Printing.SaidPen.Double,
            "dotted" => Printing.SaidPen.Dotted,
            "dashed" => Printing.SaidPen.Dashed,
            "fine-dashed" => Printing.SaidPen.FineDashed,
            "dash-dot" => Printing.SaidPen.DashDot,
            "dash-dot-dot" => Printing.SaidPen.DashDotDot,
            _ => Printing.SaidPen.None,
        }).FirstOrDefault(p => p != Printing.SaidPen.None);
        if (pen != Printing.SaidPen.Double)
            return new(pen == Printing.SaidPen.None ? Printing.SaidPen.Solid : pen, Whole(width));
        if (widths?.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(OdsUnits.Points).ToList() is [> 0 and var inner, > 0 and var gap, > 0 and var outer])
            return new(pen, Whole(outer), Whole(gap), Whole(inner));
        return parts.Contains("double-thin") ? new(pen, 0.5, Whole(width - 1), 0.5) : new(pen, width / 3, width / 3, width / 3);
    }

    /// <summary>The whole degrees the text of a cell is turned by, against the clock.</summary>
    static int Angle(Dictionary<string, string> cell) =>
        Odf.OdfUnits.Degrees(cell.GetValueOrDefault("style:rotation-angle"), 1) is { } angle ? ((int)Math.Round(angle) % 360 + 360) % 360 : 0;

    static double? Indent(Dictionary<string, string> paragraph, bool right, bool either) =>
        OdsUnits.Points(paragraph.GetValueOrDefault(right ? "fo:margin-right" : "fo:margin-left")) is var own && (own > 0 || !either || !right) ? own : OdsUnits.Points(paragraph.GetValueOrDefault("fo:margin-left"));

    /// <summary>A font's markup from text properties.</summary>
    public string Font(Dictionary<string, string> text)
    {
        var font = new StringBuilder("<font>");
        if (text.GetValueOrDefault("fo:font-weight") is { } weight && Bold(weight))
            font.Append("<b/>");
        if (text.GetValueOrDefault("fo:font-style") is "italic" or "oblique")
            font.Append("<i/>");
        if (text.GetValueOrDefault("style:text-line-through-style") is { } strike && strike != "none"
            || text.GetValueOrDefault("style:text-line-through-type") is { } through && through != "none")
            font.Append("<strike/>");
        if (text.GetValueOrDefault("style:text-outline") == "true")
            font.Append("<outline/>");
        if (text.GetValueOrDefault("fo:text-shadow") is { } shadow && shadow != "none")
            font.Append("<shadow/>");
        if (text.GetValueOrDefault("style:text-underline-style") is { } underline && underline != "none")
            font.Append(text.GetValueOrDefault("style:text-underline-type") == "double" ? "<u val=\"double\"/>" : "<u/>");
        if (text.GetValueOrDefault("style:text-position") is { } position)
        {
            var first = position.Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "";
            if (first == "super" || first.EndsWith('%') && double.TryParse(first[..^1], NumberStyles.Float, CultureInfo.InvariantCulture, out var up) && up > 0)
                font.Append("<vertAlign val=\"superscript\"/>");
            else if (first == "sub" || first.EndsWith('%') && double.TryParse(first[..^1], NumberStyles.Float, CultureInfo.InvariantCulture, out var down) && down < 0)
                font.Append("<vertAlign val=\"subscript\"/>");
        }
        // What no style says is what Excel begins a workbook with: 11 points, the theme's text color, its body font. In a file
        // of another program it is what LibreOffice takes: Liberation Sans of 10 points (measured).
        var size = OdsUnits.Points(text.GetValueOrDefault("fo:font-size")) ?? UsualSize;
        font.Append("<sz val=\"").Append(Number(Math.Round(size * 20, MidpointRounding.AwayFromZero) / 20)).Append("\"/>");
        // Letters that are left to the program have no color of their own; those of which nothing is said are of the theme's in a file of Excel's.
        if (Color(OdsStyles.Letters(text)) is { } color)
            font.Append("<color rgb=\"").Append(color).Append("\"/>");
        else if (Sizes == null && text.GetValueOrDefault("style:use-window-font-color") != "true")
            font.Append("<color theme=\"1\"/>");
        var family = FontName(text);
        font.Append("<name val=\"").Append(XmlOut.Escape(family ?? UsualFont, attribute: true)).Append("\"/>");
        if (family == null && Sizes != null)
            font.Append("<family val=\"2\"/>");
        else if (family == null)
            font.Append("<family val=\"2\"/><scheme val=\"minor\"/>");
        else if (text.GetValueOrDefault("style:font-family-generic") is { } generic && Generic(generic) is { } kind)
            font.Append("<family val=\"").Append(kind).Append("\"/>");
        return font.Append("</font>").ToString();
    }

    /// <summary>The font of what no style says: that Excel begins a workbook with, the body font of its theme, or that of LibreOffice.</summary>
    public string UsualFont => Sizes == null ? "Aptos Narrow" : "Liberation Sans";

    /// <summary>Its size.</summary>
    public double UsualSize => Sizes == null ? 11 : 10;

    /// <summary>
    /// The name of the font text properties give: the declared font's name as it stands (measured: a font declared as
    /// "Calibri1" for the family Calibri is Calibri1 to Excel), else the family; null where they name none.
    /// </summary>
    public static string? FontName(Dictionary<string, string> text)
    {
        // Excel takes the font a style names (style:font-name), not the family it describes (measured: fo:font-family
        // alone is the default font), and writes an installed font as the font calls itself (arial is Arial).
        if (text.GetValueOrDefault("style:font-name") is not { Length: > 0 } name)
            return null;
        if (OfficeFonts.Value.TryGetValue(name, out var known))
            name = known;
        return name.Length > 31 ? name[..31] : name;
    }

    /// <summary>The families Office installs, by their names in any case.</summary>
    static readonly Lazy<Dictionary<string, string>> OfficeFonts = new(() =>
    {
        var fonts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var family in FreeSlate.Fonts.MetricTwins.Families)
            fonts.TryAdd(family, family);
        return fonts;
    });

    static string? Generic(string generic) => generic switch
    {
        "roman" => "1",
        "swiss" => "2",
        "modern" => "3",
        "script" => "4",
        "decorative" => "5",
        _ => null,
    };

    public static bool Bold(string weight) =>
        weight == "bold" || int.TryParse(weight, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) && value >= 600;

    /// <summary>A fill's markup from table cell properties; empty for no fill.</summary>
    public static string Fill(Dictionary<string, string> cell)
    {
        if (Color(cell.GetValueOrDefault("fo:background-color")) is not { } color)
            return "";
        // Excel gives the pattern's background the same color (measured).
        return "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"" + color + "\"/><bgColor rgb=\"" + color + "\"/></patternFill></fill>";
    }

    /// <summary>The borders' markup from table cell properties; every line of a file of another program has the color it says.</summary>
    public static string Border(Dictionary<string, string> cell, bool byOthers)
    {
        var all = cell.GetValueOrDefault("fo:border");
        string? Side(string name) => cell.GetValueOrDefault("fo:border-" + name) ?? all;
        var up = Line(cell.GetValueOrDefault("style:diagonal-bl-tr"), byOthers);
        var down = Line(cell.GetValueOrDefault("style:diagonal-tl-br"), byOthers);
        var border = new StringBuilder("<border");
        if (up != null)
            border.Append(" diagonalUp=\"1\"");
        if (down != null)
            border.Append(" diagonalDown=\"1\"");
        border.Append('>');
        Edge(border, "left", Line(Side("left"), byOthers));
        Edge(border, "right", Line(Side("right"), byOthers));
        Edge(border, "top", Line(Side("top"), byOthers));
        Edge(border, "bottom", Line(Side("bottom"), byOthers));
        Edge(border, "diagonal", up ?? down);
        return border.Append("</border>").ToString();
    }

    static void Edge(StringBuilder border, string name, (string Style, string? Color)? line)
    {
        if (line is not var (style, color))
        {
            border.Append('<').Append(name).Append("/>");
            return;
        }
        border.Append('<').Append(name).Append(" style=\"").Append(style).Append('"');
        if (color == null)
            border.Append("/>");
        else if (color == AutomaticColor)
            border.Append("><color auto=\"1\"/></").Append(name).Append('>');
        else
            border.Append("><color rgb=\"").Append(color).Append("\"/></").Append(name).Append('>');
    }

    /// <summary>The color of a border line Excel gives none: automatic.</summary>
    const string AutomaticColor = "auto";

    /// <summary>A border line ("0.74pt solid #000000") as Excel's line style and color; null for none. Excel takes no color of a double-thin one.</summary>
    public static (string Style, string? Color)? Line(string? value, bool byOthers = false)
    {
        if (value == null)
            return null;
        var parts = value.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        double? width = null;
        string? style = null, color = null;
        var thick = false;
        foreach (var part in parts)
        {
            if (part.StartsWith('#'))
                color = Color(part);
            else if (OdsUnits.Points(part) is { } points)
                width = points;
            else if (part is "thin")
                width = 0.75;
            else if (part is "medium")
                width = 1.75;
            else if (part is "thick")
            {
                width = 2.5;
                thick = true;
            }
            else
                style = part;
        }
        if (style is null or "none" or "hidden" || width is <= 0)
            return null;
        // Measured: lines up to 1.76 points are thin, from 2 points medium, "thick" thick; a double-thin line is double of no color.
        var w = width ?? 0.75;
        var medium = w >= 1.9;
        var excel = style switch
        {
            "double" or "double-thin" => "double",
            "dotted" => medium ? "mediumDashDotDot" : "dotted",
            "dashed" => medium ? "mediumDashed" : "dashed",
            "fine-dashed" => "hair",
            "dash-dot" => medium ? "mediumDashDot" : "dashDot",
            "dash-dot-dot" => medium ? "mediumDashDotDot" : "dashDotDot",
            _ => thick ? "thick" : medium ? "medium" : "thin",
        };
        return (excel, style == "double-thin" && !byOthers ? AutomaticColor : color);
    }

    /// <summary>The alignment's markup from table cell and paragraph properties; null where it is the default.</summary>
    /// <param name="either">Whether a margin on the left is the indent of a cell aligned to the right, too: Excel takes only one on the right for it (measured).</param>
    public static string? Alignment(Dictionary<string, string> cell, Dictionary<string, string> paragraph, bool either = false)
    {
        var alignment = new StringBuilder("<alignment");
        var horizontal = cell.GetValueOrDefault("style:repeat-content") == "true" ? "fill"
            : cell.GetValueOrDefault("style:text-align-source") == "value-type" ? null
            : paragraph.GetValueOrDefault("fo:text-align") switch
            {
                "start" or "left" => "left",
                "end" or "right" => "right",
                "center" => "center",
                // LibreOffice's word for the last line spread as well.
                "justify" => paragraph.GetValueOrDefault("css3t:text-justify") == "distribute" ? "distributed" : "justify",
                _ => null,
            };
        if (horizontal != null)
            alignment.Append(" horizontal=\"").Append(horizontal).Append('"');
        var vertical = cell.GetValueOrDefault("style:vertical-align") switch
        {
            "top" => "top",
            "middle" => "center",
            // Lines spread from top to bottom LibreOffice alone has a word for.
            "justify" => cell.GetValueOrDefault("loext:vertical-justify") == "distribute" ? "distributed" : "justify",
            _ => null,
        };
        if (vertical != null)
            alignment.Append(" vertical=\"").Append(vertical).Append('"');
        if (cell.GetValueOrDefault("style:direction") == "ttb")
            alignment.Append(" textRotation=\"255\"");
        else if (Angle(cell) is var degrees && (degrees <= 90 ? degrees : degrees >= 270 ? 90 + 360 - degrees : 0) is > 0 and var rotation)
            alignment.Append(" textRotation=\"").Append(rotation.ToString(CultureInfo.InvariantCulture)).Append('"');
        if (cell.GetValueOrDefault("fo:wrap-option") == "wrap")
            alignment.Append(" wrapText=\"1\"");
        if (Indent(paragraph, horizontal == "right", either) is > 0 and var margin && horizontal is "left" or "right" or null)
        {
            var indent = (int)Math.Round(margin / 10, MidpointRounding.AwayFromZero);
            if (indent > 0)
                alignment.Append(" indent=\"").Append(Math.Min(indent, 250).ToString(CultureInfo.InvariantCulture)).Append('"');
        }
        if (cell.GetValueOrDefault("style:shrink-to-fit") == "true")
            alignment.Append(" shrinkToFit=\"1\"");
        // The direction of the text: left to right as 1, right to left as 2; that of the page as none.
        if (paragraph.GetValueOrDefault("style:writing-mode") is "rl-tb" or "rl")
            alignment.Append(" readingOrder=\"2\"");
        else if (paragraph.GetValueOrDefault("style:writing-mode") is "lr-tb" or "lr")
            alignment.Append(" readingOrder=\"1\"");
        return alignment.Length == "<alignment".Length ? null : alignment.Append("/>").ToString();
    }

    /// <summary>The protection's markup from table cell properties; null for a locked cell that shows its formula.</summary>
    public static string? Protection(Dictionary<string, string> cell)
    {
        var protect = cell.GetValueOrDefault("style:cell-protect");
        if (protect == null)
            return null;
        var words = protect.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var locked = words.Contains("protected") || words.Contains("hidden-and-protected");
        var hidden = words.Contains("formula-hidden") || words.Contains("hidden-and-protected");
        if (locked && !hidden)
            return null;
        return "<protection" + (locked ? "" : " locked=\"0\"") + (hidden ? " hidden=\"1\"" : "") + "/>";
    }

    /// <summary>A color as #rrggbb as Excel's ARGB; null for none, transparent and what is no color.</summary>
    public static string? Color(string? value)
    {
        if (value is not { Length: 7 } || value[0] != '#')
            return null;
        for (var i = 1; i < 7; i++)
        {
            if (!char.IsAsciiHexDigit(value[i]))
                return null;
        }
        return "FF" + value[1..].ToUpperInvariant();
    }

    static string Number(double value) => value.ToString("0.##", CultureInfo.InvariantCulture);
}

/// <summary>Lengths as OpenDocument writes them: a number and its unit (cm, mm, in, pt, pc, px).</summary>
static class OdsUnits
{
    /// <summary>A length in points; null where it is none.</summary>
    public static double? Points(string? length)
    {
        if (string.IsNullOrWhiteSpace(length))
            return null;
        var text = length.Trim();
        var end = text.Length;
        while (end > 0 && char.IsAsciiLetter(text[end - 1]))
            end--;
        if (!double.TryParse(text.AsSpan(0, end), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) || !double.IsFinite(value))
            return null;
        return text[end..].ToLowerInvariant() switch
        {
            "pt" => value,
            "in" or "inch" => value * 72,
            "cm" => value * 72 / 2.54,
            "mm" => value * 72 / 25.4,
            "pc" => value * 12,
            "px" => value * 0.75,
            "" => value,
            _ => null,
        };
    }

    /// <summary>
    /// How wide a column or how high a row is that is said to be so many points: LibreOffice takes them in whole hundredths of a millimeter and makes
    /// whole twentieths of a point of these (measured with 24 sizes in four units).
    /// </summary>
    public static double Whole(double points) => Math.Round(Math.Floor(points * 2540 / 72 + 0.5 + 1e-7) * 1440 / 2540) / 20;
}
