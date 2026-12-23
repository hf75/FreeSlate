using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The parts of a format one by one, as the records of Excel 2007 and later list them ([MS-XLS] 2.5.288 XFProps): what a
/// differential format sets, and what a named style's format has in colors.
/// </summary>
/// <param name="styles">The workbook's formats, for its colors.</param>
/// <param name="numbered">The number a differential format's number format has in the file, from the number and the code of the workbook.</param>
sealed class FormatProperties(Stylesheet styles, Func<int, string?, int>? numbered = null)
{
    readonly BiffWriter data = new();
    int count;

    /// <summary>How many parts there are.</summary>
    public int Count => count;

    static XElement? Child(XElement? parent, string name) => parent?.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    static string? Value(XElement? element) => (string?)element?.Attribute("val");

    static bool On(XElement element) => Value(element) is not ("0" or "false" or "off");

    static int Whole(string? text) => int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : 0;

    static double Number(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : 0;

    BiffWriter Property(int type, int size)
    {
        count++;
        return data.U16(type).U16(size + 4);
    }

    void Byte(int type, int value) => Property(type, 1).U8(value);

    void Pair(int type, int value) => Property(type, 2).U16(value);

    /// <summary>A color as the properties hold it ([MS-XLS] 2.5.285 XFPropColor): how it is given, and the red, green and blue it stands for.</summary>
    public static void Color(BiffWriter output, StyleColor color, Stylesheet styles)
    {
        var rgb = styles.Resolve(color) ?? (color.Kind == ColorKind.Indexed && color.Value == 65 ? 0xFFFFFFu : 0);
        var (kind, index) = color.Kind switch
        {
            ColorKind.Indexed => (1, (int)Math.Min(color.Value, 0xFF)),
            ColorKind.Rgb => (2, 0xFF),
            ColorKind.Theme => (3, (int)Math.Min(color.Value, 0xFF)),
            _ => (0, 64),
        };
        if (kind == 0)
        {
            output.U8(1).U8(index).Zeros(6);
            return;
        }
        output.U8(1 | kind << 1).U8(index).U16(StyleTable.Tint(color.Tint)).U8((int)(rgb >> 16 & 0xFF)).U8((int)(rgb >> 8 & 0xFF)).U8((int)(rgb & 0xFF)).U8(0xFF);
    }

    void Color(int type, StyleColor? color)
    {
        if (color is { } set)
            Color(Property(type, 8), set, styles);
    }

    void Edge(int type, XElement? edge)
    {
        if (edge == null)
            return;
        var style = Enum.TryParse<BorderStyle>((string?)edge.Attribute("style"), true, out var known) ? known : BorderStyle.None;
        Edge(type, new BorderEdge(style, Stylesheet.ReadColor(Child(edge, "color"))));
    }

    void Edge(int type, BorderEdge edge)
    {
        Color(Property(type, 10), edge.Color ?? StyleColor.Automatic, styles);
        data.U16((int)edge.Style);
    }

    void Gradient(XElement gradient)
    {
        double Of(string name) => Number((string?)gradient.Attribute(name));
        Property(3, 44).U32((string?)gradient.Attribute("type") == "path" ? 1u : 0).F64(Of("degree")).F64(Of("left")).F64(Of("right")).F64(Of("top")).F64(Of("bottom"));
        foreach (var stop in gradient.Elements().Where(e => e.Name.LocalName == "stop"))
        {
            Property(4, 18).U16(0).F64(Number((string?)stop.Attribute("position")));
            Color(data, Stylesheet.ReadColor(Child(stop, "color")) ?? StyleColor.Automatic, styles);
        }
    }

    /// <summary>What a differential format (dxf) sets, in the order Excel lists it: the fill, the font, the borders, the alignment, the number format, the protection.</summary>
    public FormatProperties Of(XElement format)
    {
        if (Child(format, "fill") is { } fill)
        {
            if (Child(fill, "gradientFill") is { } gradient)
                Gradient(gradient);
            else if (Child(fill, "patternFill") is { } pattern)
            {
                if ((string?)pattern.Attribute("patternType") is { } type)
                    Byte(0, Enum.TryParse<FillPattern>(type, true, out var known) ? (int)known : 0);
                Color(1, Stylesheet.ReadColor(Child(pattern, "fgColor")));
                Color(2, Stylesheet.ReadColor(Child(pattern, "bgColor")));
            }
        }
        if (Child(format, "font") is { } font)
        {
            Color(5, Stylesheet.ReadColor(Child(font, "color")));
            if (Value(Child(font, "name")) is { Length: > 0 } name)
                Wide(0x18, name);
            if (Child(font, "b") is { } bold)
                Pair(0x19, On(bold) ? 700 : 400);
            if (Child(font, "u") is { } underline)
                Pair(0x1A, Value(underline) switch { "none" => 0, "double" => 2, "singleAccounting" => 0x21, "doubleAccounting" => 0x22, _ => 1 });
            if (Child(font, "vertAlign") is { } script)
                Pair(0x1B, Value(script) switch { "superscript" => 1, "subscript" => 2, _ => 0 });
            foreach (var (type, flag) in (ReadOnlySpan<(int, string)>)[(0x1C, "i"), (0x1D, "strike"), (0x1E, "outline"), (0x1F, "shadow"), (0x20, "condense"), (0x21, "extend")])
            {
                if (Child(font, flag) is { } set)
                    Byte(type, On(set) ? 1 : 0);
            }
            if (Child(font, "charset") is { } charset)
                Byte(0x22, Whole(Value(charset)));
            if (Child(font, "family") is { } family)
                Byte(0x23, Whole(Value(family)));
            if (Child(font, "sz") is { } size)
                Property(0x24, 4).I32((int)Math.Round(Number(Value(size)) * 20));
            if (Child(font, "scheme") is { } scheme)
                Byte(0x25, Value(scheme) switch { "major" => 1, "minor" => 2, _ => 0 });
        }
        if (Child(format, "border") is { } border)
        {
            Edge(6, Child(border, "top"));
            Edge(7, Child(border, "bottom"));
            Edge(8, Child(border, "left") ?? Child(border, "start"));
            Edge(9, Child(border, "right") ?? Child(border, "end"));
            Edge(0xA, Child(border, "diagonal"));
            Edge(0xB, Child(border, "vertical"));
            Edge(0xC, Child(border, "horizontal"));
            if ((string?)border.Attribute("diagonalUp") is { } up)
                Byte(0xD, up is "1" or "true" ? 1 : 0);
            if ((string?)border.Attribute("diagonalDown") is { } down)
                Byte(0xE, down is "1" or "true" ? 1 : 0);
        }
        if (Child(format, "alignment") is { } alignment)
        {
            if ((string?)alignment.Attribute("horizontal") is { } horizontal && Enum.TryParse<HorizontalAlignment>(horizontal, true, out var across))
                Byte(0xF, (int)across);
            if ((string?)alignment.Attribute("vertical") is { } vertical && Enum.TryParse<VerticalAlignment>(vertical, true, out var down))
                Byte(0x10, (int)down);
            if ((string?)alignment.Attribute("textRotation") is { } rotation)
                Byte(0x11, Whole(rotation));
            if ((string?)alignment.Attribute("indent") is { } indent)
                Pair(0x12, Math.Clamp(Whole(indent), 0, 15));
            if ((string?)alignment.Attribute("readingOrder") is { } order)
                Byte(0x13, Whole(order));
            if ((string?)alignment.Attribute("wrapText") is { } wrap)
                Byte(0x14, wrap is "1" or "true" ? 1 : 0);
            if ((string?)alignment.Attribute("justifyLastLine") is { } last)
                Byte(0x15, last is "1" or "true" ? 1 : 0);
            if ((string?)alignment.Attribute("shrinkToFit") is { } shrink)
                Byte(0x16, shrink is "1" or "true" ? 1 : 0);
            if ((string?)alignment.Attribute("relativeIndent") is { } relative)
                Pair(0x2A, Whole(relative));
        }
        if (Child(format, "numFmt") is { } number)
        {
            var code = (string?)number.Attribute("formatCode");
            var id = Whole((string?)number.Attribute("numFmtId"));
            Pair(0x29, numbered?.Invoke(id, code) ?? id);
            if (code != null)
                Wide(0x26, code);
        }
        if (Child(format, "protection") is { } protection)
        {
            if ((string?)protection.Attribute("locked") is { } locked)
                Byte(0x2B, locked is "1" or "true" ? 1 : 0);
            if ((string?)protection.Attribute("hidden") is { } hidden)
                Byte(0x2C, hidden is "1" or "true" ? 1 : 0);
        }
        return this;
    }

    void Wide(int type, string text)
    {
        // A record's property holds what its size can say; no face or format is that long.
        text = text.Length > 8000 ? text[..8000] : text;
        Property(type, 2 + 2 * text.Length).WideText(text);
    }

    /// <summary>
    /// What the record of a named style tells again about its format, for the parts the style includes: the colors that are
    /// no index of the palette, and whether the font is one of the theme's.
    /// </summary>
    public FormatProperties Colors(CellFormat format)
    {
        static bool IsExact(StyleColor? color) => color is { Kind: ColorKind.Rgb or ColorKind.Theme };
        static bool Shown(BorderEdge edge) => edge.Style != BorderStyle.None && IsExact(edge.Color);
        void Exact(int type, StyleColor? color)
        {
            if (IsExact(color))
                Color(type, color);
        }
        void Line(int type, BorderEdge edge)
        {
            if (Shown(edge))
                Edge(type, edge);
        }
        // That the font is one of the theme's is told only beside colors (measured with styles that have none).
        var border = format.Border;
        var colored = format is { ApplyFill: true, Fill.Pattern: not FillPattern.None } && (IsExact(format.Fill.Foreground) || IsExact(format.Fill.Background))
            || format.ApplyFont && IsExact(format.Font.Color)
            || format.ApplyBorder && (Shown(border.Top) || Shown(border.Bottom) || Shown(border.Left) || Shown(border.Right) || (border.DiagonalUp || border.DiagonalDown) && Shown(border.Diagonal));
        if (format is { ApplyFill: true, Fill.Pattern: not FillPattern.None })
        {
            Exact(1, format.Fill.Foreground);
            Exact(2, format.Fill.Background);
        }
        if (format.ApplyFont)
        {
            Exact(5, format.Font.Color);
            if (colored && format.Font.Scheme != FontScheme.None)
                Byte(0x25, (int)format.Font.Scheme);
        }
        if (format.ApplyBorder)
        {
            Line(6, border.Top);
            Line(7, border.Bottom);
            Line(8, border.Left);
            Line(9, border.Right);
            if (border.DiagonalUp || border.DiagonalDown)
                Line(0xA, border.Diagonal);
        }
        return this;
    }

    /// <summary>The list: two bytes of nothing, how many there are, the properties.</summary>
    public void Write(BiffWriter output) => output.U16(0).U16(count).Bytes(data.Written);
}
