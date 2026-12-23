using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The formats a conditional format applies ([MS-XLS] 2.5.95 DXFN): what of a number format, a font, an alignment,
/// borders, a fill and a protection it sets, each with bits that say what of it is left as it is. Written as the
/// differential format (dxf) of a styles part.
/// </summary>
static class Dxfn
{
    /// <summary>The length of a DXFN structure at the start of the bytes: its header and the blocks its bits say it has.</summary>
    public static int Length(ReadOnlySpan<byte> data)
    {
        if (data.Length < 6)
            return data.Length;
        var flags = BinaryPrimitives.ReadUInt32LittleEndian(data);
        var more = BinaryPrimitives.ReadUInt16LittleEndian(data[4..]);
        var length = 6;
        if ((flags & 1u << 25) != 0)
        {
            if ((more & 1) != 0)
                length += length + 2 <= data.Length ? BinaryPrimitives.ReadUInt16LittleEndian(data[length..]) : 2;
            else
                length += 2;
        }
        if ((flags & 1u << 26) != 0)
            length += 118;
        if ((flags & 1u << 27) != 0)
            length += 8;
        if ((flags & 1u << 28) != 0)
            length += 8;
        if ((flags & 1u << 29) != 0)
            length += 4;
        if ((flags & 1u << 30) != 0)
            length += 2;
        return Math.Min(length, data.Length);
    }

    static readonly string[] BorderStyles =
    [
        "", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot",
        "dashDotDot", "mediumDashDotDot", "slantDashDot",
    ];

    static readonly string[] Patterns =
    [
        "none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp",
        "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis",
        "gray125", "gray0625",
    ];

    static readonly string[] Horizontals = ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
    static readonly string[] Verticals = ["top", "center", "bottom", "justify", "distributed"];

    /// <summary>
    /// The dxf element of a DXFN structure; number formats given by their code take numbers from
    /// <paramref name="formatIds"/>. The colors in full an extension gives (by extType: 4 and 5 the fill's, 7 to 10 the
    /// borders', 13 the font's) and its gradient take the place of the indexed ones.
    /// </summary>
    public static string Markup(byte[] data, XlsxStyles styles, Func<string, int>? formatIds = null,
        IReadOnlyDictionary<int, XlsColor>? colors = null, XlsGradient? gradient = null, int scheme = 0)
    {
        var markup = new StringBuilder("<dxf>");
        if (data.Length < 6)
            return markup.Append("</dxf>").ToString();
        var span = data.AsSpan();
        var flags = BinaryPrimitives.ReadUInt32LittleEndian(span);
        var more = BinaryPrimitives.ReadUInt16LittleEndian(span[4..]);
        var at = 6;
        bool Has(int bit) => (flags & 1u << bit) != 0;
        string? number = null;
        if (Has(25))
        {
            if ((more & 1) != 0)
            {
                if (at + 2 <= data.Length)
                {
                    var size = BinaryPrimitives.ReadUInt16LittleEndian(span[at..]);
                    var record = BiffRecord.Over(data, at + 2, Math.Max(0, Math.Min(size - 2, data.Length - at - 2)));
                    try
                    {
                        var code = record.XLUnicodeString();
                        var id = formatIds?.Invoke(code) ?? 164;
                        number = $"<numFmt numFmtId=\"{id}\" formatCode=\"{XmlOut.Escape(code, attribute: true)}\"/>";
                    }
                    catch (InvalidDataException)
                    {
                    }
                    at += size;
                }
            }
            else
            {
                if (!Has(19) && at + 2 <= data.Length)
                {
                    var id = data[at + 1];
                    var code = Culture.EnUS.Words.BuiltIn.TryGetValue(FormatPlaces.Number(id), out var builtIn) ? builtIn : "General";
                    number = $"<numFmt numFmtId=\"{id}\" formatCode=\"{XmlOut.Escape(code, attribute: true)}\"/>";
                }
                at += 2;
            }
        }
        if (Has(26) && at + 118 <= data.Length)
            Font(markup, span.Slice(at, 118), Full(colors, 13), scheme);
        if (Has(26))
            at += 118;
        if (number != null)
            markup.Append(number);
        string? alignment = null, border = null, fill = null, protection = null;
        if (Has(27) && at + 8 <= data.Length)
        {
            var bytes = span.Slice(at, 8);
            var alignmentMarkup = new StringBuilder();
            // DXFALC: each property the formatting sets is written, its default value too (measured).
            var alc = bytes[0] & 7;
            var vertical = (bytes[0] >> 4) & 7;
            if (!Has(0))
                alignmentMarkup.Append(" horizontal=\"").Append(Horizontals[alc]).Append('"');
            if (!Has(1) && vertical < 5)
                alignmentMarkup.Append(" vertical=\"").Append(Verticals[vertical]).Append('"');
            if (!Has(3))
                alignmentMarkup.Append(" textRotation=\"").Append(bytes[1]).Append('"');
            if (!Has(2))
                alignmentMarkup.Append(" wrapText=\"").Append((bytes[0] & 8) != 0 ? '1' : '0').Append('"');
            if (!Has(5))
            {
                // A relative indent stands in place of the absolute one unless it is 255, "none".
                var relative = BinaryPrimitives.ReadInt32LittleEndian(bytes[4..]);
                if (relative == 255)
                    alignmentMarkup.Append(" indent=\"").Append(bytes[2] & 0x0F).Append('"');
                else
                    alignmentMarkup.Append(" relativeIndent=\"").Append(relative).Append('"');
            }
            if (!Has(4))
                alignmentMarkup.Append(" justifyLastLine=\"").Append((bytes[0] & 0x80) != 0 ? '1' : '0').Append('"');
            if (!Has(6))
                alignmentMarkup.Append(" shrinkToFit=\"").Append((bytes[2] & 0x10) != 0 ? '1' : '0').Append('"');
            if (!Has(31))
                alignmentMarkup.Append(" readingOrder=\"").Append((bytes[2] >> 6) & 3).Append('"');
            if (alignmentMarkup.Length > 0)
                alignment = "<alignment" + alignmentMarkup + "/>";
            at += 8;
        }
        if (Has(28) && at + 8 <= data.Length)
        {
            var first = BinaryPrimitives.ReadUInt32LittleEndian(span[at..]);
            var second = BinaryPrimitives.ReadUInt32LittleEndian(span[(at + 4)..]);
            var sides = new StringBuilder("<border>");
            Side(sides, "left", !Has(10), (int)(first & 0x0F), (int)((first >> 16) & 0x7F), Full(colors, 9));
            Side(sides, "right", !Has(11), (int)((first >> 4) & 0x0F), (int)((first >> 23) & 0x7F), Full(colors, 10));
            Side(sides, "top", !Has(12), (int)((first >> 8) & 0x0F), (int)(second & 0x7F), Full(colors, 7));
            Side(sides, "bottom", !Has(13), (int)((first >> 12) & 0x0F), (int)((second >> 7) & 0x7F), Full(colors, 8));
            // The lines across the cell, which formats of tables can have.
            if (!Has(14) || !Has(15))
            {
                if (!Has(15))
                    sides.Insert("<border".Length, (first & 1u << 31) != 0 ? " diagonalUp=\"1\"" : " diagonalUp=\"0\"");
                if (!Has(14))
                    sides.Insert("<border".Length, (first & 1u << 30) != 0 ? " diagonalDown=\"1\"" : " diagonalDown=\"0\"");
                if ((second >> 21 & 0x0F) != 0)
                    Side(sides, "diagonal", true, (int)(second >> 21 & 0x0F), (int)(second >> 14 & 0x7F), Full(colors, 11));
            }
            border = sides.Append("</border>").ToString();
            at += 8;
        }
        if (Has(29) && at + 4 <= data.Length)
        {
            var first = BinaryPrimitives.ReadUInt16LittleEndian(span[at..]);
            var second = BinaryPrimitives.ReadUInt16LittleEndian(span[(at + 2)..]);
            var pattern = (first >> 10) & 0x3F;
            var fore = second & 0x7F;
            var back = (second >> 7) & 0x7F;
            var fillMarkup = new StringBuilder("<fill>");
            if (gradient != null)
                XlsxStyles.Gradient(fillMarkup, gradient);
            else
            {
                fillMarkup.Append("<patternFill");
                if (!Has(16) && pattern < Patterns.Length)
                    fillMarkup.Append(" patternType=\"").Append(Patterns[pattern]).Append('"');
                fillMarkup.Append('>');
                if (!Has(17))
                    Color(fillMarkup, "fgColor", fore, Full(colors, 4));
                if (!Has(18))
                    Color(fillMarkup, "bgColor", back, Full(colors, 5));
                fillMarkup.Append("</patternFill>");
            }
            fill = fillMarkup.Append("</fill>").ToString();
            at += 4;
        }
        if (Has(30) && at + 2 <= data.Length)
        {
            var bits = data[at];
            var protectionMarkup = new StringBuilder();
            if (!Has(8))
                protectionMarkup.Append(" locked=\"").Append((bits & 1) != 0 ? '1' : '0').Append('"');
            if (!Has(9))
                protectionMarkup.Append(" hidden=\"").Append((bits & 2) != 0 ? '1' : '0').Append('"');
            if (protectionMarkup.Length > 0)
                protection = "<protection" + protectionMarkup + "/>";
        }
        if (fill != null)
            markup.Append(fill);
        if (alignment != null)
            markup.Append(alignment);
        if (border != null)
            markup.Append(border);
        if (protection != null)
            markup.Append(protection);
        _ = styles;
        return markup.Append("</dxf>").ToString();
    }

    static XlsColor? Full(IReadOnlyDictionary<int, XlsColor>? colors, int type) =>
        colors != null && colors.TryGetValue(type, out var color) && color.Kind != XlsColor.Unset ? color : null;

    /// <summary>A color element: the color in full where the extension gives one, else the index.</summary>
    static void Color(StringBuilder markup, string element, int index, XlsColor? full)
    {
        if (full is { } color)
            XlsxStyles.Color(markup, element, color);
        else
            markup.Append('<').Append(element).Append(" indexed=\"").Append(index).Append("\"/>");
    }

    static void Side(StringBuilder markup, string element, bool set, int style, int color, XlsColor? full)
    {
        if (!set)
            return;
        if (style <= 0 || style >= BorderStyles.Length)
        {
            markup.Append('<').Append(element).Append("/>");
            return;
        }
        markup.Append('<').Append(element).Append(" style=\"").Append(BorderStyles[style]).Append("\">");
        Color(markup, "color", color, full);
        markup.Append("</").Append(element).Append('>');
    }

    /// <summary>The bits of a font's style that stand behind bold and italic, in the order of the markup; the format names only the first ([MS-XLS] 2.5.247 Stxp, Ts).</summary>
    static readonly (uint Bit, string Element)[] Styles = [(0x80, "strike"), (0x20, "condense"), (0x40, "extend"), (0x08, "outline"), (0x10, "shadow")];

    /// <summary>The font of a DXFN ([MS-XLS] 2.5.93 DXFFntD): what it sets of the style, weight, underline, position and color.</summary>
    static void Font(StringBuilder markup, ReadOnlySpan<byte> font, XlsColor? full, int scheme)
    {
        // The name (64 bytes), then Stxp: height (4), style (4), weight (2), position (2), underline (1), family, charset, unused.
        var height = BinaryPrimitives.ReadInt32LittleEndian(font[64..]);
        var style = BinaryPrimitives.ReadUInt32LittleEndian(font[68..]);
        var weight = BinaryPrimitives.ReadUInt16LittleEndian(font[72..]);
        var script = BinaryPrimitives.ReadUInt16LittleEndian(font[74..]);
        var underline = font[76];
        var color = BinaryPrimitives.ReadInt32LittleEndian(font[80..]);
        var styleNinch = BinaryPrimitives.ReadUInt32LittleEndian(font[88..]);
        var scriptNinch = BinaryPrimitives.ReadUInt32LittleEndian(font[92..]) != 0;
        var underlineNinch = BinaryPrimitives.ReadUInt32LittleEndian(font[96..]) != 0;
        var weightNinch = BinaryPrimitives.ReadUInt32LittleEndian(font[100..]) != 0;
        var inner = new StringBuilder();
        if (!weightNinch && weight != 0xFFFF)
            inner.Append(weight >= 700 ? "<b/>" : "<b val=\"0\"/>");
        if ((styleNinch & 2) == 0)
            inner.Append((style & 2) != 0 ? "<i/>" : "<i val=\"0\"/>");
        foreach (var (bit, element) in Styles)
        {
            if ((styleNinch & bit) == 0)
                inner.Append('<').Append(element).Append((style & bit) != 0 ? "/>" : " val=\"0\"/>");
        }
        if (!underlineNinch && underline != 0xFF)
        {
            switch (underline)
            {
                case 0:
                    inner.Append("<u val=\"none\"/>");
                    break;
                case 1:
                    inner.Append("<u/>");
                    break;
                case 2:
                    inner.Append("<u val=\"double\"/>");
                    break;
                case 0x21:
                    inner.Append("<u val=\"singleAccounting\"/>");
                    break;
                case 0x22:
                    inner.Append("<u val=\"doubleAccounting\"/>");
                    break;
            }
        }
        if (!scriptNinch && script <= 2)
            inner.Append("<vertAlign val=\"").Append(script switch { 1 => "superscript", 2 => "subscript", _ => "baseline" }).Append("\"/>");
        if (height > 0)
            inner.Append("<sz val=\"").Append((height / 20.0).ToString(CultureInfo.InvariantCulture)).Append("\"/>");
        if (color == 0x7FFF)
            inner.Append("<color auto=\"1\"/>");
        else if (color != -1)
            Color(inner, "color", color, full);
        // Excel's own rules never set the face, formats of tables and rules of other programs do.
        var named = font[0] is > 0 and < 32;
        if (font[0] is var length && named)
        {
            var name = BiffRecord.Over(font[..64].ToArray(), 1).XLUnicodeStringNoCch(length);
            inner.Append("<name val=\"").Append(XmlOut.Escape(Strings.XString.Encode(name), attribute: true)).Append("\"/>");
            if (font[77] != 0)
                inner.Append("<family val=\"").Append(font[77]).Append("\"/>");
            if (font[78] != 0)
                inner.Append("<charset val=\"").Append(font[78]).Append("\"/>");
        }
        // A face that is none of the theme's Excel marks as such.
        if (named || scheme is 1 or 2)
            inner.Append("<scheme val=\"").Append(scheme switch { 1 => "major", 2 => "minor", _ => "none" }).Append("\"/>");
        if (inner.Length > 0)
            markup.Append("<font>").Append(inner).Append("</font>");
    }
}
