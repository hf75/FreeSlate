using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// The formats of the workbook an OpenDocument file becomes, built as Excel builds them opening it: every cell style
/// the cells use is one cell format (xf) with its number format, font, fill, border, alignment and protection, each
/// of those kept once; the document's default cell style is the format of the style Normal.
/// </summary>
sealed class XlsxStyles
{
    readonly List<string> fonts = [];
    readonly List<string> fills = ["<fill><patternFill patternType=\"none\"/></fill>", "<fill><patternFill patternType=\"gray125\"/></fill>"];
    readonly List<string> borders = [];
    readonly List<string> formats = [];
    readonly Dictionary<string, int> fontIds = new(StringComparer.Ordinal), fillIds = new(StringComparer.Ordinal), borderIds = new(StringComparer.Ordinal),
        formatIds = new(StringComparer.Ordinal);
    readonly Dictionary<string, int> codes = new(StringComparer.Ordinal);
    readonly List<(int Id, string Code)> custom = [];
    readonly List<string> dxfs = [];
    readonly Dictionary<string, int> dxfIds = new(StringComparer.Ordinal);

    /// <summary>The name the workbook gives its Normal style (Excel names it in its language: Standard in German).</summary>
    public string NormalName { get; set; } = "Normal";

    /// <summary>The cell format of a cell format's parts, written once: its index.</summary>
    /// <param name="twin">Which of several formats that say the same it is: they stand in the file one by one.</param>
    public int Format(string numberFormat, string font, string fill, string border, string? alignment, string? protection, bool quotePrefix = false, int twin = 0)
    {
        var numberId = NumberFormatId(numberFormat);
        var fontId = Id(fonts, fontIds, font);
        var fillId = fill.Length == 0 ? 0 : Id(fills, fillIds, fill);
        var borderId = Id(borders, borderIds, border);
        var xf = new StringBuilder("<xf numFmtId=\"").Append(numberId.ToString(CultureInfo.InvariantCulture))
            .Append("\" fontId=\"").Append(fontId.ToString(CultureInfo.InvariantCulture))
            .Append("\" fillId=\"").Append(fillId.ToString(CultureInfo.InvariantCulture))
            .Append("\" borderId=\"").Append(borderId.ToString(CultureInfo.InvariantCulture)).Append("\" xfId=\"0\"");
        if (quotePrefix)
            xf.Append(" quotePrefix=\"1\"");
        if (numberId != 0)
            xf.Append(" applyNumberFormat=\"1\"");
        if (fontId != 0)
            xf.Append(" applyFont=\"1\"");
        if (fillId != 0)
            xf.Append(" applyFill=\"1\"");
        if (borderId != 0)
            xf.Append(" applyBorder=\"1\"");
        if (alignment != null)
            xf.Append(" applyAlignment=\"1\"");
        if (protection != null)
            xf.Append(" applyProtection=\"1\"");
        xf.Append(' ', twin);
        if (alignment == null && protection == null)
            xf.Append("/>");
        else
            xf.Append('>').Append(alignment).Append(protection).Append("</xf>");
        return Id(formats, formatIds, xf.ToString());
    }

    /// <summary>Whether a cell format formats numbers in general (numFmtId 0).</summary>
    public bool General(int index) => formats[index].StartsWith("<xf numFmtId=\"0\"", StringComparison.Ordinal);

    /// <summary>A cell format with another number format, written once: its index.</summary>
    public int WithNumberFormat(int index, string code)
    {
        var xf = formats[index];
        var numberId = NumberFormatId(code);
        var start = "<xf numFmtId=\"".Length;
        var end = xf.IndexOf('"', start);
        var changed = "<xf numFmtId=\"" + numberId.ToString(CultureInfo.InvariantCulture) + xf[end..];
        if (numberId != 0 && !changed.Contains(" applyNumberFormat=", StringComparison.Ordinal))
            changed = changed.Replace(" xfId=\"0\"", " xfId=\"0\" applyNumberFormat=\"1\"", StringComparison.Ordinal);
        return Id(formats, formatIds, changed);
    }

    /// <summary>A differential format (of a conditional format), written once: its index.</summary>
    public int Differential(string markup) => Id(dxfs, dxfIds, markup);

    static int Id(List<string> list, Dictionary<string, int> ids, string markup)
    {
        if (ids.TryGetValue(markup, out var id))
            return id;
        list.Add(markup);
        return ids[markup] = list.Count - 1;
    }

    /// <summary>The number of a format code: a built-in format's own, else one from 164 on.</summary>
    public int NumberFormatId(string code)
    {
        if (Builtin(code) is { } builtin)
            return builtin;
        if (codes.TryGetValue(code, out var id))
            return id;
        id = 164 + custom.Count;
        custom.Add((id, code));
        return codes[code] = id;
    }

    /// <summary>The built-in formats Excel writes by number and not by code.</summary>
    static int? Builtin(string code) => code switch
    {
        "General" => 0,
        "0" => 1,
        "0.00" => 2,
        "#,##0" => 3,
        "#,##0.00" => 4,
        "0%" => 9,
        "0.00%" => 10,
        "0.00E+00" => 11,
        "# ?/?" => 12,
        "# ??/??" => 13,
        "m/d/yyyy" => 14,
        "d-mmm-yy" => 15,
        "d-mmm" => 16,
        "mmm-yy" => 17,
        "h:mm AM/PM" => 18,
        "h:mm:ss AM/PM" => 19,
        "h:mm" => 20,
        "h:mm:ss" => 21,
        "m/d/yyyy h:mm" => 22,
        "#,##0 ;(#,##0)" => 37,
        "#,##0 ;[Red](#,##0)" => 38,
        "#,##0.00;(#,##0.00)" => 39,
        "#,##0.00;[Red](#,##0.00)" => 40,
        "mm:ss" => 45,
        "[h]:mm:ss" => 46,
        "mmss.0" => 47,
        "##0.0E+0" => 48,
        "@" => 49,
        _ => null,
    };

    /// <summary>The part of the formats: number formats, fonts, fills, borders, the Normal style and the cells' formats.</summary>
    public byte[] Part()
    {
        if (formats.Count == 0)
            throw new InvalidOperationException("The default format is to be made first.");
        var xml = new StringBuilder(XmlOut.Declaration)
            .Append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
        if (custom.Count > 0)
        {
            xml.Append("<numFmts count=\"").Append(custom.Count.ToString(CultureInfo.InvariantCulture)).Append("\">");
            foreach (var (id, code) in custom)
                xml.Append("<numFmt numFmtId=\"").Append(id.ToString(CultureInfo.InvariantCulture)).Append("\" formatCode=\"").Append(XmlOut.Escape(code, attribute: true)).Append("\"/>");
            xml.Append("</numFmts>");
        }
        List(xml, "fonts", fonts);
        List(xml, "fills", fills);
        List(xml, "borders", borders);
        // The Normal style: the default cell format's parts.
        var normal = formats[0];
        var end = normal.IndexOf(" xfId=", StringComparison.Ordinal);
        xml.Append("<cellStyleXfs count=\"1\">").Append(normal[..end]).Append("/></cellStyleXfs>");
        List(xml, "cellXfs", formats);
        xml.Append("<cellStyles count=\"1\"><cellStyle name=\"").Append(XmlOut.Escape(NormalName, attribute: true)).Append("\" xfId=\"0\" builtinId=\"0\"/></cellStyles>");
        List(xml, "dxfs", dxfs);
        xml.Append("</styleSheet>");
        return Encoding.UTF8.GetBytes(xml.ToString());
    }

    static void List(StringBuilder xml, string name, List<string> items)
    {
        xml.Append('<').Append(name).Append(" count=\"").Append(items.Count.ToString(CultureInfo.InvariantCulture)).Append("\">");
        foreach (var item in items)
            xml.Append(item);
        xml.Append("</").Append(name).Append('>');
    }
}
