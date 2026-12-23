using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The styles part ([MS-XLSB] 2.1.7.50) as the styles.xml Excel writes for it: number formats, fonts, fills, borders,
/// the formats of styles and cells, the styles, the formats of rules, table styles, colors and the extensions.
/// </summary>
static class StylesPart
{
    internal static readonly string[] Patterns =
    [
        "none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid",
        "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625",
    ];

    internal static readonly string[] BorderStyles =
    [
        "none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot",
        "mediumDashDotDot", "slantDashDot",
    ];

    internal static readonly string[] Horizontal = ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];

    internal static readonly string[] Vertical = ["top", "center", "bottom", "justify", "distributed"];

    internal static readonly string[] TableElements =
    [
        "wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe", "secondRowStripe", "firstColumnStripe",
        "secondColumnStripe", "firstHeaderCell", "lastHeaderCell", "firstTotalCell", "lastTotalCell", "firstSubtotalColumn",
        "secondSubtotalColumn", "thirdSubtotalColumn", "firstSubtotalRow", "secondSubtotalRow", "thirdSubtotalRow", "blankRow",
        "firstColumnSubheading", "secondColumnSubheading", "thirdColumnSubheading", "firstRowSubheading", "secondRowSubheading",
        "thirdRowSubheading", "pageFieldLabels", "pageFieldValues",
    ];

    /// <summary>The parts of a slicer's style, and the number of the first of them: those of tables, slicers and timelines are numbered on.</summary>
    internal const int FirstSlicerElement = 0x1C, FirstTimelineElement = 0x24;

    internal static readonly string[] SlicerElements =
    [
        "unselectedItemWithData", "unselectedItemWithNoData", "selectedItemWithData", "selectedItemWithNoData",
        "hoveredUnselectedItemWithData", "hoveredSelectedItemWithData", "hoveredUnselectedItemWithNoData", "hoveredSelectedItemWithNoData",
    ];

    internal static readonly string[] TimelineElements =
    [
        "selectionLabel", "timeLevel", "periodLabel1", "periodLabel2", "selectedTimeBlock", "unselectedTimeBlock", "selectedTimeBlockSpace",
    ];

    /// <summary>
    /// The styles as markup, and the fonts as the runs of rich text write them (rPr's content, the font's name as rFont),
    /// by their places.
    /// </summary>
    public static byte[] ToXml(byte[] part, Diagnostics diagnostics, out List<string> runFonts)
    {
        runFonts = [];
        var xml = new Markup();
        xml.Start("styleSheet").Attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
            .Attr("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
            .Attr("mc:Ignorable", "x14ac x16r2 xr")
            .Attr("xmlns:x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac")
            .Attr("xmlns:x16r2", "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main")
            .Attr("xmlns:xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
        var reader = new RecordReader(part);
        var fonts = new List<string>();
        var knownFonts = false;
        var extensions = new List<string>();
        StringBuilder? extension = null;
        string? uid = null;
        var styleXfs = false;
        var depth = xml.Depth;
        while (reader.Read())
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.BeginStyleSheet:
                case Brt.EndStyleSheet:
                case Brt.ACBegin:
                case Brt.ACEnd:
                case Brt.FRTBegin:
                case Brt.FRTEnd:
                case Brt.BeginStyleSheetExt14:
                case Brt.EndStyleSheetExt14:
                case Brt.BeginTimelineStylesheetExt15:
                case Brt.EndTimelineStylesheetExt15:
                case Brt.BeginColorPalette:
                    break;
                case Brt.BeginFmts:
                    xml.Start("numFmts").Attr("count", data.U32());
                    break;
                case Brt.Fmt:
                    {
                        var id = data.U16();
                        xml.Start("numFmt").Attr("numFmtId", id).Escaped("formatCode", data.Text()).End();
                        break;
                    }
                case Brt.BeginFonts:
                    fonts.Clear();
                    break;
                case Brt.Font:
                    {
                        var (font, run) = Font(data);
                        fonts.Add(font);
                        runFonts.Add(run);
                        break;
                    }
                case Brt.KnownFonts:
                    knownFonts = true;
                    break;
                case Brt.EndFonts:
                    xml.Start("fonts").Attr("count", fonts.Count);
                    if (knownFonts)
                        xml.Attr("x14ac:knownFonts", "1");
                    foreach (var font in fonts)
                        xml.Raw(font);
                    xml.End();
                    break;
                case Brt.BeginFills:
                    xml.Start("fills").Attr("count", data.U32());
                    break;
                case Brt.Fill:
                    Fill(xml, data);
                    break;
                case Brt.BeginBorders:
                    xml.Start("borders").Attr("count", data.U32());
                    break;
                case Brt.Border:
                    Border(xml, data);
                    break;
                case Brt.BeginCellStyleXFs:
                    xml.Start("cellStyleXfs").Attr("count", data.U32());
                    styleXfs = true;
                    break;
                case Brt.BeginCellXFs:
                    xml.Start("cellXfs").Attr("count", data.U32());
                    styleXfs = false;
                    break;
                case Brt.XF:
                    Xf(xml, data, styleXfs);
                    break;
                case Brt.BeginStyles:
                    xml.Start("cellStyles").Attr("count", data.U32());
                    break;
                case Brt.Uid:
                    {
                        var guid = new Guid(data.Bytes(16));
                        uid = guid == Guid.Empty ? null : WorkbookPart.GuidText(guid);
                        break;
                    }
                case Brt.Style:
                    {
                        var xf = data.U32();
                        var flags = data.U16();
                        var builtin = data.U8();
                        var level = data.U8();
                        var name = data.Text();
                        xml.Start("cellStyle").Escaped("name", name).Attr("xfId", xf);
                        if ((flags & 1) != 0)
                        {
                            xml.Attr("builtinId", builtin);
                            if (builtin is 1 or 2)
                                xml.Attr("iLevel", level);
                        }
                        xml.Flag("hidden", (flags & 2) != 0).Flag("customBuiltin", (flags & 4) != 0).Attr("xr:uid", uid).End();
                        uid = null;
                        break;
                    }
                case Brt.BeginDXFs:
                    xml.Start("dxfs").Attr("count", data.U32());
                    break;
                case Brt.DXF:
                    data.Skip(2);
                    Dxf(xml, ref data);
                    break;
                case Brt.BeginTableStyles:
                    {
                        var count = data.U32();
                        var list = data.NullableText();
                        var pivot = data.NullableText();
                        xml.Start("tableStyles").Attr("count", count).Escaped("defaultTableStyle", list).Escaped("defaultPivotStyle", pivot);
                        break;
                    }
                case Brt.BeginTableStyle:
                    {
                        var flags = data.U16();
                        var count = data.U32();
                        var name = data.NullableText();
                        xml.Start("tableStyle").Escaped("name", name);
                        if ((flags & 2) == 0)
                            xml.Attr("pivot", "0");
                        if ((flags & 4) == 0)
                            xml.Attr("table", "0");
                        xml.Attr("count", count);
                        if (uid != null)
                            xml.Attr("xr9:uid", uid).Attr("xmlns:xr9", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision9");
                        uid = null;
                        break;
                    }
                case Brt.TableStyleElement:
                    {
                        var type = data.I32();
                        var size = data.U32();
                        var dxf = data.U32();
                        xml.Start("tableStyleElement").Attr("type", type >= 0 && type < TableElements.Length ? TableElements[type] : "wholeTable");
                        if (size != 1)
                            xml.Attr("size", size);
                        xml.Attr("dxfId", dxf).End();
                        break;
                    }
                case Brt.EndTableStyle:
                case Brt.EndFmts:
                case Brt.EndFills:
                case Brt.EndBorders:
                case Brt.EndCellStyleXFs:
                case Brt.EndCellXFs:
                case Brt.EndStyles:
                case Brt.EndDXFs:
                case Brt.EndTableStyles:
                    xml.End();
                    break;
                case Brt.BeginIndexedColors:
                    xml.Start("colors").Start("indexedColors");
                    break;
                case Brt.IndexedColor:
                    {
                        var (r, g, b) = (data.U8(), data.U8(), data.U8());
                        xml.Start("rgbColor").Attr("rgb", "FF" + r.ToString("X2", CultureInfo.InvariantCulture) + g.ToString("X2", CultureInfo.InvariantCulture) + b.ToString("X2", CultureInfo.InvariantCulture)).End();
                        break;
                    }
                case Brt.EndIndexedColors:
                    xml.End();
                    break;
                case Brt.BeginMRUColors:
                    if (xml.Depth == depth)
                        xml.Start("colors");
                    xml.Start("mruColors");
                    break;
                case Brt.MRUColor:
                    Color(xml, "color", data.Bytes(8));
                    break;
                case Brt.EndMRUColors:
                    xml.End();
                    break;
                case Brt.EndColorPalette:
                    if (xml.Depth > depth)
                        xml.EndTo(depth);
                    break;
                case Brt.BeginDXF14s:
                    {
                        data.Skip(4);
                        extension = new StringBuilder("<ext uri=\"{46F421CA-312F-682f-3DD2-61675219B42D}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:dxfs count=\"")
                            .Append(data.U32().ToString(CultureInfo.InvariantCulture)).Append("\">");
                        break;
                    }
                case Brt.DXF14:
                    {
                        data.Skip(6);
                        var dxf = new Markup();
                        Dxf(dxf, ref data, "x14:");
                        extension?.Append(WorkbookPart.Fragment(dxf));
                        break;
                    }
                case Brt.EndDXF14s:
                    if (extension != null)
                        extensions.Add(extension.Append("</x14:dxfs></ext>").ToString());
                    extension = null;
                    break;
                case Brt.BeginDXFs15:
                    {
                        data.Skip(4);
                        extension = new StringBuilder("<ext uri=\"{A0A4C193-F2C1-4fcb-8827-314CF55A85BB}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"><x15:dxfs count=\"")
                            .Append(data.U32().ToString(CultureInfo.InvariantCulture)).Append("\">");
                        break;
                    }
                case Brt.DXF15:
                    {
                        data.Skip(6);
                        var dxf = new Markup();
                        Dxf(dxf, ref data, "x15:");
                        extension?.Append(WorkbookPart.Fragment(dxf));
                        break;
                    }
                case Brt.EndDXFs15:
                    if (extension != null)
                        extensions.Add(extension.Append("</x15:dxfs></ext>").ToString());
                    extension = null;
                    break;
                case Brt.BeginSlicerStyles:
                    data.Skip(4);
                    extension = new StringBuilder("<ext uri=\"{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:slicerStyles defaultSlicerStyle=\"")
                        .Append(XmlOut.Escape(data.Text(), attribute: true)).Append('"');
                    break;
                case Brt.BeginSlicerStyle:
                    {
                        data.Skip(4);
                        Open(extension, "x14:slicerStyles");
                        extension?.Append("<x14:slicerStyle name=\"").Append(XmlOut.Escape(data.NullableText() ?? "", attribute: true)).Append("\">");
                        break;
                    }
                case Brt.BeginSlicerStyleElements:
                    extension?.Append("<x14:slicerStyleElements>");
                    break;
                case Brt.SlicerStyleElement:
                    {
                        data.Skip(4);
                        var type = data.I32() - FirstSlicerElement;
                        var dxf = data.U32();
                        extension?.Append("<x14:slicerStyleElement type=\"").Append(type >= 0 && type < SlicerElements.Length ? SlicerElements[type] : "unselectedItemWithData")
                            .Append("\" dxfId=\"").Append(dxf.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
                        break;
                    }
                case Brt.EndSlicerStyleElements:
                    extension?.Append("</x14:slicerStyleElements>");
                    break;
                case Brt.EndSlicerStyle:
                    extension?.Append("</x14:slicerStyle>");
                    break;
                case Brt.EndSlicerStyles:
                    if (extension != null)
                        extensions.Add(Close(extension, "x14:slicerStyles") + "</ext>");
                    extension = null;
                    break;
                case Brt.BeginTimelineStyles:
                    data.Skip(4);
                    extension = new StringBuilder("<ext uri=\"{9260A510-F301-46a8-8635-F512D64BE5F5}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"><x15:timelineStyles defaultTimelineStyle=\"")
                        .Append(XmlOut.Escape(data.Text(), attribute: true)).Append('"');
                    break;
                case Brt.BeginTimelineStyle:
                    {
                        data.Skip(4);
                        Open(extension, "x15:timelineStyles");
                        extension?.Append("<x15:timelineStyle name=\"").Append(XmlOut.Escape(data.NullableText() ?? "", attribute: true)).Append("\">");
                        break;
                    }
                case Brt.BeginTimelineStyleElements:
                    extension?.Append("<x15:timelineStyleElements>");
                    break;
                case Brt.TimelineStyleElement:
                    {
                        data.Skip(4);
                        var type = data.I32() - FirstTimelineElement;
                        var dxf = data.U32();
                        extension?.Append("<x15:timelineStyleElement type=\"").Append(type >= 0 && type < TimelineElements.Length ? TimelineElements[type] : "selectionLabel")
                            .Append("\" dxfId=\"").Append(dxf.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
                        break;
                    }
                case Brt.EndTimelineStyleElements:
                    extension?.Append("</x15:timelineStyleElements>");
                    break;
                case Brt.EndTimelineStyle:
                    extension?.Append("</x15:timelineStyle>");
                    break;
                case Brt.EndTimelineStyles:
                    if (extension != null)
                        extensions.Add(Close(extension, "x15:timelineStyles") + "</ext>");
                    extension = null;
                    break;
                default:
                    diagnostics.Skipped("styles", reader.Type);
                    break;
            }
        }
        xml.EndTo(depth);
        if (extensions.Count > 0)
        {
            xml.Start("extLst");
            foreach (var e in extensions)
                xml.Raw(e);
            xml.End();
        }
        return xml.ToArray();

        // The default style's element is written closed unless styles of its own follow.
        static void Open(StringBuilder? extension, string element)
        {
            if (extension != null && extension[^1] == '"')
                extension.Append('>');
        }

        static string Close(StringBuilder extension, string element) =>
            extension[^1] == '"' ? extension.Append("/>").ToString() : extension.Append("</").Append(element).Append('>').ToString();
    }

    /// <summary>A font's element, and the content of a run's properties for it.</summary>
    static (string Font, string Run) Font(Fields data)
    {
        var height = data.U16();
        var flags = data.U16();
        var weight = data.U16();
        var script = data.U16();
        var underline = data.U8();
        var family = data.U8();
        var charset = data.U8();
        data.Skip(1);
        var color = data.Bytes(8);
        var scheme = data.U8();
        var name = data.Text();
        var head = new StringBuilder();
        if (weight >= 700)
            head.Append("<b/>");
        if ((flags & 2) != 0)
            head.Append("<i/>");
        if ((flags & 8) != 0)
            head.Append("<strike/>");
        if ((flags & 0x40) != 0)
            head.Append("<condense/>");
        if ((flags & 0x80) != 0)
            head.Append("<extend/>");
        if ((flags & 0x10) != 0)
            head.Append("<outline/>");
        if ((flags & 0x20) != 0)
            head.Append("<shadow/>");
        if (Underline(underline) is { } u)
            head.Append(u == "single" ? "<u/>" : "<u val=\"" + u + "\"/>");
        if (script is 1 or 2)
            head.Append(script == 1 ? "<vertAlign val=\"superscript\"/>" : "<vertAlign val=\"subscript\"/>");
        head.Append("<sz val=\"").Append(Number(height / 20.0)).Append("\"/>");
        var colorMarkup = new Markup();
        Color(colorMarkup, "color", color);
        head.Append(WorkbookPart.Fragment(colorMarkup));
        var tail = new StringBuilder();
        if (family != 0)
            tail.Append("<family val=\"").Append(family.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
        if (charset != 0)
            tail.Append("<charset val=\"").Append(charset.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
        if (scheme is 1 or 2)
            tail.Append("<scheme val=\"").Append(scheme == 1 ? "major" : "minor").Append("\"/>");
        var escaped = XmlOut.Escape(name, attribute: true);
        var font = "<font>" + head + "<name val=\"" + escaped + "\"/>" + tail + "</font>";
        var run = head + "<rFont val=\"" + escaped + "\"/>" + tail;
        return (font, run);
    }

    static string? Underline(int value) => value switch
    {
        1 => "single",
        2 => "double",
        0x21 => "singleAccounting",
        0x22 => "doubleAccounting",
        _ => null,
    };

    static void Fill(Markup xml, Fields data)
    {
        var pattern = data.I32();
        var fore = data.Bytes(8);
        var back = data.Bytes(8);
        xml.Start("fill");
        if (pattern == 0x28)
        {
            var type = data.I32();
            var degree = data.F64();
            var (left, right, top, bottom) = (data.F64(), data.F64(), data.F64(), data.F64());
            var count = data.Count(16);
            xml.Start("gradientFill");
            if (type == 1)
                xml.Attr("type", "path");
            xml.Attr("degree", degree, 0).Attr("left", left, 0).Attr("right", right, 0).Attr("top", top, 0).Attr("bottom", bottom, 0);
            for (var i = 0; i < count; i++)
            {
                var color = data.Bytes(8);
                var position = data.F64();
                xml.Start("stop").Attr("position", position);
                Color(xml, "color", color);
                xml.End();
            }
            xml.End();
        }
        else
        {
            xml.Start("patternFill");
            if (pattern >= 0 && pattern < Patterns.Length)
                xml.Attr("patternType", Patterns[pattern]);
            if (pattern != 0)
            {
                if (!Indexed(fore, 64))
                    Color(xml, "fgColor", fore);
                if (!Indexed(back, 65))
                    Color(xml, "bgColor", back);
            }
            xml.End();
        }
        xml.End();
    }

    static bool Indexed(ReadOnlySpan<byte> color, int index) => (color[0] >> 1) == 1 && color[1] == index && color[2] == 0 && color[3] == 0;

    static void Border(Markup xml, Fields data)
    {
        var flags = data.U8();
        Span<byte> top = stackalloc byte[10], bottom = stackalloc byte[10], left = stackalloc byte[10], right = stackalloc byte[10], diagonal = stackalloc byte[10];
        data.Bytes(10).CopyTo(top);
        data.Bytes(10).CopyTo(bottom);
        data.Bytes(10).CopyTo(left);
        data.Bytes(10).CopyTo(right);
        data.Bytes(10).CopyTo(diagonal);
        xml.Start("border").Flag("diagonalUp", (flags & 2) != 0).Flag("diagonalDown", (flags & 1) != 0);
        Line(xml, "left", left);
        Line(xml, "right", right);
        Line(xml, "top", top);
        Line(xml, "bottom", bottom);
        Line(xml, "diagonal", diagonal);
        xml.End();

        static void Line(Markup xml, string name, ReadOnlySpan<byte> blxf)
        {
            xml.Start(name);
            var style = blxf[0];
            if (style != 0)
            {
                xml.Attr("style", style < BorderStyles.Length ? BorderStyles[style] : "thin");
                Color(xml, "color", blxf[2..10]);
            }
            xml.End();
        }
    }

    static void Xf(Markup xml, Fields data, bool style)
    {
        var parent = data.U16();
        var format = data.U16();
        var font = data.U16();
        var fill = data.U16();
        var border = data.U16();
        var rotation = data.U8();
        var indent = data.U8();
        var flags = data.U16();
        var apply = data.U16() & 0x3F;
        xml.Start("xf").Attr("numFmtId", format).Attr("fontId", font).Attr("fillId", fill).Attr("borderId", border);
        if (!style)
            xml.Attr("xfId", parent);
        xml.Flag("quotePrefix", (flags & 0x8000) != 0).Flag("pivotButton", (flags & 0x4000) != 0);
        // A cell's format names what it sets apart from its style; a style's what it leaves out.
        if (style)
        {
            xml.Flag("applyNumberFormat", (apply & 1) == 0, true).Flag("applyFont", (apply & 2) == 0, true).Flag("applyFill", (apply & 16) == 0, true)
                .Flag("applyBorder", (apply & 8) == 0, true).Flag("applyAlignment", (apply & 4) == 0, true).Flag("applyProtection", (apply & 32) == 0, true);
        }
        else
        {
            xml.Flag("applyNumberFormat", (apply & 1) != 0).Flag("applyFont", (apply & 2) != 0).Flag("applyFill", (apply & 16) != 0)
                .Flag("applyBorder", (apply & 8) != 0).Flag("applyAlignment", (apply & 4) != 0).Flag("applyProtection", (apply & 32) != 0);
        }
        var horizontal = flags & 7;
        var vertical = (flags >> 3) & 7;
        var wrap = (flags & 0x40) != 0;
        var justifyLast = (flags & 0x80) != 0;
        var shrink = (flags & 0x100) != 0;
        var order = (flags >> 10) & 3;
        if (horizontal != 0 || vertical != 2 || rotation != 0 || wrap || indent != 0 || justifyLast || shrink || order != 0)
        {
            xml.Start("alignment");
            if (horizontal != 0)
                xml.Attr("horizontal", Horizontal[horizontal]);
            if (vertical != 2)
                xml.Attr("vertical", vertical < Vertical.Length ? Vertical[vertical] : "bottom");
            xml.Attr("textRotation", rotation, 0).Flag("wrapText", wrap).Attr("indent", indent, 0).Flag("justifyLastLine", justifyLast)
                .Flag("shrinkToFit", shrink).Attr("readingOrder", order, 0).End();
        }
        var locked = (flags & 0x1000) != 0;
        var hidden = (flags & 0x2000) != 0;
        if (!locked || hidden)
            xml.Start("protection").Flag("locked", locked, true).Flag("hidden", hidden).End();
        xml.End();
    }

    /// <summary>A rule's formats (XFProps): font, number format, fill, alignment, border, protection, as dxf writes them.</summary>
    internal static void Dxf(Markup xml, ref Fields data, string prefix = "")
    {
        xml.Start(prefix + "dxf");
        DxfContent(xml, ref data);
        xml.End();
    }

    /// <summary>What stands in a differential format.</summary>
    internal static void DxfContent(Markup xml, ref Fields data)
    {
        data.Skip(2);
        var count = data.U16();
        var props = new List<(int Type, byte[] Data)>(count);
        for (var i = 0; i < count; i++)
        {
            var type = data.U16();
            var size = data.U16();
            if (size < 4)
                throw new InvalidDataException("A format's property is cut short.");
            props.Add((type, data.Bytes(size - 4).ToArray()));
        }
        // Font.
        if (props.Exists(p => p.Type is 5 or >= 0x18 and <= 0x25))
        {
            xml.Start("font");
            Bool(0x19, "b", d => BinaryPrimitives.ReadUInt16LittleEndian(d) >= 700);
            Bool(0x1C, "i", d => d[0] != 0);
            Bool(0x1D, "strike", d => d[0] != 0);
            Bool(0x20, "condense", d => d[0] != 0);
            Bool(0x21, "extend", d => d[0] != 0);
            Bool(0x1E, "outline", d => d[0] != 0);
            Bool(0x1F, "shadow", d => d[0] != 0);
            if (Find(0x1A) is { } u)
            {
                var value = BinaryPrimitives.ReadUInt16LittleEndian(u);
                xml.Start("u");
                if (value != 1)
                    xml.Attr("val", Underline(value) ?? "none");
                xml.End();
            }
            if (Find(0x1B) is { } script)
                xml.Element("vertAlign", "val", BinaryPrimitives.ReadUInt16LittleEndian(script) switch { 1 => "superscript", 2 => "subscript", _ => "baseline" });
            if (Find(0x24) is { } size)
                xml.Element("sz", "val", Number(BinaryPrimitives.ReadUInt32LittleEndian(size) / 20.0));
            if (Find(5) is { } color)
                PropColor(xml, "color", color);
            if (Find(0x18) is { } name && name.Length >= 2)
            {
                var length = BinaryPrimitives.ReadUInt16LittleEndian(name);
                xml.Element("name", "val", Encoding.Unicode.GetString(name, 2, Math.Min(length * 2, name.Length - 2)));
            }
            if (Find(0x23) is { } family)
                xml.Element("family", "val", family[0]);
            if (Find(0x22) is { } charset)
                xml.Element("charset", "val", charset[0]);
            if (Find(0x25) is { } scheme)
                xml.Element("scheme", "val", scheme[0] switch { 1 => "major", 2 => "minor", _ => "none" });
            xml.End();
        }
        // Number format.
        if (Find(0x29) is { } id)
        {
            xml.Start("numFmt").Attr("numFmtId", BinaryPrimitives.ReadUInt16LittleEndian(id));
            if (Find(0x26) is { } code && code.Length >= 2)
            {
                var length = BinaryPrimitives.ReadUInt16LittleEndian(code);
                var text = code.Length >= 2 + length * 2 ? Encoding.Unicode.GetString(code, 2, length * 2)
                    : code.Length >= 3 + length ? Encoding.Latin1.GetString(code, 3, length) : "";
                xml.Escaped("formatCode", text);
            }
            xml.End();
        }
        // Fill.
        if (Find(0) is not null || Find(1) is not null || Find(2) is not null || Find(3) is not null)
        {
            xml.Start("fill");
            if (Find(3) is { } gradient)
            {
                var g = new Fields(gradient);
                var type = g.I32();
                var degree = g.F64();
                var (left, right, top, bottom) = (g.F64(), g.F64(), g.F64(), g.F64());
                xml.Start("gradientFill");
                if (type == 1)
                    xml.Attr("type", "path");
                xml.Attr("degree", degree, 0).Attr("left", left, 0).Attr("right", right, 0).Attr("top", top, 0).Attr("bottom", bottom, 0);
                foreach (var (t, stop) in props)
                {
                    if (t != 4)
                        continue;
                    var position = BinaryPrimitives.ReadDoubleLittleEndian(stop.AsSpan(2));
                    xml.Start("stop").Attr("position", position);
                    PropColor(xml, "color", stop.AsSpan(10, 8).ToArray());
                    xml.End();
                }
                xml.End();
            }
            else
            {
                xml.Start("patternFill");
                if (Find(0) is { } p && p[0] < Patterns.Length)
                    xml.Attr("patternType", Patterns[p[0]]);
                if (Find(1) is { } fore)
                    PropColor(xml, "fgColor", fore);
                if (Find(2) is { } back)
                    PropColor(xml, "bgColor", back);
                xml.End();
            }
            xml.End();
        }
        // Alignment.
        if (props.Exists(p => p.Type is >= 0x0F and <= 0x16 or 0x2A))
        {
            xml.Start("alignment");
            if (Find(0x0F) is { } h)
                xml.Attr("horizontal", h[0] < Horizontal.Length ? Horizontal[h[0]] : "general");
            if (Find(0x10) is { } v)
                xml.Attr("vertical", v[0] < Vertical.Length ? Vertical[v[0]] : "bottom");
            if (Find(0x11) is { } rotation)
                xml.Attr("textRotation", rotation[0]);
            if (Find(0x14) is { } wrap)
                xml.Attr("wrapText", wrap[0] != 0 ? "1" : "0");
            if (Find(0x12) is { } indent)
                xml.Attr("indent", BinaryPrimitives.ReadUInt16LittleEndian(indent));
            if (Find(0x2A) is { } relative && BinaryPrimitives.ReadInt16LittleEndian(relative) != 255)
                xml.Attr("relativeIndent", BinaryPrimitives.ReadInt16LittleEndian(relative));
            if (Find(0x15) is { } last)
                xml.Attr("justifyLastLine", last[0] != 0 ? "1" : "0");
            if (Find(0x16) is { } shrink)
                xml.Attr("shrinkToFit", shrink[0] != 0 ? "1" : "0");
            if (Find(0x13) is { } order)
                xml.Attr("readingOrder", order[0]);
            xml.End();
        }
        // Border.
        if (props.Exists(p => p.Type is >= 6 and <= 0x0E))
        {
            xml.Start("border");
            if (Find(0x0D) is { } up)
                xml.Attr("diagonalUp", up[0] != 0 ? "1" : "0");
            if (Find(0x0E) is { } down)
                xml.Attr("diagonalDown", down[0] != 0 ? "1" : "0");
            Line(8, "left");
            Line(9, "right");
            Line(6, "top");
            Line(7, "bottom");
            Line(0x0A, "diagonal");
            Line(0x0B, "vertical");
            Line(0x0C, "horizontal");
            xml.End();
        }
        // Protection.
        if (Find(0x2B) is not null || Find(0x2C) is not null)
        {
            xml.Start("protection");
            if (Find(0x2B) is { } locked)
                xml.Attr("locked", locked[0] != 0 ? "1" : "0");
            if (Find(0x2C) is { } hidden)
                xml.Attr("hidden", hidden[0] != 0 ? "1" : "0");
            xml.End();
        }

        byte[]? Find(int type)
        {
            foreach (var (t, d) in props)
                if (t == type && d.Length > 0)
                    return d;
            return null;
        }

        void Bool(int type, string name, Func<byte[], bool> value)
        {
            if (Find(type) is not { } d)
                return;
            xml.Start(name);
            if (!value(d))
                xml.Attr("val", "0");
            xml.End();
        }

        void Line(int type, string name)
        {
            if (Find(type) is not { } d || d.Length < 10)
                return;
            var style = BinaryPrimitives.ReadUInt16LittleEndian(d.AsSpan(8));
            xml.Start(name);
            if (style != 0)
                xml.Attr("style", style < BorderStyles.Length ? BorderStyles[style] : "thin");
            if (style != 0 || (d[0] >> 1) != 0)
                PropColor(xml, "color", d);
            xml.End();
        }
    }

    /// <summary>An XFPropColor: kind and index or tint, then red, green, blue and alpha.</summary>
    static void PropColor(Markup xml, string name, byte[] color)
    {
        if (color.Length < 8)
            return;
        var kind = color[0] >> 1;
        var tint = BinaryPrimitives.ReadInt16LittleEndian(color.AsSpan(2));
        xml.Start(name);
        switch (kind)
        {
            case 0:
                xml.Attr("auto", "1");
                break;
            case 1:
                xml.Attr("indexed", color[1]);
                break;
            case 3:
                xml.Attr("theme", color[1]);
                break;
            default:
                xml.Attr("rgb", Argb(color[7], color[4], color[5], color[6]));
                break;
        }
        if (tint != 0)
            xml.Attr("tint", Tint(tint));
        xml.End();
    }

    /// <summary>A BrtColor as an element of its own: automatic, indexed, theme or ARGB, with its tint.</summary>
    internal static void Color(Markup xml, string name, ReadOnlySpan<byte> color)
    {
        var kind = color[0] >> 1;
        var tint = BinaryPrimitives.ReadInt16LittleEndian(color[2..]);
        xml.Start(name);
        switch (kind)
        {
            case 0:
                xml.Attr("auto", "1");
                break;
            case 1:
                xml.Attr("indexed", color[1]);
                break;
            case 3:
                xml.Attr("theme", color[1]);
                break;
            default:
                xml.Attr("rgb", Argb(color[7], color[4], color[5], color[6]));
                break;
        }
        if (tint != 0)
            xml.Attr("tint", Tint(tint));
        xml.End();
    }

    internal static string Argb(byte a, byte r, byte g, byte b) =>
        a.ToString("X2", CultureInfo.InvariantCulture) + r.ToString("X2", CultureInfo.InvariantCulture) + g.ToString("X2", CultureInfo.InvariantCulture) + b.ToString("X2", CultureInfo.InvariantCulture);

    /// <summary>A tint kept in sixteen bits as the fraction the markup writes.</summary>
    internal static string Tint(short value) => Number(value / 32767.0);

    internal static string Number(double value) => Markup.Number(value);
}
