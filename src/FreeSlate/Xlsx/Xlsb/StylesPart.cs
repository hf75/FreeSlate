using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Styles;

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
        xml.Start("styleSheet").Attr("xmlns", Exchange.Namespace("x")).Attr("xmlns:mc", Exchange.Namespace("mc")).Attr("mc:Ignorable", "x14ac x16r2 xr")
            .Attr("xmlns:x14ac", Exchange.Namespace("x14ac")).Attr("xmlns:x16r2", Exchange.Namespace("x16r2")).Attr("xmlns:xr", Exchange.Namespace("xr"));
        var reader = new RecordReader(part);
        var fonts = Markup.Piece();
        var known = false;
        Markup? extensions = null;
        string? uid = null;
        var (styleXfs, open) = (false, false);
        while (reader.Read())
        {
            var data = reader.Data;
            // A format of cells is complete with the record behind it that is none of an extension.
            if (open && reader.Type is not (Brt.FRTBegin or Brt.XfComplementId or Brt.FRTEnd))
            {
                xml.End();
                open = false;
            }
            switch (reader.Type)
            {
                case Brt.BeginStyleSheet or Brt.EndStyleSheet or Brt.ACBegin or Brt.ACEnd or Brt.FRTBegin or Brt.FRTEnd:
                case Brt.BeginStyleSheetExt14 or Brt.EndStyleSheetExt14 or Brt.BeginTimelineStylesheetExt15 or Brt.EndTimelineStylesheetExt15:
                    break;
                case Brt.BeginFmts:
                    xml.Start("numFmts").Attr("count", data.U32());
                    break;
                case Brt.Fmt:
                    xml.Start("numFmt").Attr("numFmtId", data.U16()).Escaped("formatCode", data.Text()).End();
                    break;
                case Brt.BeginFonts:
                    break;
                case Brt.Font:
                    fonts.Start("font");
                    Font(fonts, data, "name");
                    fonts.End();
                    var run = Markup.Piece();
                    Font(run, data, "rFont");
                    runFonts.Add(Encoding.UTF8.GetString(run.Written));
                    break;
                case Brt.KnownFonts:
                    known = true;
                    break;
                case Brt.EndFonts:
                    xml.Start("fonts").Attr("count", runFonts.Count).Attr("x14ac:knownFonts", known ? "1" : null).Raw(fonts.Written).End();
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
                    open = true;
                    break;
                case Brt.XfComplementId when open:
                    data.Skip(4);
                    xml.Start("extLst").Start("ext").Attr("uri", CellControls.Uri).Attr("xmlns:xfpb", CellControls.Bags.NamespaceName)
                        .Start("xfpb:xfComplement").Attr("i", data.U32()).End().End().End().End();
                    open = false;
                    break;
                case Brt.BeginStyles:
                    xml.Start("cellStyles").Attr("count", data.U32());
                    break;
                case Brt.Uid:
                    uid = new Guid(data.Bytes(16)) is var guid && guid != Guid.Empty ? guid.ToString("B").ToUpperInvariant() : null;
                    break;
                case Brt.Style:
                    Style(xml, data, uid);
                    uid = null;
                    break;
                case Brt.BeginDXFs:
                    xml.Start("dxfs").Attr("count", data.U32());
                    break;
                case Brt.DXF:
                    xml.Start("dxf");
                    DxfContent(xml, ref data);
                    xml.End();
                    break;
                case Brt.BeginTableStyles:
                    xml.Start("tableStyles").Attr("count", data.U32()).Escaped("defaultTableStyle", data.NullableText()).Escaped("defaultPivotStyle", data.NullableText());
                    break;
                case Brt.BeginTableStyle:
                    var (flags, count) = (data.U16(), data.U32());
                    xml.Start("tableStyle").Escaped("name", data.NullableText()).Flag("pivot", (flags & 2) != 0, true).Flag("table", (flags & 4) != 0, true).Attr("count", count);
                    if (uid != null)
                        xml.Attr("xr9:uid", uid).Attr("xmlns:xr9", Exchange.Namespace("xr9"));
                    uid = null;
                    break;
                case Brt.TableStyleElement:
                    xml.Start("tableStyleElement").Attr("type", Listed(TableElements, data.I32())).Attr("size", data.U32(), 1u).Attr("dxfId", data.U32(), uint.MaxValue).End();
                    break;
                case Brt.BeginColorPalette:
                    xml.Start("colors", quiet: true);
                    break;
                case Brt.BeginIndexedColors:
                    xml.Start("indexedColors");
                    break;
                case Brt.IndexedColor:
                    xml.Start("rgbColor").Attr("rgb", Rgb(data.Bytes(4))).End();
                    break;
                case Brt.BeginMRUColors:
                    xml.Start("mruColors");
                    break;
                case Brt.MRUColor:
                    Color(xml, "color", data.Bytes(8));
                    break;
                case Brt.EndTableStyle or Brt.EndFmts or Brt.EndFills or Brt.EndBorders or Brt.EndCellStyleXFs or Brt.EndCellXFs or Brt.EndStyles or Brt.EndDXFs or Brt.EndTableStyles:
                case Brt.EndIndexedColors or Brt.EndMRUColors or Brt.EndColorPalette when xml.Depth > 1:
                    xml.End();
                    break;
                case Brt.BeginDXF14s or Brt.BeginDXFs15:
                    data.Skip(4);
                    Extension(reader.Type == Brt.BeginDXF14s ? "x14:dxfs" : "x15:dxfs").Attr("count", data.U32());
                    break;
                case Brt.DXF14 or Brt.DXF15 when extensions != null:
                    data.Skip(4);
                    extensions.Start("dxf");
                    DxfContent(extensions, ref data);
                    extensions.End();
                    break;
                case Brt.BeginSlicerStyles:
                    data.Skip(4);
                    Extension("x14:slicerStyles").Escaped("defaultSlicerStyle", data.Text());
                    break;
                case Brt.BeginTimelineStyles:
                    data.Skip(4);
                    Extension("x15:timelineStyles").Escaped("defaultTimelineStyle", data.Text());
                    break;
                case Brt.BeginSlicerStyle or Brt.BeginTimelineStyle:
                    data.Skip(4);
                    extensions?.Start(reader.Type == Brt.BeginSlicerStyle ? "x14:slicerStyle" : "x15:timelineStyle").Escaped("name", data.NullableText() ?? "");
                    break;
                case Brt.BeginSlicerStyleElements or Brt.BeginTimelineStyleElements:
                    extensions?.Start(reader.Type == Brt.BeginSlicerStyleElements ? "x14:slicerStyleElements" : "x15:timelineStyleElements");
                    break;
                case Brt.SlicerStyleElement or Brt.TimelineStyleElement:
                    data.Skip(4);
                    var slicer = reader.Type == Brt.SlicerStyleElement;
                    extensions?.Start(slicer ? "x14:slicerStyleElement" : "x15:timelineStyleElement")
                        .Attr("type", slicer ? Listed(SlicerElements, data.I32() - FirstSlicerElement) : Listed(TimelineElements, data.I32() - FirstTimelineElement)).Attr("dxfId", data.U32(), uint.MaxValue).End();
                    break;
                case Brt.EndSlicerStyleElements or Brt.EndSlicerStyle or Brt.EndTimelineStyleElements or Brt.EndTimelineStyle when extensions is { Depth: > 1 }:
                    extensions.End();
                    break;
                case Brt.EndDXF14s or Brt.EndDXFs15 or Brt.EndSlicerStyles or Brt.EndTimelineStyles:
                    extensions?.EndTo(1);
                    break;
                default:
                    diagnostics.Skipped("styles", reader.Type);
                    break;
            }
        }
        xml.EndTo(1);
        if (extensions != null)
            xml.Raw(extensions.ToArray());
        return xml.ToArray();

        Markup Extension(string element) => (extensions ??= Markup.Piece().Start("extLst")).EndTo(1).Start("ext").Attr("uri", element switch
        {
            "x14:dxfs" => "{46F421CA-312F-682f-3DD2-61675219B42D}",
            "x15:dxfs" => "{A0A4C193-F2C1-4fcb-8827-314CF55A85BB}",
            "x14:slicerStyles" => "{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}",
            _ => "{9260A510-F301-46a8-8635-F512D64BE5F5}",
        }).Attr("xmlns:" + element[..3], Exchange.Namespace(element[..3])).Start(element);
    }

    /// <summary>One of some names by its number; the first for a number none has.</summary>
    static string Listed(string[] names, int number) => names[number >= 0 && number < names.Length ? number : 0];

    /// <summary>A color of the palette, whose bytes are red, green, blue and how much of it covers what is under it.</summary>
    static string Rgb(ReadOnlySpan<byte> color) => ((uint)color[3] << 24 | (uint)color[0] << 16 | (uint)color[1] << 8 | color[2]).ToString("X8", CultureInfo.InvariantCulture);

    static void Style(Markup xml, Fields data, string? uid)
    {
        var xf = data.U32();
        var flags = data.U16();
        var builtin = data.U8();
        var level = data.U8();
        xml.Start("cellStyle").Escaped("name", data.Text()).Attr("xfId", xf);
        if ((flags & 1) != 0)
        {
            xml.Attr("builtinId", builtin);
            if (builtin is 1 or 2)
                xml.Attr("iLevel", level);
        }
        xml.Flag("hidden", (flags & 2) != 0).Flag("customBuiltin", (flags & 4) != 0).Attr("xr:uid", uid).End();
    }

    /// <summary>What stands in the element of a font, or in the properties of a run, which call the font's name otherwise.</summary>
    internal static void Font(Markup xml, Fields data, string called)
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
        On("b", weight >= 700);
        On("i", (flags & 2) != 0);
        On("strike", (flags & 8) != 0);
        On("condense", (flags & 0x40) != 0);
        On("extend", (flags & 0x80) != 0);
        On("outline", (flags & 0x10) != 0);
        On("shadow", (flags & 0x20) != 0);
        if (Underline(underline) is { } line)
            xml.Start("u").Attr("val", line == "single" ? null : line).End();
        if (script is 1 or 2)
            xml.Element("vertAlign", "val", script == 1 ? "superscript" : "subscript");
        xml.Element("sz", "val", Markup.Number(height / 20.0));
        // A font without a color has the automatic one, which markup does not name.
        if (color[0] >> 1 != 0)
            Color(xml, "color", color);
        xml.Start(called).Escaped("val", data.Text()).End();
        if (family != 0)
            xml.Element("family", "val", family);
        if (charset != 0)
            xml.Element("charset", "val", charset);
        if (scheme is 1 or 2)
            xml.Element("scheme", "val", scheme == 1 ? "major" : "minor");

        void On(string name, bool on)
        {
            if (on)
                xml.Start(name).End();
        }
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
    }

    /// <summary>What stands in a differential format (XFProps): font, number format, fill, alignment, border, protection.</summary>
    internal static void DxfContent(Markup xml, ref Fields data)
    {
        // Lines that are meant for each cell, not for all of them together, lack the bit before the properties.
        var outline = (data.U16() & 0x8000) != 0;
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
                xml.Element("sz", "val", Markup.Number(BinaryPrimitives.ReadUInt32LittleEndian(size) / 20.0));
            if (Find(5) is { } color)
                PropColor(xml, "color", color);
            if (Find(0x18) is { } name && name.Length >= 2)
            {
                var length = BinaryPrimitives.ReadUInt16LittleEndian(name);
                xml.Element("name", "val", Wide.Read(name.AsSpan(2, Math.Min(length * 2, name.Length - 2))));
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
                var text = code.Length >= 2 + length * 2 ? Wide.Read(code.AsSpan(2, length * 2))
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
            xml.Flag("outline", outline, true);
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
            // Diagonal lines that are none are there only for the bits beside them.
            if (type == 0x0A && style == 0 && d[0] >> 1 == 0)
                return;
            xml.Start(name);
            if (style != 0)
                xml.Attr("style", style < BorderStyles.Length ? BorderStyles[style] : "thin");
            if (style != 0 || (d[0] >> 1) != 0)
                PropColor(xml, "color", d);
            xml.End();
        }
    }

    /// <summary>An XFPropColor, whose bytes are those of any other.</summary>
    static void PropColor(Markup xml, string name, byte[] color)
    {
        if (color.Length >= 8)
            Color(xml, name, color);
    }

    /// <summary>A BrtColor as an element of its own: automatic, indexed, theme or ARGB, with its tint.</summary>
    internal static void Color(Markup xml, string name, ReadOnlySpan<byte> color)
    {
        xml.Start(name);
        Color(xml, color);
        xml.End();
    }

    /// <summary>A BrtColor as the attributes of the element that is open.</summary>
    internal static void Color(Markup xml, ReadOnlySpan<byte> color)
    {
        var kind = color[0] >> 1;
        var tint = BinaryPrimitives.ReadInt16LittleEndian(color[2..]);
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
    }

    static string Argb(byte a, byte r, byte g, byte b) =>
        a.ToString("X2", CultureInfo.InvariantCulture) + r.ToString("X2", CultureInfo.InvariantCulture) + g.ToString("X2", CultureInfo.InvariantCulture) + b.ToString("X2", CultureInfo.InvariantCulture);

    /// <summary>A tint kept in sixteen bits as the fraction the markup writes.</summary>
    static string Tint(short value) => Markup.Number(value / 32767.0);
}
