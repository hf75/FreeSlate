using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

// The differential formats of the file and its styles for tables and pivot tables.
sealed partial class LaterParts
{
    const string StylesPart = "/xl/styles.xml";

    XDocument? styles;

    XElement Styles => (styles ??= package.ReadXml(StylesPart)).Root!;

    /// <summary>The differential formats of the package, to which those of the file and of its tables are added.</summary>
    XElement DifferentialFormats
    {
        get
        {
            if (Styles.Element(Main + "dxfs") is not { } list)
                Put(Styles, list = Element("dxfs"), ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs"]);
            return list;
        }
    }

    readonly Dictionary<string, int> formatPlaces = new(StringComparer.Ordinal);
    int firstFormat, formatCount;

    /// <summary>The place of a differential format among those of the package, to which it is added where it is new.</summary>
    int Differential(XElement format)
    {
        var markup = format.ToString(SaveOptions.DisableFormatting);
        if (formatPlaces.TryGetValue(markup, out var place))
            return place;
        var list = DifferentialFormats;
        if (formatCount == 0)
            formatCount = list.Elements().Count();
        list.Add(format);
        list.SetAttributeValue("count", formatCount + 1);
        return formatPlaces[markup] = formatCount++;
    }

    /// <summary>The number of the number format at a place of Excel's list (<see cref="FormatPlaces"/>).</summary>
    int FormatAt(int place) => place < FormatPlaces.Own ? Math.Max(0, FormatPlaces.Number(place)) : book.FormatOrder.Where(id => id >= 164).ElementAtOrDefault(place - FormatPlaces.Own);

    /// <summary>The place of a format the file names by its number among the DXF records; null for one it does not have.</summary>
    int? Numbered(uint number) => number < fileFormats.Count ? fileFormats[(int)number] : null;

    readonly List<int> fileFormats = [];

    void Formats()
    {
        var kept = new List<XElement>();
        for (var i = 0; i < globals.Count; i++)
        {
            if (globals[i].Type != Rt.Dxf)
                continue;
            var record = Whole(globals, ref i);
            var format = Element("dxf");
            Try(() =>
            {
                record.Skip(12 + 2);
                format = Properties(record);
            });
            kept.Add(format);
        }
        // Each keeps a place of its own, though two be alike: their numbers are what the file knows them by.
        if (kept.Count > 0)
        {
            var list = DifferentialFormats;
            firstFormat = list.Elements().Count();
            foreach (var format in kept)
            {
                fileFormats.Add(firstFormat + fileFormats.Count);
                formatPlaces.TryAdd(format.ToString(SaveOptions.DisableFormatting), fileFormats[^1]);
                list.Add(format);
            }
            formatCount = firstFormat + kept.Count;
            list.SetAttributeValue("count", formatCount);
        }
        TableStyles();
    }

    static readonly string[] StyleElements =
    [
        "wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe", "secondRowStripe", "firstColumnStripe", "secondColumnStripe",
        "firstHeaderCell", "lastHeaderCell", "firstTotalCell", "lastTotalCell", "firstSubtotalColumn", "secondSubtotalColumn", "thirdSubtotalColumn",
        "firstSubtotalRow", "secondSubtotalRow", "thirdSubtotalRow", "blankRow", "firstColumnSubheading", "secondColumnSubheading", "thirdColumnSubheading",
        "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading", "pageFieldLabels", "pageFieldValues",
    ];

    /// <summary>The workbook's own styles for tables and pivot tables, and those new ones get ([MS-XLS] 2.4.320 to 2.4.322).</summary>
    void TableStyles()
    {
        if (globals.Find(r => r.Type == Rt.TableStyles) is not { } head)
            return;
        head.Position = 12 + 4;
        var (table, pivot) = (head.U16(), head.U16());
        var list = Element("tableStyles", ("count", 0), ("defaultTableStyle", Given(head.Chars(table, true))), ("defaultPivotStyle", Given(head.Chars(pivot, true))));
        XElement? style = null;
        foreach (var record in globals)
        {
            if (record.Type is not (Rt.TableStyle or Rt.TableStyleElement))
                continue;
            Try(() =>
            {
                record.Position = 12;
                if (record.Type == Rt.TableStyle)
                {
                    var flags = record.U16();
                    record.Skip(4);
                    style = Element("tableStyle", ("name", Given(record.Chars(record.U16(), true))), ("pivot", Bit(flags, 2, true)), ("table", Bit(flags, 4, true)), ("count", 0));
                    if (style.Attribute("name") != null)
                        list.Add(style);
                }
                else if (record.U32() is var kind && kind < StyleElements.Length)
                {
                    var size = record.I32();
                    style?.Add(Element("tableStyleElement", ("type", StyleElements[kind]), ("size", Unless(size, 1)), ("dxfId", Numbered(record.U32()))));
                    style?.SetAttributeValue("count", style.Elements().Count());
                }
            });
        }
        list.SetAttributeValue("count", list.Elements().Count());
        if (Styles.Element(Main + "tableStyles") is { } old)
            old.ReplaceWith(list);
        else
            DifferentialFormats.AddAfterSelf(list);
    }

    // ------------------------------------------------------------------------------------------------------------
    // The properties of a format one by one

    static readonly string[] BorderStyles =
        ["none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];

    static readonly string[] Patterns =
    [
        "none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical",
        "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625",
    ];

    static readonly string[] Across = ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
    static readonly string[] Down = ["top", "center", "bottom", "justify", "distributed"];

    static string? Named(string[] names, int number) => (uint)number < (uint)names.Length ? names[number] : null;

    static XElement? Color(string name, XlsColor color) => color.Kind switch
    {
        XlsColor.Auto => Element(name, ("auto", true)),
        XlsColor.Indexed => Element(name, ("indexed", color.Value), ("tint", Tint(color))),
        XlsColor.Rgb => Element(name, ("rgb", "FF" + color.Value.ToString("X6", CultureInfo.InvariantCulture)), ("tint", Tint(color))),
        XlsColor.Theme => Element(name, ("theme", color.Value), ("tint", Tint(color))),
        _ => null,
    };

    static string? Tint(XlsColor color) => color.Tint == 0 ? null : color.Tint.ToString("G17", CultureInfo.InvariantCulture);

    /// <summary>A color of the properties ([MS-XLS] 2.5.285 XFPropColor): how it is given, its index, tint, and red, green and blue.</summary>
    static XlsColor PropertyColor(BiffRecord record)
    {
        var (kind, index, tint) = (record.U8() >> 1, record.U8(), record.I16() / 32767.0);
        var (red, green, blue, _) = (record.U8(), record.U8(), record.U8(), record.U8());
        return kind == XlsColor.Rgb ? new XlsColor(kind, (uint)(red << 16 | green << 8 | blue), tint) : new XlsColor(kind, index, tint);
    }

    /// <summary>What a list of properties sets ([MS-XLS] 2.5.288 XFProps), as a differential format: only what is listed stands in it.</summary>
    static XElement Properties(BiffRecord record)
    {
        var (font, fill, alignment, border, protection) = (Element("font"), Element("patternFill"), Element("alignment"), Element("border"), Element("protection"));
        XElement? gradient = null;
        int? place = null;
        string? code = null;
        var fonts = new SortedDictionary<int, XElement>();
        record.Skip(2);
        for (var count = record.U16(); count > 0 && record.Remaining >= 4; count--)
        {
            var start = record.Position;
            var (type, size) = (record.U16(), record.U16());
            if (size < 4 || size > record.Length - start)
                break;
            bool On() => record.U8() != 0;
            void Edge(string name)
            {
                var color = PropertyColor(record);
                var style = record.U16();
                // No line across the cell says nothing.
                if (style == 0 && name == "diagonal")
                    return;
                border.Add(style == 0 ? Element(name) : With(Element(name, ("style", Named(BorderStyles, style))), Color("color", color)));
            }
            // The elements of a font in the order Excel has them in a differential format.
            void Font(int order, string name, object? value = null) => fonts[order] = Element(name, ("val", value));
            void Flag(int order, string name) => Font(order, name, On() ? null : false);
            switch (type)
            {
                case 0x00:
                    fill.SetAttributeValue("patternType", Named(Patterns, record.U8()));
                    break;
                case 0x01 or 0x02:
                    fill.Add(Color(type == 1 ? "fgColor" : "bgColor", PropertyColor(record)));
                    break;
                case 0x03:
                    var path = record.U32() == 1;
                    double[] places = [record.F64(), record.F64(), record.F64(), record.F64(), record.F64()];
                    gradient = Element("gradientFill", ("type", path ? "path" : null), ("degree", Some(places[0])), ("left", Some(places[1])), ("right", Some(places[2])), ("top", Some(places[3])), ("bottom", Some(places[4])));
                    static object? Some(double value) => value == 0 || !double.IsFinite(value) ? null : value;
                    break;
                case 0x04:
                    record.Skip(2);
                    var position = record.F64();
                    gradient?.Add(With(Element("stop", ("position", position)), Color("color", PropertyColor(record))));
                    break;
                case 0x05:
                    if (Color("color", PropertyColor(record)) is { } ink)
                        fonts[11] = ink;
                    break;
                case 0x06:
                    Edge("top");
                    break;
                case 0x07:
                    Edge("bottom");
                    break;
                case 0x08:
                    Edge("left");
                    break;
                case 0x09:
                    Edge("right");
                    break;
                case 0x0A:
                    Edge("diagonal");
                    break;
                case 0x0B:
                    Edge("vertical");
                    break;
                case 0x0C:
                    Edge("horizontal");
                    break;
                case 0x0D or 0x0E:
                    border.SetAttributeValue(type == 0x0D ? "diagonalUp" : "diagonalDown", Said(On()));
                    break;
                case 0x0F:
                    alignment.SetAttributeValue("horizontal", Named(Across, record.U8()));
                    break;
                case 0x10:
                    alignment.SetAttributeValue("vertical", Named(Down, record.U8()));
                    break;
                case 0x11:
                    alignment.SetAttributeValue("textRotation", record.U8());
                    break;
                case 0x12:
                    alignment.SetAttributeValue("indent", record.U16());
                    break;
                case 0x13:
                    alignment.SetAttributeValue("readingOrder", record.U8());
                    break;
                case 0x14:
                    alignment.SetAttributeValue("wrapText", Said(On()));
                    break;
                case 0x15:
                    alignment.SetAttributeValue("justifyLastLine", Said(On()));
                    break;
                case 0x16:
                    alignment.SetAttributeValue("shrinkToFit", Said(On()));
                    break;
                case 0x18:
                    Font(12, "name", record.Chars(record.U16(), true));
                    break;
                case 0x19:
                    Font(0, "b", record.U16() >= 600 ? null : false);
                    break;
                case 0x1A:
                    Font(8, "u", record.U16() switch { 0 => "none", 2 => "double", 0x21 => "singleAccounting", 0x22 => "doubleAccounting", _ => null });
                    break;
                case 0x1B:
                    Font(9, "vertAlign", record.U16() switch { 1 => "superscript", 2 => "subscript", _ => "baseline" });
                    break;
                case 0x1C:
                    Flag(1, "i");
                    break;
                case 0x1D:
                    Flag(2, "strike");
                    break;
                case 0x1E:
                    Flag(5, "outline");
                    break;
                case 0x1F:
                    Flag(6, "shadow");
                    break;
                case 0x20:
                    Flag(3, "condense");
                    break;
                case 0x21:
                    Flag(4, "extend");
                    break;
                case 0x22:
                    Font(14, "charset", record.U8());
                    break;
                case 0x23:
                    Font(13, "family", record.U8());
                    break;
                case 0x24:
                    Font(10, "sz", record.I32() / 20.0);
                    break;
                case 0x25:
                    Font(15, "scheme", record.U8() switch { 1 => "major", 2 => "minor", _ => "none" });
                    break;
                case 0x26:
                    code = record.Chars(record.U16(), true);
                    break;
                case 0x29:
                    place = record.U16();
                    break;
                case 0x2A:
                    alignment.SetAttributeValue("relativeIndent", Said(record.I16()));
                    break;
                case 0x2B:
                    protection.SetAttributeValue("locked", Said(On()));
                    break;
                case 0x2C:
                    protection.SetAttributeValue("hidden", Said(On()));
                    break;
            }
            record.Position = start + size;
        }
        foreach (var part in fonts.Values)
            font.Add(part);
        var format = Element("dxf");
        if (font.HasElements)
            format.Add(font);
        if (code == null && place is { } known && Culture.EnUS.Words.BuiltIn.TryGetValue(FormatPlaces.Number(known), out var builtIn))
            code = builtIn;
        if (code != null)
            format.Add(Element("numFmt", ("numFmtId", place is < FormatPlaces.Own ? place : 164 + Math.Max(0, (place ?? 0) - FormatPlaces.Own)), ("formatCode", code)));
        if (gradient != null || fill.HasElements || fill.HasAttributes)
            format.Add(new XElement(Main + "fill", gradient ?? Sorted(fill, ["fgColor", "bgColor"])));
        if (alignment.HasAttributes)
            format.Add(alignment);
        if (border.HasElements || border.HasAttributes)
            format.Add(Sorted(border, ["left", "right", "top", "bottom", "diagonal", "vertical", "horizontal"]));
        if (protection.HasAttributes)
            format.Add(protection);
        return format;
    }

    static XElement Sorted(XElement element, string[] order)
    {
        element.ReplaceNodes(element.Elements().OrderBy(e => Array.IndexOf(order, e.Name.LocalName)).ToList());
        return element;
    }

    // ------------------------------------------------------------------------------------------------------------
    // The structure of Excel 97 with the properties of later versions

    /// <summary>
    /// A differential format as the bytes of tables, filters and pivot tables hold it ([MS-XLS] 2.5.99 DXFN12 and like it): the
    /// structure of Excel 97 and what later versions add to it; null for one that sets nothing.
    /// </summary>
    static XElement? Format(ReadOnlySpan<byte> data)
    {
        if (data.Length < 6)
            return null;
        var length = Dxfn.Length(data);
        var (colors, gradient, scheme) = (new Dictionary<int, XlsColor>(), (XlsGradient?)null, 0);
        if (data.Length - length >= 8)
        {
            var record = BiffRecord.Over(data[length..].ToArray());
            record.Skip(6);
            for (var count = record.U16(); count > 0 && record.Remaining >= 4; count--)
            {
                var start = record.Position;
                var (type, size) = (record.U16(), record.U16());
                if (size < 4 || size > record.Length - start)
                    break;
                switch (type)
                {
                    case 4 or 5 or >= 7 and <= 11 or 13 when size >= 20:
                        colors[type] = FullColor(record);
                        break;
                    case 6 when size >= 52:
                        gradient = Gradient(record);
                        break;
                    case 14 when size >= 5:
                        scheme = record.U8();
                        break;
                }
                record.Position = start + size;
            }
        }
        var format = Parsed(Dxfn.Markup(data[..length].ToArray(), null!, null, colors, gradient, scheme));
        if ((data[4] & 4) == 0)
            format.Element(Main + "border")?.SetAttributeValue("outline", 0);
        return format.HasElements ? format : null;
    }

    /// <summary>Markup without its namespace as elements of the format.</summary>
    static XElement Parsed(string markup)
    {
        var element = XElement.Parse(markup, LoadOptions.PreserveWhitespace);
        foreach (var part in element.DescendantsAndSelf())
            part.Name = Main + part.Name.LocalName;
        return element;
    }

    /// <summary>A color in full ([MS-XLS] 2.5.155 FullColorExt): its kind, tint and value.</summary>
    static XlsColor FullColor(BiffRecord record)
    {
        var (kind, tint, value) = (record.U16(), record.I16() / 32767.0, record.U32());
        record.Skip(8);
        return new XlsColor(kind, kind == XlsColor.Rgb ? Swapped(value) : value, tint);
    }

    static uint Swapped(uint value) => (value & 0xFF) << 16 | value & 0xFF00 | value >> 16 & 0xFF;

    /// <summary>A gradient ([MS-XLS] 2.5.284 XFExtGradient).</summary>
    static XlsGradient Gradient(BiffRecord record)
    {
        var gradient = new XlsGradient { Path = record.U32() == 1, Degree = record.F64(), Left = record.F64(), Right = record.F64(), Top = record.F64(), Bottom = record.F64() };
        for (var count = Math.Min(record.U32(), 256); count > 0 && record.Remaining >= 22; count--)
        {
            var (kind, value, position, tint) = (record.U16(), record.U32(), record.F64(), record.F64());
            gradient.Stops.Add((position, new XlsColor(kind, kind == XlsColor.Rgb ? Swapped(value) : value, tint)));
        }
        return gradient;
    }
}
