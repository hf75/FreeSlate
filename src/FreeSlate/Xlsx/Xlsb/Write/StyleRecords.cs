using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The styles of a workbook as the records of a binary one ([MS-XLSB] 2.1.7.50), in the form Excel writes them. The runs
/// of rich text name their fonts among those of the styles, so that the part is written after all texts.
/// </summary>
sealed class StyleRecords
{
    readonly XElement root;
    readonly ExchangeContext context;

    /// <summary>The fonts' records: those of the styles in their places, then those only texts use.</summary>
    readonly List<byte[]> fonts = [];
    readonly Dictionary<string, int> places = new(StringComparer.Ordinal);
    readonly RecordWriter scratch = new(256);

    /// <summary>The number formats of the workbook by their numbers; of two with one number the last counts, and one without a code is none (measured).</summary>
    readonly Dictionary<int, string> formats = [];

    public StyleRecords(XElement? root, ExchangeContext context)
    {
        (this.root, this.context) = (root ?? new XElement("styleSheet"), context);
        foreach (var format in Items("numFmts", "numFmt"))
            formats[Whole(format, "numFmtId") & 0xFFFF] = XString.Decode(Text(format, "formatCode") ?? "");
        foreach (var font in Items("fonts", "font"))
            Add(Font(font, context.Styles is { } styles && fonts.Count < styles.Fonts.Count ? styles.Fonts[fonts.Count] : null));
        if (fonts.Count == 0)
            Add(Font(new XElement("font"), (CellFont?)null));
    }

    static XElement? Child(XElement? element, string name) => element == null ? null : Exchange.Children(element).FirstOrDefault(e => e.Name.LocalName == name);

    static List<XElement> Items(XElement? list, string item) => list == null ? [] : [.. Exchange.Children(list).Where(e => e.Name.LocalName == item)];

    List<XElement> Items(string list, string item) => Items(Child(root, list), item);

    static string? Text(XElement? element, string attribute) => (string?)element?.Attribute(attribute);

    static double? Number(XElement? element, string attribute) =>
        double.TryParse(Text(element, attribute), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? value : null;

    static int Whole(XElement? element, string attribute, int otherwise = 0) =>
        Number(element, attribute) is { } value ? (int)Math.Clamp(value, int.MinValue, int.MaxValue) : otherwise;

    /// <summary>A property that is on by its presence alone and off with val="0"; null where it is missing.</summary>
    static bool? On(XElement? element) => element == null ? null : Text(element, "val") is not { } text || Exchange.Truth(text);

    static bool Flag(XElement? element, string attribute, bool otherwise = false) => Text(element, attribute) is { } text ? Exchange.Truth(text) : otherwise;

    // ----------------------------------------------------------------------------------------------------------------
    // Fonts

    int Add(byte[] font)
    {
        fonts.Add(font);
        places.TryAdd(Convert.ToBase64String(font), fonts.Count - 1);
        return fonts.Count - 1;
    }

    /// <summary>The place of a run's font among the fonts; what its properties leave out is the cell's.</summary>
    /// <param name="properties">The run's properties (rPr); null for a run in the cell's font.</param>
    /// <param name="cell">The format of the cell the text stands in.</param>
    public int Font(XElement? properties, CellFormat cell)
    {
        if (properties == null)
            return Math.Clamp(cell.FontId, 0, fonts.Count - 1);
        var font = Font(properties, cell.Font);
        return places.TryGetValue(Convert.ToBase64String(font), out var place) ? place : Add(font);
    }

    internal static int UnderlineNumber(string? text) => text switch
    {
        null or "single" => 1,
        "double" => 2,
        "singleAccounting" => 0x21,
        "doubleAccounting" => 0x22,
        _ => 0,
    };

    /// <summary>The data of a font's record, from its element (font, or rPr of a run, which calls its name rFont).</summary>
    byte[] Font(XElement font, CellFont? otherwise)
    {
        var size = Number(Child(font, "sz"), "val") is > 0 and var points ? points : otherwise?.Size ?? 11;
        int Bit(string name, int bit) => On(Child(font, name)) == true ? bit : 0;
        scratch.Cut(0);
        scratch.U16((int)Math.Clamp(Math.Round(size * 20), 20, 8191))
            .U16(Bit("i", 2) | Bit("strike", 8) | Bit("outline", 0x10) | Bit("shadow", 0x20) | Bit("condense", 0x40) | Bit("extend", 0x80) | Bit("b", 1)
                | (Child(font, "u") is { } drawn && UnderlineNumber(Text(drawn, "val")) == 1 ? 4 : 0))
            .U16(On(Child(font, "b")) == true ? 700 : 400)
            .U16(Text(Child(font, "vertAlign"), "val") switch { "superscript" => 1, "subscript" => 2, _ => 0 })
            .U8(Child(font, "u") is { } line ? UnderlineNumber(Text(line, "val")) : 0)
            .U8(Whole(Child(font, "family"), "val") & 0xFF)
            .U8(Whole(Child(font, "charset"), "val") & 0xFF)
            .U8(0);
        // A run without a color is black, whatever the color of its cell.
        Exchange.PutColor(scratch, Child(font, "color"), context.Styles);
        scratch.U8(Text(Child(font, "scheme"), "val") switch { "major" => 1, "minor" => 2, _ => 0 });
        var name = Text(Child(font, "rFont") ?? Child(font, "name"), "val") is { Length: > 0 } written ? XString.Decode(written) : otherwise?.Name ?? "Calibri";
        scratch.Text(name.Length > 31 ? name[..31] : name);
        return scratch.ToArray();
    }

    // ----------------------------------------------------------------------------------------------------------------
    // The part

    readonly RecordWriter records = new(16384);

    public byte[] Write()
    {
        records.Empty(Brt.BeginStyleSheet);
        if (formats.Values.Count(code => code.Length > 0) is > 0 and var count)
        {
            records.Begin(Brt.BeginFmts).I32(count).End();
            foreach (var (id, code) in formats)
            {
                if (code.Length > 0)
                    records.Begin(Brt.Fmt).U16(id).Text(code).End();
            }
            records.Empty(Brt.EndFmts);
        }
        records.Begin(Brt.BeginFonts).I32(fonts.Count).End();
        foreach (var font in fonts)
            records.Begin(Brt.Font).Bytes(font).End();
        if (Exchange.Attribute(Child(root, "fonts") ?? root, "x14ac:knownFonts") is { } known && Exchange.Truth(known))
        {
            Shape.Alternate(records, 0xE02);
            records.Empty(Brt.KnownFonts);
            records.Empty(Brt.ACEnd);
        }
        records.Empty(Brt.EndFonts);
        List("fills", "fill", Brt.BeginFills, Brt.EndFills, Fill, new XElement("fill", new XElement("patternFill", new XAttribute("patternType", "none"))));
        List("borders", "border", Brt.BeginBorders, Brt.EndBorders, Border, new XElement("border"));
        List("cellStyleXfs", "xf", Brt.BeginCellStyleXFs, Brt.EndCellStyleXFs, format => Format(format, style: true), new XElement("xf"));
        List("cellXfs", "xf", Brt.BeginCellXFs, Brt.EndCellXFs, format => Format(format, style: false), new XElement("xf"));
        List("cellStyles", "cellStyle", Brt.BeginStyles, Brt.EndStyles, Style, new XElement("cellStyle", new XAttribute("name", "Normal"), new XAttribute("xfId", "0"), new XAttribute("builtinId", "0")));
        List("dxfs", "dxf", Brt.BeginDXFs, Brt.EndDXFs, dxf => Differential(records, dxf, context), null);
        TableStyles();
        Colors();
        Extensions();
        records.Empty(Brt.EndStyleSheet);
        return records.ToArray();
    }

    /// <summary>A list with its count before it; one that may not be empty has the given item then.</summary>
    void List(string list, string item, int begin, int end, Action<XElement> write, XElement? least)
    {
        var items = Items(list, item);
        if (items.Count == 0 && least != null)
            items.Add(least);
        records.Begin(begin).I32(items.Count).End();
        foreach (var one in items)
            write(one);
        records.Empty(end);
    }

    static int Place(string[] names, string? name, int otherwise) => name != null && Array.IndexOf(names, name) is >= 0 and var place ? place : otherwise;

    void Fill(XElement fill)
    {
        records.Begin(Brt.Fill);
        if (Child(fill, "gradientFill") is { } gradient)
        {
            records.I32(0x28);
            Exchange.PutColor(records, null, context.Styles, Exchange.NoColor);
            Exchange.PutColor(records, null, context.Styles, Exchange.NoColor);
            Gradient(records, gradient);
            var stops = Items(gradient, "stop");
            records.I32(stops.Count);
            foreach (var stop in stops)
            {
                Exchange.PutColor(records, Child(stop, "color"), context.Styles);
                records.F64(Number(stop, "position") ?? 0);
            }
        }
        else
        {
            var pattern = Child(fill, "patternFill");
            records.I32(Place(StylesPart.Patterns, Text(pattern, "patternType"), 0));
            Exchange.PutColor(records, Child(pattern, "fgColor"), context.Styles, 64);
            Exchange.PutColor(records, Child(pattern, "bgColor"), context.Styles, 65);
            records.Zeros(48);
        }
        records.End();
    }

    static void Gradient(RecordWriter records, XElement gradient) =>
        records.I32(Text(gradient, "type") == "path" ? 1 : 0).F64(Number(gradient, "degree") ?? 0).F64(Number(gradient, "left") ?? 0).F64(Number(gradient, "right") ?? 0)
            .F64(Number(gradient, "top") ?? 0).F64(Number(gradient, "bottom") ?? 0);

    void Border(XElement border)
    {
        records.Begin(Brt.Border).U8((Flag(border, "diagonalDown") ? 1 : 0) | (Flag(border, "diagonalUp") ? 2 : 0));
        Line(Child(border, "top"));
        Line(Child(border, "bottom"));
        Line(Child(border, "left") ?? Child(border, "start"));
        Line(Child(border, "right") ?? Child(border, "end"));
        Line(Child(border, "diagonal"));
        records.End();

        void Line(XElement? line)
        {
            records.U8(Place(StylesPart.BorderStyles, Text(line, "style"), 0)).U8(0);
            LineColor(records, Child(line, "color"), context);
        }
    }

    /// <summary>A line's color; for the automatic one Excel writes what it writes for none.</summary>
    static void LineColor(RecordWriter records, XElement? color, ExchangeContext context) =>
        Exchange.PutColor(records, color != null && Stylesheet.ReadColor(color) is { Kind: ColorKind.Automatic } ? null : color, context.Styles);

    /// <summary>The number of a number format: General for one without a code, and for a number of the workbook's own that has none (measured).</summary>
    int NumberFormat(int id) => formats.TryGetValue(id, out var code) ? code.Length > 0 ? id : 0 : id >= 164 ? 0 : id;

    static readonly string[] Applied = ["applyNumberFormat", "applyFont", "applyAlignment", "applyBorder", "applyFill", "applyProtection"];

    void Format(XElement format, bool style)
    {
        var alignment = Child(format, "alignment");
        var protection = Child(format, "protection");
        records.Begin(Brt.XF).U16(style ? 0xFFFF : Math.Max(0, Whole(format, "xfId"))).U16(NumberFormat(Whole(format, "numFmtId"))).U16(Math.Max(0, Whole(format, "fontId")))
            .U16(Math.Max(0, Whole(format, "fillId"))).U16(Math.Max(0, Whole(format, "borderId")))
            .U8(Whole(alignment, "textRotation") & 0xFF).U8(Math.Clamp(Whole(alignment, "indent"), 0, 250))
            .U16(Place(StylesPart.Horizontal, Text(alignment, "horizontal"), 0) | Place(StylesPart.Vertical, Text(alignment, "vertical"), 2) << 3
                | (Flag(alignment, "wrapText") ? 0x40 : 0) | (Flag(alignment, "justifyLastLine") ? 0x80 : 0) | (Flag(alignment, "shrinkToFit") ? 0x100 : 0)
                | (Whole(alignment, "readingOrder") & 3) << 10 | (Flag(protection, "locked", true) ? 0x1000 : 0) | (Flag(protection, "hidden") ? 0x2000 : 0)
                | (Flag(format, "pivotButton") ? 0x4000 : 0) | (Flag(format, "quotePrefix") ? 0x8000 : 0));
        // A cell's format names what it sets apart from its style; a style's what it leaves out.
        var apply = 0;
        for (var i = 0; i < Applied.Length; i++)
            apply |= Flag(format, Applied[i], style) != style ? 1 << i : 0;
        records.U16(apply).End();
        // The bag of properties that makes the cell a check box. The specification names the record only; its version and
        // length are measured. That the number stands behind the four bytes such records begin with is taken from the
        // others: Excel lists equal bags once, so that it is 0 in every file with check boxes.
        if (Items(Child(format, "extLst"), "ext").FirstOrDefault(e => string.Equals(Text(e, "uri"), CellControls.Uri, StringComparison.OrdinalIgnoreCase)) is { } extension
            && Whole(Child(extension, "xfComplement"), "i", -1) is >= 0 and var bag)
        {
            records.Begin(Brt.FRTBegin).I32(0x20042).End();
            records.Begin(Brt.XfComplementId).I32(0).I32(bag).End();
            records.Empty(Brt.FRTEnd);
        }
    }

    void Style(XElement style)
    {
        Shape.WriteMark(records, style, context, 0x1102, "xr:uid");
        var builtin = Text(style, "builtinId") != null;
        records.Begin(Brt.Style).I32(Whole(style, "xfId")).U16((builtin ? 1 : 0) | (Flag(style, "hidden") ? 2 : 0) | (Flag(style, "customBuiltin") ? 4 : 0))
            .U8(Whole(style, "builtinId") & 0xFF).U8(Whole(style, "iLevel") & 0xFF).Text(XString.Decode(Text(style, "name") ?? "")).End();
    }

    void TableStyles()
    {
        var list = Child(root, "tableStyles");
        var styles = Items(list, "tableStyle");
        // Where markup has no list, Excel takes these for new tables; where a binary one names none, none (measured).
        records.Begin(Brt.BeginTableStyles).I32(styles.Count).NullableText(list == null ? "TableStyleMedium2" : Name(list, "defaultTableStyle"))
            .NullableText(list == null ? "PivotStyleLight16" : Name(list, "defaultPivotStyle")).End();
        foreach (var style in styles)
        {
            Shape.WriteMark(records, style, context, 0x1101, "xr9:uid");
            var elements = Items(style, "tableStyleElement");
            // The style of a slicer is one of a table too; the count holds the parts listed with the slicers' styles as well.
            records.Begin(Brt.BeginTableStyle).U16((Flag(style, "pivot", true) ? 2 : 0) | (Flag(style, "table", true) ? 4 : 0)).I32(Math.Clamp(Whole(style, "count"), elements.Count, 64)).NullableText(Name(style, "name")).End();
            foreach (var element in elements)
            {
                records.Begin(Brt.TableStyleElement).I32(Place(StylesPart.TableElements, Text(element, "type"), 0)).I32(Whole(element, "size", 1))
                    .I32(Whole(element, "dxfId", -1)).End();
            }
            records.Empty(Brt.EndTableStyle);
        }
        records.Empty(Brt.EndTableStyles);
    }

    static string? Name(XElement? element, string attribute) => Text(element, attribute) is { } text ? XString.Decode(text) : null;

    void Colors()
    {
        if (Child(root, "colors") is not { } colors)
            return;
        records.Empty(Brt.BeginColorPalette);
        if (Items(Child(colors, "indexedColors"), "rgbColor") is { Count: > 0 } palette)
        {
            records.Empty(Brt.BeginIndexedColors);
            foreach (var color in palette)
            {
                uint.TryParse(Text(color, "rgb"), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var rgb);
                records.Begin(Brt.IndexedColor).U8((int)(rgb >> 16 & 0xFF)).U8((int)(rgb >> 8 & 0xFF)).U8((int)(rgb & 0xFF)).U8((int)(rgb >> 24)).End();
            }
            records.Empty(Brt.EndIndexedColors);
        }
        if (Items(Child(colors, "mruColors"), "color") is { Count: > 0 } used)
        {
            records.Empty(Brt.BeginMRUColors);
            foreach (var color in used)
            {
                records.Begin(Brt.MRUColor);
                Exchange.PutColor(records, color, context.Styles);
                records.End();
            }
            records.Empty(Brt.EndMRUColors);
        }
        records.Empty(Brt.EndColorPalette);
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Extensions

    XElement? Extension(string name)
    {
        foreach (var extension in Items("extLst", "ext"))
        {
            if (Child(extension, name) is { } found && found.Name.NamespaceName is { } space && (space == Exchange.Namespace("x14") || space == Exchange.Namespace("x15")))
                return found;
        }
        return null;
    }

    /// <summary>What newer versions of Excel added: the styles of slicers and timelines and the formats these use. Excel writes both lists of styles into every workbook, with the names of the default ones.</summary>
    void Extensions()
    {
        Formats("dxfs", "x14", 0xE02, Brt.BeginDXF14s, Brt.DXF14, Brt.EndDXF14s);
        records.Begin(Brt.FRTBegin).I32(0xE02).End();
        records.Empty(Brt.BeginStyleSheetExt14);
        Named("slicerStyles", "slicerStyle", "defaultSlicerStyle", "SlicerStyleLight1", StylesPart.SlicerElements, StylesPart.FirstSlicerElement, Brt.BeginSlicerStyles, Brt.EndSlicerStyles,
            Brt.BeginSlicerStyle, Brt.EndSlicerStyle, Brt.BeginSlicerStyleElements, Brt.EndSlicerStyleElements, Brt.SlicerStyleElement);
        records.Empty(Brt.EndStyleSheetExt14);
        records.Empty(Brt.FRTEnd);
        Formats("dxfs", "x15", 0xF03, Brt.BeginDXFs15, Brt.DXF15, Brt.EndDXFs15);
        records.Begin(Brt.FRTBegin).I32(0xF03).End();
        records.Empty(Brt.BeginTimelineStylesheetExt15);
        Named("timelineStyles", "timelineStyle", "defaultTimelineStyle", "TimeSlicerStyleLight1", StylesPart.TimelineElements, StylesPart.FirstTimelineElement, Brt.BeginTimelineStyles, Brt.EndTimelineStyles,
            Brt.BeginTimelineStyle, Brt.EndTimelineStyle, Brt.BeginTimelineStyleElements, Brt.EndTimelineStyleElements, Brt.TimelineStyleElement);
        records.Empty(Brt.EndTimelineStylesheetExt15);
        records.Empty(Brt.FRTEnd);
    }

    /// <summary>Formats of styles of slicers or timelines. They stand before these styles, for themselves (measured).</summary>
    void Formats(string name, string prefix, int version, int begin, int item, int end)
    {
        var list = Items("extLst", "ext").Select(e => Child(e, name)).FirstOrDefault(e => e?.Name.NamespaceName == Exchange.Namespace(prefix));
        var formats = Items(list, "dxf");
        if (formats.Count == 0)
            return;
        records.Begin(Brt.FRTBegin).I32(version).End();
        records.Begin(begin).I32(0).I32(formats.Count).End();
        foreach (var format in formats)
        {
            records.Begin(item).I32(0);
            Properties(records, format, context);
            records.End();
        }
        records.Empty(end);
        records.Empty(Brt.FRTEnd);
    }

    void Named(string list, string item, string standard, string otherwise, string[] parts, int first, int begin, int end, int beginStyle, int endStyle, int beginElements, int endElements, int element)
    {
        var found = Extension(list);
        records.Begin(begin).I32(0).Text(Name(found, standard) ?? otherwise).End();
        foreach (var style in Items(found, item))
        {
            records.Begin(beginStyle).I32(0).NullableText(Name(style, "name")).End();
            if (Child(style, item + "Elements") is { } elements)
            {
                records.Empty(beginElements);
                foreach (var one in Items(elements, item + "Element"))
                    records.Begin(element).I32(0).I32(first + Place(parts, Text(one, "type"), 0)).I32(Whole(one, "dxfId", -1)).End();
                records.Empty(endElements);
            }
            records.Empty(endStyle);
        }
        records.Empty(end);
    }

    // ----------------------------------------------------------------------------------------------------------------
    // The formats of rules and tables

    /// <summary>A differential format as a record of its own.</summary>
    public static void Differential(RecordWriter records, XElement dxf, ExchangeContext context)
    {
        records.Begin(Brt.DXF);
        Properties(records, dxf, context);
        records.End();
    }

    /// <summary>
    /// The properties a differential format sets, each with its number and size ([MS-XLSB] 2.5.164 XFProps), in the order
    /// Excel writes them: the fill, the font, the lines, the alignment, the number format, the protection. The bit before
    /// them says that the lines around the cells are meant for each cell, not for all of them together (outline="0").
    /// </summary>
    public static void Properties(RecordWriter records, XElement dxf, ExchangeContext context)
    {
        records.U16(Flag(Child(dxf, "border"), "outline", true) ? 0x8000 : 0).U16(0);
        var at = records.Count;
        records.U16(0);
        var count = 0;
        RecordWriter Property(int number, int size)
        {
            count++;
            return records.U16(number).U16(size + 4);
        }
        void Color(int number, XElement? color)
        {
            Property(number, 8);
            // The automatic color behind a pattern is white: "01 40 0000 FFFFFF 00".
            Exchange.PutColor(records, color, context.Styles, number == 2 ? 65 : Exchange.Automatic);
        }
        void Switch(int number, bool? on)
        {
            if (on is { } value)
                Property(number, 1).U8(value ? 1 : 0);
        }

        if (Child(dxf, "fill") is { } fill)
        {
            if (Child(fill, "gradientFill") is { } gradient)
            {
                Property(3, 44);
                Gradient(records, gradient);
                var place = 0;
                foreach (var stop in Items(gradient, "stop"))
                {
                    Property(4, 18).U16(place++).F64(Number(stop, "position") ?? 0);
                    Exchange.PutColor(records, Child(stop, "color"), context.Styles);
                }
            }
            else if (Child(fill, "patternFill") is { } pattern)
            {
                if (Text(pattern, "patternType") is { } type)
                    Property(0, 1).U8(Place(StylesPart.Patterns, type, 0));
                if (Child(pattern, "fgColor") is { } fore)
                    Color(1, fore);
                if (Child(pattern, "bgColor") is { } back)
                    Color(2, back);
            }
        }
        if (Child(dxf, "font") is { } font)
        {
            if (Child(font, "color") is { } color)
                Color(5, color);
            if (Name(Child(font, "name"), "val") is { } name)
                Characters(0x18, name);
            if (On(Child(font, "b")) is { } bold)
                Property(0x19, 2).U16(bold ? 700 : 400);
            if (Child(font, "u") is { } underline)
                Property(0x1A, 2).U16(UnderlineNumber(Text(underline, "val")));
            if (Child(font, "vertAlign") is { } script)
                Property(0x1B, 2).U16(Text(script, "val") switch { "superscript" => 1, "subscript" => 2, _ => 0 });
            Switch(0x1C, On(Child(font, "i")));
            Switch(0x1D, On(Child(font, "strike")));
            Switch(0x1E, On(Child(font, "outline")));
            Switch(0x1F, On(Child(font, "shadow")));
            Switch(0x20, On(Child(font, "condense")));
            Switch(0x21, On(Child(font, "extend")));
            if (Child(font, "charset") is { } charset)
                Property(0x22, 1).U8(Whole(charset, "val") & 0xFF);
            if (Child(font, "family") is { } family)
                Property(0x23, 1).U8(Whole(family, "val") & 0xFF);
            if (Number(Child(font, "sz"), "val") is { } size)
                Property(0x24, 4).I32((int)Math.Clamp(Math.Round(size * 20), 0, 8191));
            if (Child(font, "scheme") is { } scheme)
                Property(0x25, 1).U8(Text(scheme, "val") switch { "major" => 1, "minor" => 2, _ => 0 });
        }
        if (Child(dxf, "border") is { } border)
        {
            Line(6, "top");
            Line(7, "bottom");
            Line(8, "left");
            Line(9, "right");
            Line(0x0A, "diagonal");
            Line(0x0B, "vertical");
            Line(0x0C, "horizontal");
            Switch(0x0E, Text(border, "diagonalDown") is { } down ? Exchange.Truth(down) : null);
            Switch(0x0D, Text(border, "diagonalUp") is { } up ? Exchange.Truth(up) : null);

            void Line(int number, string name)
            {
                var line = Child(border, name) ?? (name == "left" ? Child(border, "start") : name == "right" ? Child(border, "end") : null);
                // Markup leaves out diagonal lines that go neither up nor down; the record has them as none.
                if (line == null && !(name == "diagonal" && (Text(border, "diagonalUp") ?? Text(border, "diagonalDown")) != null))
                    return;
                Property(number, 10);
                if (line == null)
                    records.U8(1).Zeros(7);
                else
                    LineColor(records, Child(line, "color"), context);
                records.U16(Place(StylesPart.BorderStyles, Text(line, "style"), 0));
            }
        }
        if (Child(dxf, "alignment") is { } alignment)
        {
            if (Text(alignment, "horizontal") is { } horizontal)
                Property(0x0F, 1).U8(Place(StylesPart.Horizontal, horizontal, 0));
            if (Text(alignment, "vertical") is { } vertical)
                Property(0x10, 1).U8(Place(StylesPart.Vertical, vertical, 2));
            if (Text(alignment, "textRotation") != null)
                Property(0x11, 1).U8(Whole(alignment, "textRotation") & 0xFF);
            if (Text(alignment, "indent") != null)
                Property(0x12, 2).U16(Whole(alignment, "indent") & 0xFFFF);
            if (Text(alignment, "relativeIndent") != null)
                Property(0x2A, 2).U16(Whole(alignment, "relativeIndent") & 0xFFFF);
            if (Text(alignment, "readingOrder") != null)
                Property(0x13, 1).U8(Whole(alignment, "readingOrder") & 0xFF);
            Switch(0x14, Truth(alignment, "wrapText"));
            Switch(0x15, Truth(alignment, "justifyLastLine"));
            Switch(0x16, Truth(alignment, "shrinkToFit"));
        }
        if (Child(dxf, "numFmt") is { } format)
        {
            Property(0x29, 2).U16(Whole(format, "numFmtId"));
            if (Name(format, "formatCode") is { } code)
                Characters(0x26, code);
        }
        if (Child(dxf, "protection") is { } protection)
        {
            Switch(0x2B, Truth(protection, "locked"));
            Switch(0x2C, Truth(protection, "hidden"));
        }
        records.Set16(at, count);

        void Characters(int number, string text) =>
            Property(number, 2 + 2 * text.Length).U16(text.Length).Characters(text);

        static bool? Truth(XElement element, string attribute) => Text(element, attribute) is { } text ? Exchange.Truth(text) : null;
    }
}
