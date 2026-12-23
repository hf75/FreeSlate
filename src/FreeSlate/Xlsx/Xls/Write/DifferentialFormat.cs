using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// A differential format (dxf) as the bytes conditional formats, filters and tables of a BIFF8 file hold it: the
/// structure of Excel 97 ([MS-XLS] 2.5.95 DXFN), which says of every property whether it is set and has colors of the
/// palette only, and what it cannot say in the properties of later versions behind it (2.5.99 DXFN12: XFExtNoFRT).
/// </summary>
sealed class DifferentialFormat
{
    /// <summary>The structure of Excel 97.</summary>
    public byte[] Plain { get; }

    /// <summary>The properties of later versions; empty for none.</summary>
    readonly byte[] later = [];
    readonly int count;

    static XElement? Child(XElement? parent, string name) => parent?.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    static string? Value(XElement? element) => (string?)element?.Attribute("val");

    static bool On(XElement element) => Value(element) is not ("0" or "false" or "off");

    static bool True(string text) => text is "1" or "true";

    static int Whole(string? text) => int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : 0;

    static double Number(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : 0;

    /// <param name="format">The dxf element; null for a format that sets nothing.</param>
    /// <param name="styles">The formats of the file, for the palette.</param>
    public DifferentialFormat(XElement? format, StyleTable styles)
    {
        (HasAny, HasNumber) = (format != null, Child(format, "numFmt") != null);
        // One bit for each property that is not set; what a block of bytes below has clears its own.
        var unset = 0x803F_FFFFu;
        var kind = 0x8002;
        var blocks = new BiffWriter();
        var full = new SortedDictionary<int, byte[]>();
        void Exact(int type, StyleColor? color)
        {
            if (color is not { Kind: ColorKind.Rgb or ColorKind.Theme } exact)
                return;
            var output = new BiffWriter();
            StyleTable.FullColor(output, exact);
            full[type] = output.ToArray();
        }

        if (Child(format, "numFmt") is { } number)
        {
            unset = unset & ~(1u << 19) | 1u << 25;
            var code = (string?)number.Attribute("formatCode") ?? "";
            // The code decides, not the number beside it (measured: 0.000 numbered 19 stays 0.000). What is a built-in format of
            // the program's own language Excel names by its place, too, here dates keep the look the workbook gives them.
            if (StyleTable.Common(code) is { } common)
                blocks.U8(0).U8(FormatPlaces.Place(common));
            else
            {
                kind |= 1;
                code = code.Length > 255 ? code[..255] : code;
                var text = new BiffWriter().Text(code);
                blocks.U16(text.Length + 2).Bytes(text.Written);
            }
        }
        if (Child(format, "font") is { } font)
        {
            unset |= 1u << 26;
            Font(blocks, font, styles);
            Exact(13, Stylesheet.ReadColor(Child(font, "color")));
            if (Value(Child(font, "scheme")) is ("major" or "minor") and { } scheme)
                full[14] = [(byte)(scheme == "major" ? 1 : 2)];
        }
        if (Child(format, "alignment") is { } alignment)
        {
            unset |= 1u << 27;
            string? Of(string name, int bit)
            {
                var text = (string?)alignment.Attribute(name);
                if (text != null)
                    unset &= ~(1u << bit);
                return text;
            }
            var across = Of("horizontal", 0) is { } horizontal && Enum.TryParse<HorizontalAlignment>(horizontal, true, out var a) ? (int)a : 0;
            var down = Of("vertical", 1) is { } vertical ? Enum.TryParse<VerticalAlignment>(vertical, true, out var v) ? (int)v : 2 : 0;
            var wrap = Of("wrapText", 2) is { } w && True(w);
            var rotation = Whole(Of("textRotation", 3));
            var last = Of("justifyLastLine", 4) is { } j && True(j);
            var indent = Whole(Of("indent", 5));
            var relative = (string?)alignment.Attribute("relativeIndent") is { } r ? Math.Clamp(Whole(r), -15, 15) : 255;
            if (relative != 255)
                unset &= ~(1u << 5);
            var shrink = Of("shrinkToFit", 6) is { } s && True(s);
            var order = Whole(Of("readingOrder", 31));
            blocks.U8(across | (wrap ? 8 : 0) | down << 4 | (last ? 0x80 : 0)).U8(Math.Clamp(rotation, 0, 255));
            blocks.U8(Math.Clamp(indent, 0, 15) | (shrink ? 0x10 : 0) | (order & 3) << 6).U8(0).I32(relative);
        }
        if (Child(format, "border") is { } border && border.HasElements)
        {
            unset |= 1u << 28;
            Edges(blocks, border, styles, ref unset, Exact);
        }
        if (Child(format, "fill") is { } fill)
        {
            unset |= 1u << 29;
            if (Child(fill, "gradientFill") is { } gradient)
            {
                // What cannot show a gradient shows its first color.
                unset &= ~(1u << 16 | 1u << 17 | 1u << 18);
                var stops = gradient.Elements().Where(e => e.Name.LocalName == "stop").Take(256).Select(s => (Place: Number((string?)s.Attribute("position")), Color: Stylesheet.ReadColor(Child(s, "color")) ?? StyleColor.Automatic)).ToList();
                blocks.U16(1 << 10).U16(64 | (stops.Count > 0 ? styles.Near(stops[0].Color) : 65) << 7);
                full[6] = StyleTable.Gradient((string?)gradient.Attribute("type") == "path", Number((string?)gradient.Attribute("degree")), Number((string?)gradient.Attribute("left")),
                    Number((string?)gradient.Attribute("right")), Number((string?)gradient.Attribute("top")), Number((string?)gradient.Attribute("bottom")), stops);
            }
            else
            {
                var pattern = Child(fill, "patternFill");
                var (ink, ground) = (Stylesheet.ReadColor(Child(pattern, "fgColor")), Stylesheet.ReadColor(Child(pattern, "bgColor")));
                var fls = 0;
                if ((string?)pattern?.Attribute("patternType") is { } type)
                {
                    unset &= ~(1u << 16);
                    fls = Enum.TryParse<FillPattern>(type, true, out var known) ? (int)known : 0;
                }
                if (ink != null)
                    unset &= ~(1u << 17);
                if (ground != null)
                    unset &= ~(1u << 18);
                blocks.U16(fls << 10).U16((ink is { } i ? styles.Near(i) : 64) | (ground is { } g ? styles.Near(g) : 65) << 7);
                Exact(4, ink);
                Exact(5, ground);
            }
        }
        if (Child(format, "protection") is { } protection)
        {
            unset |= 1u << 30;
            var (locked, hidden) = ((string?)protection.Attribute("locked"), (string?)protection.Attribute("hidden"));
            if (locked != null)
                unset &= ~(1u << 8);
            if (hidden != null)
                unset &= ~(1u << 9);
            blocks.U16((locked == null || True(locked) ? 1 : 0) | (hidden != null && True(hidden) ? 2 : 0));
        }
        // No format at all is one without a word, of which Excel writes nothing but zeros.
        Plain = HasAny ? new BiffWriter().U32(unset).U16(kind).Bytes(blocks.Written).ToArray() : new byte[6];
        var properties = new BiffWriter();
        foreach (var (type, bytes) in full)
            properties.U16(type).U16(4 + bytes.Length).Bytes(bytes);
        (later, count) = (properties.ToArray(), full.Count);
    }

    /// <summary>Whether later versions read more than the structure of Excel 97 says.</summary>
    public bool HasMore => count > 0;

    /// <summary>Whether there is a format at all: a rule can be there only to end the others.</summary>
    public bool HasAny { get; }

    /// <summary>Whether it sets how numbers are shown, which conditional formats could not before Excel 2007.</summary>
    public bool HasNumber { get; }

    /// <summary>What the font sets ([MS-XLS] 2.5.93 DXFFntD): 118 bytes with a mark for everything it leaves as it is.</summary>
    static void Font(BiffWriter output, XElement font, StyleTable styles)
    {
        var begins = output.Length;
        var name = Value(Child(font, "name")) ?? "";
        name = name.Length > 31 ? name[..31] : name;
        output.U8(name.Length);
        if (name.Length > 0)
            output.U8(1).Characters(name, true);
        output.Zeros(64 - (output.Length - begins));
        var (bold, italic, strike, underline, script) = (Child(font, "b"), Child(font, "i"), Child(font, "strike"), Child(font, "u"), Child(font, "vertAlign"));
        output.I32(Value(Child(font, "sz")) is { } size ? Math.Clamp((int)Math.Round(Number(size) * 20), 20, 8191) : -1);
        output.U32((italic != null && On(italic) ? 2u : 0) | (strike != null && On(strike) ? 0x80u : 0));
        output.U16(bold == null ? 0xFFFF : On(bold) ? 700 : 400);
        output.U16(script == null ? 0xFFFF : Value(script) switch { "superscript" => 1, "subscript" => 2, _ => 0 });
        output.U8(underline == null ? 0xFF : Value(underline) switch { "none" => 0, "double" => 2, "singleAccounting" => 0x21, "doubleAccounting" => 0x22, _ => 1 });
        output.U8(Whole(Value(Child(font, "family")))).U8(Whole(Value(Child(font, "charset")))).U8(0);
        output.I32(Stylesheet.ReadColor(Child(font, "color")) is { } color ? color.Kind == ColorKind.Automatic ? 0x7FFF : styles.Near(color) : -1).U32(0);
        // Bold and underlined stand among the marks of the style, too.
        output.U32(0xFFFFFFFF & ~((bold != null ? 1u : 0) | (italic != null ? 2u : 0) | (underline != null ? 4u : 0) | (strike != null ? 0x80u : 0)));
        output.I32(script == null ? 1 : 0).I32(underline == null ? 1 : 0).I32(bold == null ? 1 : 0).I32(1).I32(0).I32(0).U16(1);
    }

    static void Edges(BiffWriter output, XElement border, StyleTable styles, ref uint unset, Action<int, StyleColor?> exact)
    {
        var (lines, inks) = (new int[5], new int[5]);
        string[] names = ["left", "right", "top", "bottom", "diagonal"];
        // The number each edge's color has among the properties of later versions.
        int[] types = [9, 10, 7, 8, 11];
        for (var i = 0; i < names.Length; i++)
        {
            if ((Child(border, names[i]) ?? (i < 2 ? Child(border, i == 0 ? "start" : "end") : null)) is not { } edge)
                continue;
            if (i < 4)
                unset &= ~(1u << 10 + i);
            var style = Enum.TryParse<BorderStyle>((string?)edge.Attribute("style"), true, out var known) ? (int)known : 0;
            var color = Stylesheet.ReadColor(Child(edge, "color"));
            (lines[i], inks[i]) = (style, i == 4 && style == 0 ? 0 : color is { } set ? styles.Near(set) : 64);
            if (style != 0)
                exact(types[i], color);
        }
        for (var i = 0; i < 4; i++)
        {
            if ((unset & 1u << 10 + i) != 0)
                inks[i] = 0;
        }
        // Whether the diagonals are drawn: a format that says either says both.
        var (up, down) = ((string?)border.Attribute("diagonalUp"), (string?)border.Attribute("diagonalDown"));
        if (down != null)
            unset &= ~(1u << 14);
        if (up != null)
            unset &= ~(1u << 15);
        output.U32((uint)(lines[0] | lines[1] << 4 | lines[2] << 8 | lines[3] << 12 | inks[0] << 16) | (uint)inks[1] << 23
            | (down != null && True(down) ? 1u << 30 : 0) | (up != null && True(up) ? 1u << 31 : 0));
        output.U32((uint)(inks[2] | inks[3] << 7 | inks[4] << 14 | lines[4] << 21));
    }

    /// <summary>
    /// Both together, with their length before them ([MS-XLS] 2.5.99 DXFN12); zero as the length and two bytes of nothing
    /// for a format that sets nothing.
    /// </summary>
    public void Write(BiffWriter output, bool counted = true)
    {
        if (counted)
            output.I32(Plain.Length + (count > 0 ? 8 + later.Length : 0));
        output.Bytes(Plain);
        if (count > 0)
            output.U16(0).U16(0xFFFF).U16(0).U16(count).Bytes(later);
    }

    /// <summary>What stands for no format where one could be.</summary>
    public static void None(BiffWriter output) => output.I32(0).U16(0);
}
