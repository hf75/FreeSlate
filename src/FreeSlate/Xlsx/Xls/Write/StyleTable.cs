using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The formats of a workbook as the records of a BIFF8 file: fonts, number formats, the formats of cells and styles (XF)
/// with what they cannot say in the records of Excel 2007 beside them (XFExt: colors by red, green and blue and of the
/// theme, the theme's fonts, gradients, deep indents), the named styles, differential formats and table styles, and the
/// palette. Programs before Excel 2007 show the nearest colors of the palette, later ones the colors themselves.
/// </summary>
sealed partial class StyleTable
{
    /// <summary>The formats a file must have: the Normal style's, those of the fourteen outline styles, and the format of cells that have none.</summary>
    const int Fixed = 16;

    /// <summary>The place of the format of cells that have none.</summary>
    public const int Default = 15;

    /// <summary>A format names its style with twelve bits, all of them set in a style's own.</summary>
    const int NoParent = 0xFFF;

    /// <summary>The cell formats a file can number.</summary>
    const int MostFormats = 65_000;

    readonly Stylesheet styles;
    readonly XElement? part;
    readonly NearestColor nearest;

    readonly List<byte[]> fonts = [];
    readonly Dictionary<string, int> fontPlaces = [];
    readonly Dictionary<CellFont, int> knownFonts = [];

    /// <summary>The number formats the file defines: their numbers and codes in the order they are written.</summary>
    readonly List<(int Id, string Code)> formats = [];
    readonly Dictionary<string, int> codes = [];

    readonly List<Xf> xfs = [];
    readonly int[] cells;
    readonly List<(NamedStyle Style, int Xf)> named = [];

    /// <summary>A format to be written: a style's own or one of cells.</summary>
    readonly record struct Xf(CellFormat Format, bool Style, int Parent);

    /// <param name="styles">The workbook's formats.</param>
    /// <param name="part">The root of the styles part as it would be saved; null where the workbook has none.</param>
    public StyleTable(Stylesheet styles, XElement? part)
    {
        (this.styles, this.part) = (styles, part);
        nearest = new NearestColor(styles.IndexedColors);
        foreach (var (id, code) in styles.NumberFormats.OrderBy(f => f.Key))
        {
            // The numbers of Excel's currency formats keep them; what else has a built-in number and another code gets one of its own.
            if (Common(code) is { } common)
                codes.TryAdd(code, common);
            else if (id is >= 5 and <= 8 or >= 37 and <= 44 or >= 164 and < 4096)
            {
                formats.Add((id, code));
                codes.TryAdd(code, id);
            }
        }

        var normal = styles.DefaultFont;
        // The first four fonts are the Normal style's, which programs take widths of columns from; a number of a font is
        // never four, so that those after them count from five.
        for (var i = 0; i < 4; i++)
            fonts.Add(FontRecord(normal));
        fontPlaces[FontKey(normal, fonts[0])] = 0;
        knownFonts[normal] = 0;

        var all = styles.NamedStyles;
        var own = all.FirstOrDefault(s => s is { BuiltinId: 0, Format: not null }) ?? all.FirstOrDefault(s => s.Format != null);
        var first = own?.Format ?? styles.NamedFormats.FirstOrDefault() ?? styles.CellFormat(0);
        var places = new Dictionary<int, int>();
        for (var i = 0; i < Fixed - 1; i++)
            xfs.Add(new Xf(first, true, NoParent));
        if (own != null)
        {
            named.Add((own, 0));
            places[own.FormatIndex] = 0;
        }
        foreach (var level in all.Where(s => s is { BuiltinId: 1 or 2, OutlineLevel: >= 0 and < 7, Format: not null }))
        {
            var place = (level.BuiltinId == 1 ? 1 : 8) + level.OutlineLevel;
            if (named.Exists(n => n.Xf == place))
                continue;
            xfs[place] = new Xf(level.Format!, true, NoParent);
            named.Add((level, place));
            places.TryAdd(level.FormatIndex, place);
        }
        // The format of plain cells has its place before the other styles' formats, which stand in the order of their names.
        xfs.Add(default);
        foreach (var style in all.OrderBy(s => s.Name, StringComparer.OrdinalIgnoreCase))
        {
            if (style.Format == null || named.Exists(n => ReferenceEquals(n.Style, style)) || style.BuiltinId is 1 or 2 || xfs.Count >= NoParent - 1)
                continue;
            places.TryAdd(style.FormatIndex, xfs.Count);
            named.Add((style, xfs.Count));
            xfs.Add(new Xf(style.Format, true, NoParent));
        }
        var formatsOfCells = styles.CellFormats;
        var made = new Dictionary<Parts, int>();
        cells = new int[Math.Max(1, formatsOfCells.Count)];
        for (var i = 0; i < cells.Length; i++)
        {
            var format = styles.CellFormat(i);
            var xf = new Xf(format, false, places.GetValueOrDefault(format.NamedFormatIndex));
            if (i == 0)
            {
                xfs[Default] = xf;
                made.Add(Of(xf), Default);
                cells[0] = Default;
            }
            else if (made.TryGetValue(Of(xf), out var same))
                cells[i] = same;
            else if (xfs.Count < MostFormats)
            {
                made.Add(Of(xf), cells[i] = xfs.Count);
                xfs.Add(xf);
            }
            else
                cells[i] = Default;
        }
        foreach (var xf in xfs)
        {
            Font(xf.Format.Font);
            NumberFormat(xf.Format.NumberFormatId);
        }
    }

    /// <summary>The number of the XF record of a cell format by its place among the workbook's cell formats.</summary>
    public int Cell(int style) => (uint)style < (uint)cells.Length ? cells[style] : Default;

    /// <summary>What makes a format of cells one of its own; Excel writes formats of the same parts once (measured), those with another entry for the same font apart.</summary>
    readonly record struct Parts(string Number, int FontId, CellFont Font, CellFill Fill, Styles.CellBorder Border, CellAlignment Alignment, CellProtection Protection, int Parent, int Used, bool Quoted, bool Button);

    Parts Of(in Xf xf)
    {
        var format = xf.Format;
        return new Parts(Number(format), format.FontId, format.Font, format.Fill, format.Border, format.Alignment, format.Protection, xf.Parent, Used(format), format.QuotePrefix, format.PivotButton);
    }

    /// <summary>A number format by its code, those all versions and languages have by their number.</summary>
    string Number(CellFormat format) => styles.NumberFormats.TryGetValue(format.NumberFormatId, out var code) && Common(code) is var common ? common is { } known ? "#" + known : code : "#" + format.NumberFormatId;

    /// <summary>
    /// The parts a format of cells calls its own: those that are not as its style has them, whatever the .xlsx says, and
    /// those it is to have and the style leaves out (as Excel writes them).
    /// </summary>
    int Used(CellFormat format)
    {
        var used = Applied(format);
        if ((uint)format.NamedFormatIndex >= (uint)styles.NamedFormats.Count)
            return used;
        var parent = styles.NamedFormats[format.NamedFormatIndex];
        return used & ~Applied(parent) | (Number(format) != Number(parent) ? 4 : 0) | (format.FontId != parent.FontId || !format.Font.Equals(parent.Font) ? 8 : 0) | (!format.Alignment.Equals(parent.Alignment) ? 0x10 : 0)
            | (!format.Border.Equals(parent.Border) ? 0x20 : 0) | (!format.Fill.Equals(parent.Fill) ? 0x40 : 0) | (!format.Protection.Equals(parent.Protection) ? 0x80 : 0);
    }

    /// <summary>The place of a named style among the file's; -1 for one it does not have.</summary>
    public int StyleIndex(string name) => named.FindIndex(n => string.Equals(n.Style.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>How many formats the file has, how many of those of cells have a gradient, and how many colors it asked for the palette has not.</summary>
    public int Count => xfs.Count;
    public int Gradients => xfs.Count(x => !x.Style && x.Format.Fill.Gradient != null);
    public int InexactColors => nearest.Inexact;

    /// <summary>The index, in the palette, of the color nearest to one of red, green and blue.</summary>
    public int Nearest(uint rgb) => nearest[rgb];

    // ------------------------------------------------------------------------------------------------------------
    // Fonts and number formats

    /// <summary>The number of a font, added where the file has none like it.</summary>
    public int Font(CellFont font)
    {
        if (knownFonts.TryGetValue(font, out var number))
            return number;
        var record = FontRecord(font);
        // Fonts that differ only in what their record cannot say, the exact color and the theme's font, are two: what a
        // format's extension says of its font holds for all formats with that font.
        var key = FontKey(font, record);
        if (!fontPlaces.TryGetValue(key, out var place))
        {
            place = fonts.Count;
            fonts.Add(record);
            fontPlaces[key] = place;
        }
        return knownFonts[font] = place < 4 ? place : place + 1;
    }

    static string FontKey(CellFont font, byte[] record) =>
        string.Create(CultureInfo.InvariantCulture, $"{Convert.ToHexString(record)} {(int)font.Scheme} {(int)(font.Color?.Kind ?? 0)} {font.Color?.Value} {font.Color?.Tint}");

    /// <summary>The color of a font by its number: of the palette's colors the nearest, 7FFF for that of the system's text.</summary>
    int FontColor(StyleColor? color) => color switch
    {
        { Kind: ColorKind.Rgb or ColorKind.Theme } exact => nearest[styles.Resolve(exact) ?? 0],
        { Kind: ColorKind.Indexed, Value: < 8 } basic => (int)basic.Value + 8,
        { Kind: ColorKind.Indexed, Value: < 64 or 81 } numbered => (int)numbered.Value,
        _ => 0x7FFF,
    };

    byte[] FontRecord(CellFont font)
    {
        var output = new BiffWriter();
        output.U16(Math.Clamp((int)Math.Round(font.Size * 20), 20, 8191));
        // Bold and underlined stand among the marks, too, as in the formats before.
        output.U16((font.Bold ? 1 : 0) | (font.Italic ? 2 : 0) | (font.Strike ? 8 : 0) | (font.Outline ? 0x10 : 0) | (font.Shadow ? 0x20 : 0) | (font.Condense ? 0x40 : 0) | (font.Extend ? 0x80 : 0)
            | (font.Underline == UnderlineStyle.Single ? 4 : 0));
        output.U16(FontColor(font.Color)).U16(font.Bold ? 700 : 400);
        output.U16(font.VerticalAlign switch { FontVerticalAlign.Superscript => 1, FontVerticalAlign.Subscript => 2, _ => 0 });
        output.U8(font.Underline switch { UnderlineStyle.Single => 1, UnderlineStyle.Double => 2, UnderlineStyle.SingleAccounting => 0x21, UnderlineStyle.DoubleAccounting => 0x22, _ => 0 });
        output.U8(Math.Clamp(font.Family, 0, 255)).U8(Math.Clamp(font.Charset, 0, 255)).U8(0);
        var name = font.Name.Length is 0 ? "Calibri" : font.Name.Length > 31 ? font.Name[..31] : font.Name;
        output.ShortText(name, wide: true);
        return output.ToArray();
    }

    /// <summary>The number of a code that has one in every version and language; a workbook may define it once more under a number of its own (LibreOffice does).</summary>
    public static int? Common(string code) => code switch
    {
        "0" => 1, "0.00" => 2, "#,##0" => 3, "#,##0.00" => 4, "0%" => 9, "0.00%" => 10, "0.00E+00" => 11, "# ?/?" or "#\\ ?/?" => 12, "# ??/??" or "#\\ ??/??" => 13,
        "h:mm AM/PM" or "h:mm\\ AM/PM" => 18, "h:mm:ss AM/PM" or "h:mm:ss\\ AM/PM" => 19, "mm:ss" => 45, "[h]:mm:ss" => 46, "mm:ss.0" => 47, "##0.0E+0" => 48, "@" => 49,
        _ => code.Length == 0 || code.Equals("General", StringComparison.OrdinalIgnoreCase) ? 0 : null,
    };

    /// <summary>The number a number format of the workbook has in the file, the format defined there where the number is none of Excel's own.</summary>
    public int NumberFormat(int id)
    {
        if (!styles.NumberFormats.TryGetValue(id, out var code))
            return id is >= 0 and < 164 ? id : 0;
        if (codes.TryGetValue(code, out var known) && (known == id || known < 164 && Common(code) == known || id is not (>= 5 and <= 8 or >= 37 and <= 44 or >= 164 and < 4096)))
            return known;
        if (id is >= 5 and <= 8 or >= 37 and <= 44 or >= 164 and < 4096)
            return id;
        var free = 164;
        var taken = formats.Select(f => f.Id).ToHashSet();
        while (taken.Contains(free))
            free++;
        formats.Add((free, code));
        codes[code] = free;
        return free;
    }

    /// <summary>The place of a number format in the list Excel keeps of them (<see cref="FormatPlaces"/>); that of the general one for a number that has none.</summary>
    public int FormatPlace(int id)
    {
        var own = id < 164 ? -1 : formats.Where(f => f.Id >= 164).ToList().FindIndex(f => f.Id == id);
        return own >= 0 ? FormatPlaces.Own + own : Math.Max(0, FormatPlaces.Place(id));
    }

    // ------------------------------------------------------------------------------------------------------------
    // Cell formats

    /// <summary>A tint in the steps files count it in, cut off as Excel does (0.4 as 13,106 of 32,767, 0.799981688894314 as 26,212).</summary>
    public static int Tint(double tint) => (int)(Math.Clamp(tint, -1, 1) * 32767);

    /// <summary>A color by its number: of the palette, or 64 and 65 for the system's text and ground.</summary>
    int Index(StyleColor? color, int none) => color switch
    {
        { Kind: ColorKind.Rgb or ColorKind.Theme } exact => styles.Resolve(exact) is { } rgb ? nearest[rgb] : none,
        { Kind: ColorKind.Indexed, Value: < 8 } basic => (int)basic.Value + 8,
        { Kind: ColorKind.Indexed, Value: <= 65 } numbered => (int)numbered.Value,
        { Kind: ColorKind.Indexed } => 64,
        _ => none,
    };

    /// <summary>The parts a format is said to have, one bit for each: number, font, alignment, border, fill and protection.</summary>
    static int Applied(CellFormat format) => (format.ApplyNumberFormat ? 4 : 0) | (format.ApplyFont ? 8 : 0) | (format.ApplyAlignment ? 0x10 : 0) | (format.ApplyBorder ? 0x20 : 0)
        | (format.ApplyFill ? 0x40 : 0) | (format.ApplyProtection ? 0x80 : 0);

    /// <summary>What the record of a format says ([MS-XLS] 2.4.353 XF).</summary>
    void Record(BiffWriter output, in Xf xf, bool extended)
    {
        var format = xf.Format;
        var (alignment, protection, border, fill) = (format.Alignment, format.Protection, format.Border, format.Fill);
        output.U16(Font(format.Font)).U16(NumberFormat(format.NumberFormatId));
        output.U16((protection.Locked ? 1 : 0) | (protection.Hidden ? 2 : 0) | (xf.Style ? 4 : 0) | (format.QuotePrefix ? 8 : 0) | xf.Parent << 4);
        output.U8((int)alignment.Horizontal | (alignment.WrapText ? 8 : 0) | (int)alignment.Vertical << 4 | (alignment.JustifyLastLine ? 0x80 : 0));
        output.U8(alignment.TextRotation is >= 0 and <= 180 or 255 ? alignment.TextRotation : 0);
        output.U8(Math.Clamp(alignment.Indent, 0, 15) | (alignment.ShrinkToFit ? 0x10 : 0) | (alignment.ReadingOrder & 3) << 6);
        // A style's format says which parts the style leaves out, a cell's which are its own.
        output.U8(xf.Style ? ~Applied(format) & 0xFC : Used(format));
        static int Line(BorderEdge edge) => (int)edge.Style & 0xF;
        var diagonal = border.DiagonalUp || border.DiagonalDown ? border.Diagonal : default;
        // Beside lines, the edges without one have the color of the system's text.
        var lines = border.Left.Style != BorderStyle.None || border.Right.Style != BorderStyle.None || border.Top.Style != BorderStyle.None || border.Bottom.Style != BorderStyle.None
            || diagonal.Style != BorderStyle.None;
        int Ink(BorderEdge edge) => edge.Style == BorderStyle.None ? lines ? 64 : 0 : Index(edge.Color, 64);
        output.U32((uint)(Line(border.Left) | Line(border.Right) << 4 | Line(border.Top) << 8 | Line(border.Bottom) << 12 | Ink(border.Left) << 16) | (uint)Ink(border.Right) << 23
            | (border.DiagonalDown ? 1u << 30 : 0) | (border.DiagonalUp ? 1u << 31 : 0));
        var (pattern, ink, ground) = ((int)fill.Pattern, Index(fill.Foreground, 64), Index(fill.Background, 65));
        if (fill.Gradient is { } gradient)
            // What cannot show a gradient shows its first color.
            (pattern, ink, ground) = (1, gradient.Stops.Count > 0 ? Index(gradient.Stops[0].Color, 64) : 64, 64);
        else if (fill.Pattern == FillPattern.None)
            (ink, ground) = (64, 65);
        output.U32((uint)(Ink(border.Top) | Ink(border.Bottom) << 7 | Ink(diagonal) << 14 | Line(diagonal) << 21) | (extended && !xf.Style ? 1u << 25 : 0) | (uint)pattern << 26);
        output.U16(ink | ground << 7 | (format.PivotButton ? 0x4000 : 0));
    }

    /// <summary>What the record of a format cannot say, as the properties of the one that goes with it ([MS-XLS] 2.4.355 XFExt); null where it says everything.</summary>
    byte[]? Extension(in Xf xf, out int count)
    {
        var format = xf.Format;
        var output = new BiffWriter();
        var number = 0;
        void Full(int type, StyleColor? color)
        {
            if (color is not { } exact || exact.Kind is not (ColorKind.Rgb or ColorKind.Theme) && (exact.Kind != ColorKind.Indexed || exact.Tint == 0))
                return;
            number++;
            output.U16(type).U16(20);
            FullColor(output, exact);
        }
        void Line(int type, BorderEdge edge)
        {
            if (edge.Style != BorderStyle.None)
                Full(type, edge.Color);
        }
        Full(13, format.Font.Color);
        if (format.Font.Scheme != FontScheme.None)
        {
            number++;
            output.U16(14).U16(5).U8((int)format.Font.Scheme);
        }
        if (format.Fill.Gradient is { } gradient)
        {
            number++;
            var bytes = Gradient(gradient.Path, gradient.Degree, gradient.Left, gradient.Right, gradient.Top, gradient.Bottom, [.. gradient.Stops.Take(256).Select(s => (s.Position, s.Color))]);
            output.U16(6).U16(4 + bytes.Length).Bytes(bytes);
        }
        else if (format.Fill.Pattern != FillPattern.None)
        {
            Full(4, format.Fill.Foreground);
            Full(5, format.Fill.Background);
        }
        Line(7, format.Border.Top);
        Line(8, format.Border.Bottom);
        Line(9, format.Border.Left);
        Line(10, format.Border.Right);
        if (format.Border.DiagonalUp || format.Border.DiagonalDown)
            Line(11, format.Border.Diagonal);
        if (format.Alignment.Indent > 15)
        {
            number++;
            output.U16(15).U16(6).U16(Math.Min(format.Alignment.Indent, 250));
        }
        count = number;
        return number == 0 ? null : output.ToArray();
    }

    /// <summary>A gradient as the extension of a format holds it ([MS-XLS] 2.5.294 XFExtGradient): how it runs, and its colors with their places.</summary>
    public static byte[] Gradient(bool path, double degree, double left, double right, double top, double bottom, List<(double Place, StyleColor Color)> stops)
    {
        var output = new BiffWriter();
        output.U32(path ? 1u : 0).F64(degree).F64(left).F64(right).F64(top).F64(bottom).I32(stops.Count);
        foreach (var (place, color) in stops)
        {
            var (kind, value) = Exact(color);
            output.U16(kind).U32(value).F64(place).F64(color.Tint);
        }
        return output.ToArray();
    }

    /// <summary>A color's kind and value in the records that give it exactly: an index, red, green and blue from the lowest byte on, or a number of the theme.</summary>
    static (int Kind, uint Value) Exact(StyleColor color) => color.Kind switch
    {
        ColorKind.Indexed => (1, color.Value),
        ColorKind.Rgb => (2, (color.Value & 0xFF) << 16 | color.Value & 0xFF00 | color.Value >> 16 & 0xFF | 0xFF000000),
        ColorKind.Theme => (3, color.Value),
        _ => (0, 0),
    };

    /// <summary>A color as the extension of a format holds it ([MS-XLS] 2.5.155 FullColorExt).</summary>
    public static void FullColor(BiffWriter output, StyleColor color)
    {
        var (kind, value) = Exact(color);
        output.U16(kind).U16(Tint(color.Tint)).U32(value).Zeros(8);
    }

    /// <summary>A color as the records of conditional formats, filters and tabs hold it ([MS-XLS] 2.5.21 CFColor).</summary>
    public static void LongColor(BiffWriter output, StyleColor color)
    {
        var (kind, value) = Exact(color);
        output.I32(kind).U32(value).F64(color.Tint);
    }

    /// <summary>The number, in the palette, of the color nearest to a color of a format.</summary>
    public int Near(StyleColor color) => Index(color, 64);

    /// <summary>The number, in the palette, a sheet's tab gets for its color.</summary>
    public int Tab(StyleColor color) => color.Kind is ColorKind.Rgb or ColorKind.Theme && styles.Resolve(color) is { } rgb ? nearest.Plain(rgb & 0xFFFFFF) : Index(color, 64);

    // ------------------------------------------------------------------------------------------------------------
    // The records

    /// <summary>Writes the records of the formats at their place among the workbook's: from the fonts to the palette.</summary>
    public void Write(BiffWriter output)
    {
        foreach (var font in fonts)
            output.Record(Rt.Font, font);
        foreach (var (id, code) in formats)
            output.Begin(Rt.Format).U16(id).Text(code.Length > 255 ? code.AsSpan(0, 255) : code).End();
        var extensions = new List<(int Xf, int Count, byte[] Properties)>();
        var check = 0u;
        var record = new BiffWriter();
        for (var i = 0; i < xfs.Count; i++)
        {
            var extension = Extension(xfs[i], out var count);
            if (extension != null)
                extensions.Add((i, count, extension));
            record.Clear();
            Record(record, xfs[i], extension != null);
            check = Check(check, record.Written);
            output.Record(Rt.Xf, record.Written);
        }
        // Later versions believe the extensions only as long as the formats are those they were written for.
        output.BeginFuture(Rt.XfCrc).U16(0).U16(xfs.Count).U32(check).End();
        foreach (var (xf, count, properties) in extensions)
            output.BeginFuture(Rt.XfExt).U16(0).U16(xf).U16(0).U16(count).Bytes(properties).End();
        var differential = part?.Elements().FirstOrDefault(e => e.Name.LocalName == "dxfs")?.Elements().Where(e => e.Name.LocalName == "dxf") ?? [];
        // Office refuses files where a differential format has the number of a format that is not in the file.
        var places = new Dictionary<string, int>();
        foreach (var (_, code) in formats)
            places.TryAdd(code, FormatPlaces.Own + places.Count);
        int Place(int id, string? code)
        {
            if (code == null)
                return Math.Clamp(id, 0, FormatPlaces.Own - 1);
            if (Common(code) is { } common)
                return FormatPlaces.Place(common);
            if (!places.TryGetValue(code, out var place))
                places[code] = place = FormatPlaces.Own + places.Count;
            return Math.Min(place, 163);
        }
        foreach (var format in differential)
        {
            output.BeginFuture(Rt.Dxf).U16(3);
            new FormatProperties(styles, Place).Of(format).Write(output);
            output.End();
        }
        foreach (var (style, xf) in named)
            Style(output, style, xf);
        TableStyles(output);
        if (nearest.IsOwn)
        {
            output.Begin(Rt.Palette).U16(56);
            foreach (var color in styles.IndexedColors.Skip(8).Take(56))
                output.U8((int)(color >> 16 & 0xFF)).U8((int)(color >> 8 & 0xFF)).U8((int)(color & 0xFF)).U8(0);
            output.End();
            // The colors of a chart's text and ground, which go with a palette of the workbook's own.
            output.Begin(Rt.ClrtClient).U16(3).U32(0).U32(0xFFFFFF).U32(0).End();
        }
    }

    /// <summary>The check sum over the data of the formats' records ([MS-OSHARED] 2.4.3 MsoCrc32Compute).</summary>
    static uint Check(uint sum, ReadOnlySpan<byte> data)
    {
        foreach (var b in data)
        {
            var value = (sum >> 24 ^ b) << 24;
            for (var bit = 0; bit < 8; bit++)
                value = (value & 0x80000000) != 0 ? value << 1 ^ 0xAF : value << 1;
            sum = sum << 8 ^ value & 0xFFFF;
        }
        return sum;
    }

    /// <summary>The group a style of Excel's stands in where a user picks one.</summary>
    static int Category(int id) => id switch
    {
        0 or 26 or 27 or 28 => 1,
        8 or 9 or 10 or 11 or 20 or 21 or 22 or 23 or 24 or 53 => 2,
        >= 15 and <= 19 or 25 => 3,
        >= 29 and <= 52 => 4,
        >= 3 and <= 7 => 5,
        _ => 0,
    };

    /// <summary>A named style: the record of Excel 97, where styles that came later are the user's, and what they are for later versions.</summary>
    void Style(BiffWriter output, NamedStyle style, int xf)
    {
        var id = style.BuiltinId;
        var builtin = id is >= 0 and <= 53;
        var level = id is 1 or 2 ? Math.Clamp(style.OutlineLevel, 0, 6) : 0xFF;
        var name = style.Name.Length > 255 ? style.Name[..255] : style.Name;
        if (id is >= 0 and <= 9)
            output.Begin(Rt.Style).U16(xf | 0x8000).U8(id).U8(level).End();
        else
            output.Begin(Rt.Style).U16(xf).Text(name).End();
        // Of a style of the user's the record has said everything where its format has no more to say (measured).
        var colors = new FormatProperties(styles).Colors(xfs[xf].Format);
        if (!builtin && !style.Hidden && colors.Count == 0)
            return;
        output.BeginFuture(Rt.StyleExt).U8((builtin ? 1 : 0) | (style.Hidden ? 2 : 0) | (builtin && style.CustomBuiltin ? 4 : 0));
        output.U8(builtin ? Category(id) : 0).U8(builtin ? id : 0xFF).U8(builtin ? level : 0xFF).WideText(name);
        colors.Write(output);
        output.End();
    }

    /// <summary>The parts of a table's or pivot table's style by the number files give them ([MS-XLS] 2.4.322 TableStyleElement).</summary>
    static readonly string[] Elements =
    [
        "wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe", "secondRowStripe", "firstColumnStripe", "secondColumnStripe",
        "firstHeaderCell", "lastHeaderCell", "firstTotalCell", "lastTotalCell", "firstSubtotalColumn", "secondSubtotalColumn", "thirdSubtotalColumn",
        "firstSubtotalRow", "secondSubtotalRow", "thirdSubtotalRow", "blankRow", "firstColumnSubheading", "secondColumnSubheading", "thirdColumnSubheading",
        "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading", "pageFieldLabels", "pageFieldValues",
    ];

    void TableStyles(BiffWriter output)
    {
        var list = part?.Elements().FirstOrDefault(e => e.Name.LocalName == "tableStyles");
        // One of the name of a style of Excel's stands for that style and is none of the workbook's (measured).
        var own = list?.Elements().Where(e => e.Name.LocalName == "tableStyle" && (string?)e.Attribute("name") is { Length: > 0 and <= 255 } name && !IsExcels(name)).ToList() ?? [];
        // Excel counts its own styles, 144 of them, with the workbook's.
        // A usual style no style has the name of is none (measured).
        string Usual(string attribute, string usual) => list == null ? usual : (string?)list.Attribute(attribute) is { } name && (IsExcels(name) || own.Exists(s => string.Equals((string?)s.Attribute("name"), name, StringComparison.OrdinalIgnoreCase))) ? name : "";
        var (table, pivot) = (Usual("defaultTableStyle", "TableStyleMedium2"), Usual("defaultPivotStyle", "PivotStyleLight16"));
        output.BeginFuture(Rt.TableStyles).I32(144 + own.Count).U16(table.Length).U16(pivot.Length).Characters(table, true).Characters(pivot, true).End();
        foreach (var style in own)
        {
            var parts = new SortedDictionary<int, (int Size, int Format)>();
            foreach (var element in style.Elements().Where(e => e.Name.LocalName == "tableStyleElement"))
            {
                var kind = Array.IndexOf(Elements, (string?)element.Attribute("type"));
                if (kind >= 0 && Whole(element, "dxfId") is { } format && (uint)format < (uint)styles.DifferentialFormats.Count)
                    parts[kind] = (Whole(element, "size") ?? 1, format);
            }
            var name = (string)style.Attribute("name")!;
            var flags = ((string?)style.Attribute("pivot") is "0" or "false" ? 0 : 2) | ((string?)style.Attribute("table") is "0" or "false" ? 0 : 4);
            output.BeginFuture(Rt.TableStyle).U16(flags).I32(parts.Count).WideText(name).End();
            foreach (var (kind, (size, format)) in parts)
                output.BeginFuture(Rt.TableStyleElement).I32(kind).I32(Math.Clamp(size, 1, 9)).I32(format).End();
        }
    }

    /// <summary>Whether a name is one of Excel's own styles for tables and pivot tables: light, medium and dark ones by numbers.</summary>
    static bool IsExcels(string name)
    {
        foreach (var (start, count) in (ReadOnlySpan<(string, int)>)[("TableStyleLight", 21), ("TableStyleMedium", 28), ("TableStyleDark", 11), ("PivotStyleLight", 28), ("PivotStyleMedium", 28), ("PivotStyleDark", 28)])
        {
            if (name.StartsWith(start, StringComparison.OrdinalIgnoreCase) && int.TryParse(name.AsSpan(start.Length), NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number >= 1 && number <= count)
                return true;
        }
        return false;
    }

    static int? Whole(XElement element, string name) =>
        int.TryParse((string?)element.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : null;
}
