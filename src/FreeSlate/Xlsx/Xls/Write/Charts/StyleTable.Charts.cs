using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Xls;

// What charts ask of the fonts, the number formats and the palette.
sealed partial class StyleTable
{
    /// <summary>
    /// The number of the palette's color for a line of a chart: the one nearest by red, green and blue, the first of several
    /// (00B050 becomes 339966, 7030A0 becomes 666699); of a gray the nearest gray (D9D9D9 becomes C0C0C0, though CCCCFF is
    /// nearer), of another color never one (89A54E becomes 808000, though 808080 is nearer).
    /// </summary>
    public int NearestLine(uint rgb)
    {
        if (NearestColor.IsGrey(rgb))
            return nearest.Plain(rgb & 0xFFFFFF);
        var (best, least) = (8, long.MaxValue);
        for (var i = 8; i < 64; i++)
        {
            var color = styles.IndexedColors[i];
            if (NearestColor.IsGrey(color))
                continue;
            long Apart(int shift) => (long)(rgb >> shift & 0xFF) - (color >> shift & 0xFF);
            var distance = Apart(16) * Apart(16) + Apart(8) * Apart(8) + Apart(0) * Apart(0);
            if (distance < least)
                (best, least) = (i, distance);
        }
        return best;
    }

    /// <summary>
    /// The number of the palette's color for a fill of a chart. One the palette has or that is one of the eight before it,
    /// which no workbook can change, has its number; any other that of the nearest in Excel's own palette, found as for the
    /// tab of a sheet, also where the workbook's palette has another color there (measured with 20 workbooks).
    /// </summary>
    public int NearestFill(uint rgb)
    {
        const int Fixed = 8;
        rgb &= 0xFFFFFF;
        if (InPalette(rgb) is { } same)
            return same;
        for (var i = 0; i < Fixed; i++)
        {
            if (Shown(i) == rgb)
                return i;
        }
        return usual.Plain(rgb);
    }

    static readonly NearestColor usual = new(Styles.Palette.Default);

    /// <summary>The number of a color the palette has; null for any other.</summary>
    public int? InPalette(uint rgb)
    {
        rgb &= 0xFFFFFF;
        for (var i = 8; i < 64; i++)
        {
            if (Shown(i) == rgb)
                return i;
        }
        return null;
    }

    /// <summary>The number of the palette's lightest gray, for white.</summary>
    public int White => nearest.Plain(0xFFFFFF);

    /// <summary>A color of the palette by its number: red, green and blue from the highest byte down. The first eight are the same in every file.</summary>
    public uint Shown(int index) => (uint)index < 64 ? (index < 8 ? Styles.Palette.Default : styles.IndexedColors)[index] & 0xFFFFFF : 0;

    /// <summary>The record of a font by its number.</summary>
    public ReadOnlySpan<byte> FontData(int number) => fonts[number < 4 ? number : number - 1];

    /// <summary>The number of the palette's color a font has; 8, black, for that of the system's text.</summary>
    public int FontShown(int number) => BinaryPrimitives.ReadUInt16LittleEndian(FontData(number)[4..]) is < 64 and var index ? index : 8;

    /// <summary>The number of a number format by its code, defined in the file where it is none of Excel's own.</summary>
    public int NumberFormat(string code)
    {
        const int Own = 164, Most = 4096;
        if (Common(code) is { } common)
            return common;
        if (codes.TryGetValue(code, out var known))
            return known;
        var free = Own;
        foreach (var id in formats.Select(f => f.Id).Order())
        {
            if (id == free)
                free++;
        }
        if (free >= Most)
            return 0;
        formats.Add((free, code));
        codes[code] = free;
        return free;
    }

    /// <summary>The sum later versions keep over what the older records say ([MS-OSHARED] 2.4.3 MsoCrc32Compute).</summary>
    public static uint Sum(ReadOnlySpan<byte> data) => Check(0, data);
}
