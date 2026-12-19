using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Rendering;

namespace FreeSlate.Docx.Layout;

/// <summary>
/// Tile images and Word-measured placement boxes for the 155 non-basic art page borders of ECMA-376 Part 1 Annex F
/// (OfficeOpenXML-WordprocessingMLArtBorders.zip, including earth3; catalog: section.pageBorders), loaded from the
/// embedded binary pack Resources/artBorders.bin. Each unique tile is stored once as an indexed-palette PNG; for the 98
/// colorable borders, pure black (#000000) in the PNG PLTE chunk is patched in place to the border's color.
/// </summary>
public static class ArtTiles
{
    internal readonly record struct Tile(byte[] Png, ushort PlteStart, ushort PlteLength, short BlackOffset);

    internal readonly record struct Slot(short TileIndex, float X0, float Y0, float X1, float Y1);

    /// <summary>One art border's tiling definition: colorability, nominal tile lengths and 8 position slots.</summary>
    public sealed class BorderArt
    {
        internal bool Colorable { get; init; }

        /// <summary>Horizontal side tile nominal length in border widths (0 for a single stretched tile).</summary>
        public double NominalH { get; init; }

        /// <summary>Vertical side tile nominal length in border widths (0 for a single stretched tile).</summary>
        public double NominalV { get; init; }

        /// <summary>8 slots in order: top, bottom, left, right, topLeft, topRight, bottomLeft, bottomRight.</summary>
        internal Slot[] Slots { get; init; } = [];
    }

    sealed class Pack(Tile[] tiles, Dictionary<string, BorderArt> borders)
    {
        public Tile[] Tiles { get; } = tiles;
        public Dictionary<string, BorderArt> Borders { get; } = borders;
    }

    static readonly Lazy<Pack> pack = new(Load);
    static readonly uint[] CrcTable = BuildCrcTable();
    static readonly ConcurrentDictionary<(int TileIndex, int Rgb), byte[]> Recolored = [];

    /// <summary>The art border definition for <paramref name="style"/>, or null where none is stored.</summary>
    public static BorderArt? Of(string style) => pack.Value.Borders.GetValueOrDefault(style);

    /// <summary>
    /// Adds the tile placements of one side whose outer edge is at <paramref name="edge"/>, between the corners' tiles
    /// from <paramref name="from"/> to <paramref name="to"/>, grouped by unique tile index.
    /// </summary>
    internal static void Side(BorderArt art, double width, bool horizontal, bool far, double edge, double from, double to,
        Dictionary<int, List<(double X, double Y, double Width, double Height)>> groups)
    {
        if (to - from <= 0.01 || width <= 0)
            return;
        var slot = art.Slots[horizontal ? (far ? 1 : 0) : (far ? 3 : 2)];
        if (slot.TileIndex < 0)
            return;
        var first = (int)Math.Ceiling(from / WordDevice.Dot - 1e-6);
        var dots = (int)Math.Floor(to / WordDevice.Dot + 1e-6) - first;
        if (dots <= 0)
            return;
        var nominal = horizontal ? art.NominalH : art.NominalV;
        var count = nominal <= 0
            ? 1
            : Math.Max(1, (int)Math.Floor((to - from) / ((Math.Floor(nominal * width / WordDevice.Dot + 1e-6) + 1) * WordDevice.Dot) + 1e-9));
        var (shorter, longer) = (dots / count, dots % count);
        var near = far ? edge - width : edge;
        var places = ListFor(groups, slot.TileIndex);
        for (var k = 0; k < count; k++)
        {
            var start = (first + k * shorter + Math.Max(0, k - (count - longer))) * WordDevice.Dot;
            var len = (shorter + (k >= count - longer ? 1 : 0)) * WordDevice.Dot;
            var (cx, cy, cw, ch) = horizontal ? (start, near, len, width) : (near, start, width, len);
            places.Add((cx + slot.X0 * cw, cy + slot.Y0 * ch, (slot.X1 - slot.X0) * cw, (slot.Y1 - slot.Y0) * ch));
        }
    }

    /// <summary>Adds the corner tile placement where the outer edges <paramref name="x"/> and <paramref name="y"/> meet.</summary>
    internal static void Corner(BorderArt art, double width, double x, double y, bool right, bool bottom,
        Dictionary<int, List<(double X, double Y, double Width, double Height)>> groups)
    {
        if (width <= 0)
            return;
        var slotIndex = (right, bottom) switch { (false, false) => 4, (true, false) => 5, (false, true) => 6, _ => 7 };
        var slot = art.Slots[slotIndex];
        if (slot.TileIndex < 0)
            return;
        var (cx, cy) = (right ? x - width : x, bottom ? y - width : y);
        ListFor(groups, slot.TileIndex).Add((cx + slot.X0 * width, cy + slot.Y0 * width, (slot.X1 - slot.X0) * width, (slot.Y1 - slot.Y0) * width));
    }

    /// <summary>Materializes collected tile placements into PNG tile groups, patching the PLTE color where colorable.</summary>
    internal static List<ArtTileGroup> Materialize(BorderArt art, RgbColor color,
        Dictionary<int, List<(double X, double Y, double Width, double Height)>> groups)
    {
        var tiles = pack.Value.Tiles;
        var result = new List<ArtTileGroup>(groups.Count);
        foreach (var (tileIndex, places) in groups)
        {
            if (places.Count > 0 && (uint)tileIndex < (uint)tiles.Length)
                result.Add(new ArtTileGroup(PngFor(tiles, tileIndex, art.Colorable, color), places));
        }
        return result;
    }

    static List<(double X, double Y, double Width, double Height)> ListFor(
        Dictionary<int, List<(double X, double Y, double Width, double Height)>> groups, int tileIndex)
    {
        if (!groups.TryGetValue(tileIndex, out var list))
            groups[tileIndex] = list = [];
        return list;
    }

    static byte[] PngFor(Tile[] tiles, int tileIndex, bool colorable, RgbColor color)
    {
        var tile = tiles[tileIndex];
        if (!colorable || tile.BlackOffset < 0)
            return tile.Png;
        var r = (byte)Math.Round(Math.Clamp(color.R, 0, 1) * 255);
        var g = (byte)Math.Round(Math.Clamp(color.G, 0, 1) * 255);
        var b = (byte)Math.Round(Math.Clamp(color.B, 0, 1) * 255);
        if (r == 0 && g == 0 && b == 0)
            return tile.Png;
        var rgb = (r << 16) | (g << 8) | b;
        var key = (tileIndex, rgb);
        if (Recolored.TryGetValue(key, out var cached))
            return cached;
        if (Recolored.Count > 2048)
            Recolored.Clear();
        var copy = (byte[])tile.Png.Clone();
        copy[tile.BlackOffset] = r;
        copy[tile.BlackOffset + 1] = g;
        copy[tile.BlackOffset + 2] = b;
        // PNG chunk CRC covers the 4-byte chunk type ("PLTE") immediately preceding PlteStart plus PlteLength bytes.
        var crc = Crc32(copy.AsSpan(tile.PlteStart - 4, tile.PlteLength + 4));
        BinaryPrimitives.WriteUInt32BigEndian(copy.AsSpan(tile.PlteStart + tile.PlteLength, 4), crc);
        Recolored[key] = copy;
        return copy;
    }

    static Pack Load()
    {
        var borders = new Dictionary<string, BorderArt>(StringComparer.Ordinal);
        using var stream = typeof(ArtTiles).Assembly.GetManifestResourceStream("artBorders.bin");
        if (stream == null)
            return new Pack([], borders);
        using var reader = new BinaryReader(stream, Encoding.UTF8, leaveOpen: false);
        var magic = reader.ReadBytes(4);
        if (magic.Length != 4 || magic[0] != 'F' || magic[1] != 'S' || magic[2] != 'A' || magic[3] != 'B')
            return new Pack([], borders);
        var version = reader.ReadUInt16();
        if (version != 1)
            return new Pack([], borders);
        var tileCount = reader.ReadUInt16();
        var borderCount = reader.ReadUInt16();
        var tiles = new Tile[tileCount];
        for (var i = 0; i < tileCount; i++)
        {
            var pngLen = reader.ReadInt32();
            var plteStart = reader.ReadUInt16();
            var plteLen = reader.ReadUInt16();
            var blackOffset = reader.ReadInt16();
            var png = reader.ReadBytes(pngLen);
            tiles[i] = new Tile(png, plteStart, plteLen, blackOffset);
        }
        for (var i = 0; i < borderCount; i++)
        {
            var nameLen = reader.ReadByte();
            var flags = reader.ReadByte();
            var name = Encoding.UTF8.GetString(reader.ReadBytes(nameLen));
            var nomH = reader.ReadSingle();
            var nomV = reader.ReadSingle();
            var slots = new Slot[8];
            for (var s = 0; s < 8; s++)
            {
                var tileIndex = reader.ReadInt16();
                var x0 = reader.ReadSingle();
                var y0 = reader.ReadSingle();
                var x1 = reader.ReadSingle();
                var y1 = reader.ReadSingle();
                slots[s] = new Slot(tileIndex, x0, y0, x1, y1);
            }
            borders[name] = new BorderArt
            {
                Colorable = (flags & 1) != 0,
                NominalH = nomH,
                NominalV = nomV,
                Slots = slots,
            };
        }
        return new Pack(tiles, borders);
    }

    static uint Crc32(ReadOnlySpan<byte> data)
    {
        var crc = 0xFFFFFFFFu;
        foreach (var b in data)
            crc = CrcTable[(crc ^ b) & 0xFF] ^ (crc >> 8);
        return crc ^ 0xFFFFFFFFu;
    }

    static uint[] BuildCrcTable()
    {
        var table = new uint[256];
        for (uint n = 0; n < 256; n++)
        {
            var c = n;
            for (var k = 0; k < 8; k++)
                c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1;
            table[n] = c;
        }
        return table;
    }
}
