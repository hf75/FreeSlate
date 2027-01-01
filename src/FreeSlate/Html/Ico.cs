using System.Buffers.Binary;

namespace FreeSlate.Html;

/// <summary>
/// Reads icon files (.ico), which hold the same picture in several sizes: each as a PNG file, or as the rows of a bitmap without its file header, followed by a mask of one bit
/// for every pixel that is to be seen through (Microsoft's documentation of the icon resources, ICONDIR and ICONDIRENTRY). Shown is the largest, of several as large the one
/// with the most colors; which one Excel takes was not measured.
/// </summary>
public static class Ico
{
    const int MostPixels = 1 << 24;

    public static bool IsIco(ReadOnlySpan<byte> data) => data is [0, 0, 1, 0, _, _, ..] && Largest(data) >= 0;

    /// <summary>The size of the picture shown, in pixels; an icon says nothing of its resolution.</summary>
    public static (int Width, int Height, double DpiX, double DpiY) Info(byte[] data) => Largest(data) is >= 0 and var at && SizeOf(Image(data, at)) is var (width, height) ? (width, height, 96, 96) : default;

    /// <summary>The picture shown as a PNG file; null for a damaged one.</summary>
    public static byte[]? ToPng(byte[] data)
    {
        if (Largest(data) is not (>= 0 and var at))
            return null;
        var image = Image(data, at);
        return IsPng(image) ? image.ToArray() : Decode(image) is var (width, height, rgba) ? Metafiles.Png.Encode(width, height, rgba) : null;
    }

    static bool IsPng(ReadOnlySpan<byte> image) => image is [0x89, 0x50, 0x4E, 0x47, _, _, _, _, _, _, _, _, _, _, _, _, _, _, _, _, _, _, _, _, ..];

    /// <summary>The entry of the directory whose picture is shown; -1 where none can be read.</summary>
    static int Largest(ReadOnlySpan<byte> data)
    {
        if (data.Length < 6)
            return -1;
        var (best, most) = (-1, (0L, 0));
        var count = Math.Min((int)BinaryPrimitives.ReadUInt16LittleEndian(data[4..]), (data.Length - 6) / 16);
        for (var i = 0; i < count; i++)
        {
            var image = Image(data, i);
            if (SizeOf(image) is not var (width, height))
                continue;
            var rank = ((long)width * height, IsPng(image) ? 32 : BinaryPrimitives.ReadUInt16LittleEndian(image[14..]));
            if (rank.CompareTo(most) > 0)
                (best, most) = (i, rank);
        }
        return best;
    }

    /// <summary>The bytes of a picture; none where they do not lie in the file.</summary>
    static ReadOnlySpan<byte> Image(ReadOnlySpan<byte> data, int entry)
    {
        var at = data.Slice(6 + 16 * entry, 16);
        long length = BinaryPrimitives.ReadUInt32LittleEndian(at[8..]), start = BinaryPrimitives.ReadUInt32LittleEndian(at[12..]);
        return start >= data.Length ? [] : data.Slice((int)start, (int)Math.Min(length, data.Length - start));
    }

    /// <summary>A picture's own size: the directory gives 256 pixels as 0, and no size beyond. The height of a bitmap counts the rows of its mask, too.</summary>
    static (int Width, int Height)? SizeOf(ReadOnlySpan<byte> image)
    {
        if (IsPng(image))
            return Within(BinaryPrimitives.ReadInt32BigEndian(image[16..]), BinaryPrimitives.ReadInt32BigEndian(image[20..]));
        return image.Length > 40 && BinaryPrimitives.ReadUInt32LittleEndian(image) is >= 40 and <= 124 ? Within(BinaryPrimitives.ReadInt32LittleEndian(image[4..]), BinaryPrimitives.ReadInt32LittleEndian(image[8..]) / 2) : null;

        static (int, int)? Within(int width, int height) => width > 0 && height > 0 && (long)width * height <= MostPixels ? (width, height) : null;
    }

    /// <summary>The pixels of a bitmap without file header, from the top, four bytes each; null for one that is cut off or packed.</summary>
    static (int Width, int Height, byte[] Rgba)? Decode(ReadOnlySpan<byte> image)
    {
        if (SizeOf(image) is not var (width, height))
            return null;
        var depth = (int)BinaryPrimitives.ReadUInt16LittleEndian(image[14..]);
        if (depth is not (1 or 4 or 8 or 24 or 32) || BinaryPrimitives.ReadInt32LittleEndian(image[16..]) != 0)
            return null;
        var header = BinaryPrimitives.ReadInt32LittleEndian(image);
        var colors = depth > 8 ? 0 : BinaryPrimitives.ReadInt32LittleEndian(image[32..]) is > 0 and <= 256 and var used ? used : 1 << depth;
        // Rows end on whole groups of four bytes, those of the mask as well.
        var (row, masked) = (((long)width * depth + 31) / 32 * 4, ((long)width + 31) / 32 * 4);
        var (pixels, mask) = (header + 4L * colors, header + 4L * colors + row * height);
        if (mask > image.Length)
            return null;
        var hasMask = mask + masked * height <= image.Length;
        var rgba = new byte[width * height * 4];
        var isSeenThrough = false;
        for (var y = 0; y < height; y++)
        {
            var line = image.Slice((int)(pixels + row * (height - 1 - y)), (int)row);
            var holes = hasMask ? image.Slice((int)(mask + masked * (height - 1 - y)), (int)masked) : [];
            for (var x = 0; x < width; x++)
            {
                var to = (y * width + x) * 4;
                var from = depth switch
                {
                    1 => Color(line[x >> 3] >> 7 - (x & 7) & 1),
                    4 => Color(line[x >> 1] >> ((x & 1) == 0 ? 4 : 0) & 15),
                    8 => Color(line[x]),
                    _ => -1,
                };
                var color = from >= 0 ? image.Slice(from, 3) : from == -1 && depth > 8 ? line.Slice(x * depth / 8, 3) : [];
                if (!color.IsEmpty)
                    (rgba[to], rgba[to + 1], rgba[to + 2]) = (color[2], color[1], color[0]);
                // A pixel of 32 bits says itself how far it is seen through.
                rgba[to + 3] = depth == 32 ? line[x * 4 + 3] : hasMask && (holes[x >> 3] >> 7 - (x & 7) & 1) != 0 ? (byte)0 : (byte)255;
                isSeenThrough |= rgba[to + 3] != 0;
            }
        }
        // Where none of them says anything, the mask does, as in pictures of fewer colors.
        if (depth == 32 && !isSeenThrough)
        {
            for (var i = 0; i < width * height; i++)
                rgba[i * 4 + 3] = hasMask && (image[(int)(mask + masked * (height - 1 - i / width)) + (i % width >> 3)] >> 7 - (i % width & 7) & 1) != 0 ? (byte)0 : (byte)255;
        }
        return (width, height, rgba);

        int Color(int index) => index < colors ? header + 4 * index : -2;
    }
}
