using System.Buffers.Binary;
using System.IO.Compression;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate.Metafiles;

/// <summary>The pixels of a picture, for the few places of a format that hold nothing but a bitmap or a color.</summary>
static class PicturePixels
{
    /// <summary>The most pixels taken apart.</summary>
    const int Most = 64_000_000;

    /// <summary>A picture's pixels, row by row from the top, each as red, green, blue and opacity; null for one that cannot be read.</summary>
    public static (int Width, int Height, byte[] Rgba)? Decode(byte[] data)
    {
        try
        {
            if (data is [0x89, 0x50, 0x4E, 0x47, ..])
                return FromPng(data);
            if (data is [0xFF, 0xD8, ..])
                return FromJpeg(data);
            if (Gif.IsGif(data))
                return Gif.Decode(data);
            if (Tiff.IsTiff(data))
                return Tiff.Decode(data);
            if (data is [0x42, 0x4D, ..] && data.Length > 26 && BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(10)) is > 14 and var bits && bits <= data.Length)
                return Dib.Decode(data.AsSpan(14, bits - 14), data.AsSpan(bits)) is { Rgba: { } rgba } bitmap ? (bitmap.Width, bitmap.Height, rgba) : null;
        }
        catch (Exception e) when (e is InvalidDataException or FormatException or ArgumentException or IndexOutOfRangeException or OverflowException or NotSupportedException or EndOfStreamException)
        {
        }
        return null;
    }

    static (int, int, byte[])? FromJpeg(byte[] data)
    {
        if (Dct.Describe(data) is not { Width: > 0, Height: > 0 } header || (long)header.Width * header.Height > Most)
            return null;
        var (width, height) = ((int)header.Width, (int)header.Height);
        var samples = Dct.Decode(data, width, height, -1, out var parts, out var bits);
        if (bits != 8 || parts is not (1 or 3 or 4) || samples.Length < width * height * parts)
            return null;
        var rgba = new byte[width * height * 4];
        for (var i = 0; i < width * height; i++)
        {
            var from = samples.AsSpan(i * parts, parts);
            var to = rgba.AsSpan(i * 4, 4);
            for (var c = 0; c < Math.Min(parts, 3); c++)
                to[c] = from[c];
            if (parts == 1)
                (to[1], to[2]) = (from[0], from[0]);
            // Ink on paper: cyan, magenta, yellow and black, stored as how much light is left.
            if (parts == 4)
            {
                var (r, g, b) = Cmyk.ToRgb(255 - from[0], 255 - from[1], 255 - from[2], 255 - from[3]);
                (to[0], to[1], to[2]) = ((byte)r, (byte)g, (byte)b);
            }
            to[3] = 255;
        }
        return (width, height, rgba);
    }

    /// <summary>PNG in all its depths and kinds of color (ISO/IEC 15948), in rows or in the seven passes of Adam7.</summary>
    static (int, int, byte[])? FromPng(byte[] data)
    {
        if (data.Length < 33)
            return null;
        var (width, height) = (BinaryPrimitives.ReadInt32BigEndian(data.AsSpan(16)), BinaryPrimitives.ReadInt32BigEndian(data.AsSpan(20)));
        var (depth, kind, passes) = (data[24], data[25], data[28]);
        if (width <= 0 || height <= 0 || (long)width * height > Most || depth is not (1 or 2 or 4 or 8 or 16) || kind is not (0 or 2 or 3 or 4 or 6) || passes > 1)
            return null;
        using var packed = new MemoryStream();
        byte[] palette = [], clear = [];
        for (var at = 8; at + 12 <= data.Length;)
        {
            var length = BinaryPrimitives.ReadInt32BigEndian(data.AsSpan(at));
            if (length < 0 || length > data.Length - at - 12)
                break;
            var body = data.AsSpan(at + 8, length);
            switch (BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(at + 4)))
            {
                case 0x504C5445: palette = body.ToArray(); break;
                case 0x74524E53: clear = body.ToArray(); break;
                case 0x49444154: packed.Write(body); break;
            }
            at += length + 12;
        }
        packed.Position = 0;
        using var stream = new ZLibStream(packed, CompressionMode.Decompress);
        var parts = kind switch { 2 => 3, 4 => 2, 6 => 4, _ => 1 };
        var step = Math.Max(1, parts * depth / 8);
        var rgba = new byte[width * height * 4];
        ReadOnlySpan<(int X, int Y, int Across, int Down)> grids = passes == 0 ? [(0, 0, 1, 1)] : [(0, 0, 8, 8), (4, 0, 8, 8), (0, 4, 4, 8), (2, 0, 4, 4), (0, 2, 2, 4), (1, 0, 2, 2), (0, 1, 1, 2)];
        foreach (var (left, top, across, down) in grids)
        {
            var (columns, rows) = ((width - left + across - 1) / across, (height - top + down - 1) / down);
            if (columns <= 0 || rows <= 0)
                continue;
            var (row, before) = (new byte[(columns * parts * depth + 7) / 8], new byte[(columns * parts * depth + 7) / 8]);
            for (var y = 0; y < rows; y++)
            {
                (row, before) = (before, row);
                var filter = stream.ReadByte();
                // A picture that ends early keeps what there is of it.
                if (filter < 0 || stream.ReadAtLeast(row, row.Length, throwOnEndOfStream: false) < row.Length)
                    return (width, height, rgba);
                Unfilter(filter, row, before, step);
                for (var x = 0; x < columns; x++)
                    Pixel(row, x, depth, kind, parts, palette, clear, rgba.AsSpan(((top + y * down) * width + left + x * across) * 4, 4));
            }
        }
        return (width, height, rgba);
    }

    /// <summary>Takes back what a row was made smaller by: each byte is said by those left of it, above it, and left of that.</summary>
    static void Unfilter(int filter, byte[] row, byte[] before, int step)
    {
        if (filter is 0 or > 4)
            return;
        for (var i = 0; i < row.Length; i++)
        {
            int left = i >= step ? row[i - step] : 0, above = before[i], corner = i >= step ? before[i - step] : 0;
            row[i] += (byte)(filter switch
            {
                1 => left,
                2 => above,
                3 => (left + above) / 2,
                _ => Nearest(left, above, corner),
            });
        }

        static int Nearest(int left, int above, int corner)
        {
            var guess = left + above - corner;
            var (l, a, c) = (Math.Abs(guess - left), Math.Abs(guess - above), Math.Abs(guess - corner));
            return l <= a && l <= c ? left : a <= c ? above : corner;
        }
    }

    static void Pixel(byte[] row, int x, int depth, int kind, int parts, byte[] palette, byte[] clear, Span<byte> to)
    {
        int Sample(int part)
        {
            var at = (x * parts + part) * depth;
            return depth switch
            {
                16 => row[at / 8] << 8 | row[at / 8 + 1],
                8 => row[at / 8],
                _ => row[at / 8] >> 8 - depth - at % 8 & (1 << depth) - 1,
            };
        }
        byte Full(int sample) => (byte)(depth == 16 ? sample >> 8 : sample * 255 / ((1 << depth) - 1));
        static int Said(byte[] list, int at) => at + 1 < list.Length ? list[at] << 8 | list[at + 1] : -1;
        to[3] = 255;
        switch (kind)
        {
            case 3:
                var color = Sample(0);
                if (color * 3 + 2 < palette.Length)
                    palette.AsSpan(color * 3, 3).CopyTo(to);
                if (color < clear.Length)
                    to[3] = clear[color];
                break;
            case 0 or 4:
                var gray = Sample(0);
                to[0] = to[1] = to[2] = Full(gray);
                to[3] = kind == 4 ? Full(Sample(1)) : gray == Said(clear, 0) ? (byte)0 : (byte)255;
                break;
            default:
                var (red, green, blue) = (Sample(0), Sample(1), Sample(2));
                (to[0], to[1], to[2]) = (Full(red), Full(green), Full(blue));
                to[3] = kind == 6 ? Full(Sample(3)) : red == Said(clear, 0) && green == Said(clear, 2) && blue == Said(clear, 4) ? (byte)0 : (byte)255;
                break;
        }
    }
}
