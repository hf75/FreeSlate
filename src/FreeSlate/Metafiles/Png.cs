using System.Buffers.Binary;
using System.IO.Compression;

namespace FreeSlate.Metafiles;

/// <summary>A minimal PNG encoder for 32-bit RGBA pixels (bitmaps inside metafiles and converted pictures become data URIs), and a decoder for the textures of 3D models.</summary>
public static class Png
{
    static readonly uint[] CrcTable = BuildCrcTable();

    /// <summary>
    /// Encodes top-down RGBA rows (4 bytes per pixel) as a PNG file: RGB when every pixel is opaque, rows filtered
    /// adaptively; <paramref name="iccProfile"/> (an RGB profile) goes into an iCCP chunk.
    /// </summary>
    public static byte[] Encode(int width, int height, byte[] rgba, byte[]? iccProfile = null)
    {
        using var output = new MemoryStream();
        output.Write([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);

        var opaque = true;
        for (var i = 3; i < rgba.Length && opaque; i += 4)
            opaque = rgba[i] == 255;
        var channels = opaque ? 3 : 4;
        var header = new byte[13];
        BinaryPrimitives.WriteInt32BigEndian(header, width);
        BinaryPrimitives.WriteInt32BigEndian(header.AsSpan(4), height);
        header[8] = 8;   // bit depth
        header[9] = (byte)(opaque ? 2 : 6);   // RGB or RGBA
        Chunk(output, "IHDR", header);
        if (iccProfile is { Length: > 0 })
        {
            using var profile = new MemoryStream();
            profile.Write("ICC Profile\0\0"u8);   // name, compression method 0 (zlib)
            using (var zlib = new ZLibStream(profile, CompressionLevel.Optimal, leaveOpen: true))
                zlib.Write(iccProfile);
            Chunk(output, "iCCP", profile.ToArray());
        }

        using (var raw = new MemoryStream())
        {
            using (var zlib = new ZLibStream(raw, CompressionLevel.Optimal, leaveOpen: true))
            {
                var stride = width * channels;
                var (previous, row) = (new byte[stride], new byte[stride]);
                var filtered = new byte[5][];
                for (var f = 0; f < 5; f++)
                    filtered[f] = new byte[stride];
                for (var y = 0; y < height; y++)
                {
                    for (var x = 0; x < width; x++)
                        rgba.AsSpan((y * width + x) * 4, channels).CopyTo(row.AsSpan(x * channels));
                    // The filter whose output has the smallest sum of magnitudes (as signed bytes) compresses best.
                    var (best, bestSum) = (0, long.MaxValue);
                    for (var f = 0; f < 5; f++)
                    {
                        long sum = 0;
                        var target = filtered[f];
                        for (var i = 0; i < stride; i++)
                        {
                            var (a, b) = (i >= channels ? row[i - channels] : 0, previous[i]);
                            var c = i >= channels ? previous[i - channels] : 0;
                            var value = (byte)(row[i] - f switch
                            {
                                1 => a,
                                2 => b,
                                3 => (a + b) >> 1,
                                4 => Paeth(a, b, c),
                                _ => 0,
                            });
                            target[i] = value;
                            sum += Math.Abs((int)(sbyte)value);
                        }
                        if (sum < bestSum)
                            (best, bestSum) = (f, sum);
                    }
                    zlib.WriteByte((byte)best);
                    zlib.Write(filtered[best]);
                    (previous, row) = (row, previous);
                }
            }
            Chunk(output, "IDAT", raw.ToArray());
        }
        Chunk(output, "IEND", []);
        return output.ToArray();
    }

    /// <summary>Encodes rows of one bit a pixel, each beginning at a byte of its own, as a PNG file: a set bit is white.</summary>
    internal static byte[] EncodeBits(int width, int height, ReadOnlySpan<byte> bits)
    {
        using var output = new MemoryStream();
        output.Write([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
        var header = new byte[13];
        BinaryPrimitives.WriteInt32BigEndian(header, width);
        BinaryPrimitives.WriteInt32BigEndian(header.AsSpan(4), height);
        header[8] = 1;   // bit depth; the color type 0 is gray
        Chunk(output, "IHDR", header);
        using (var raw = new MemoryStream())
        {
            using (var zlib = new ZLibStream(raw, CompressionLevel.Optimal, leaveOpen: true))
            {
                var stride = (width + 7) / 8;
                for (var y = 0; y < height; y++)
                {
                    zlib.WriteByte(0);   // no filter
                    zlib.Write(bits.Slice(y * stride, stride));
                }
            }
            Chunk(output, "IDAT", raw.ToArray());
        }
        Chunk(output, "IEND", []);
        return output.ToArray();
    }

    // For large PDF images, write the incoming samples directly into the final
    // compressed PNG. A fixed filter avoids storing the previous row and five
    // alternatives. The source supplies all channels, including unassociated alpha.
    internal static byte[] EncodeRows(int width, int height, int channels, Action<byte[]> readRow, int byteLimit)
    {
        using var output = new MemoryStream();
        output.Write([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
        var header = new byte[13];
        BinaryPrimitives.WriteInt32BigEndian(header, width);
        BinaryPrimitives.WriteInt32BigEndian(header.AsSpan(4), height);
        header[8] = 8;
        header[9] = channels switch { 1 => 0, 2 => 4, 3 => 2, 4 => 6, _ => throw new ArgumentOutOfRangeException(nameof(channels)) };
        Chunk(output, "IHDR", header);
        var row = new byte[checked(width * channels)];
        using var compressed = new MemoryStream();
        void FlushChunk()
        {
            if (compressed.Length == 0) return;
            if (output.Length + compressed.Length + 24 > byteLimit)
                throw new InvalidDataException("Streamed PNG size limit exceeded.");
            Chunk(output, "IDAT", compressed.GetBuffer().AsSpan(0, (int)compressed.Length));
            compressed.SetLength(0);
        }
        using (var zlib = new ZLibStream(compressed, CompressionLevel.Fastest, leaveOpen: true))
        {
            for (int y = 0; y < height; y++)
            {
                readRow(row);
                zlib.WriteByte(0);
                zlib.Write(row);
                if (compressed.Length >= 65536) FlushChunk();
            }
        }
        FlushChunk();
        Chunk(output, "IEND", []);
        return output.ToArray();
    }

    /// <summary>
    /// The pixels of a PNG file, top-down, four bytes each (red, green, blue, opacity not multiplied in); null for bytes that
    /// are no such file or are cut short. Colors are taken as they stand, whatever profile the file brings.
    /// </summary>
    internal static (int Width, int Height, byte[] Rgba)? Decode(byte[] file)
    {
        if (file.Length < 45 || !file.AsSpan().StartsWith((ReadOnlySpan<byte>)[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]))
            return null;
        int Long(int at) => BinaryPrimitives.ReadInt32BigEndian(file.AsSpan(at));
        var (width, height, depth, kind, laced) = (Long(16), Long(20), (int)file[24], (int)file[25], file[28] == 1);
        if (width <= 0 || height <= 0 || (long)width * height > 100_000_000 || depth is not (1 or 2 or 4 or 8 or 16) || kind is not (0 or 2 or 3 or 4 or 6))
            return null;
        var (palette, clear) = (ReadOnlyMemory<byte>.Empty, ReadOnlyMemory<byte>.Empty);
        using var packed = new MemoryStream();
        for (var at = 8; at + 12 <= file.Length;)
        {
            var length = Long(at);
            if (length < 0 || at + 12L + length > file.Length)
                break;
            var name = System.Text.Encoding.ASCII.GetString(file, at + 4, 4);
            var data = file.AsMemory(at + 8, length);
            if (name == "IDAT")
                packed.Write(data.Span);
            else if (name == "PLTE")
                palette = data;
            else if (name == "tRNS")
                clear = data;
            else if (name == "IEND")
                break;
            at += 12 + length;
        }
        var channels = kind switch { 0 or 3 => 1, 2 => 3, 4 => 2, _ => 4 };
        var bits = channels * depth;
        var step = Math.Max(1, bits / 8);
        var rgba = new byte[width * height * 4];
        packed.Position = 0;
        using var stream = new ZLibStream(packed, CompressionMode.Decompress);
        try
        {
            // An interlaced file has seven smaller pictures one after another, each with its own points of the whole.
            (int X, int Y, int Across, int Down)[] passes = laced ? [(0, 0, 8, 8), (4, 0, 8, 8), (0, 4, 4, 8), (2, 0, 4, 4), (0, 2, 2, 4), (1, 0, 2, 2), (0, 1, 1, 2)] : [(0, 0, 1, 1)];
            foreach (var (left, top, across, down) in passes)
            {
                var (columns, rows) = ((width - left + across - 1) / across, (height - top + down - 1) / down);
                if (columns <= 0 || rows <= 0)
                    continue;
                var (above, row) = (new byte[(columns * bits + 7) / 8], new byte[(columns * bits + 7) / 8]);
                for (var y = 0; y < rows; y++)
                {
                    var filter = stream.ReadByte();
                    stream.ReadExactly(row);
                    for (var i = 0; i < row.Length; i++)
                    {
                        var (a, b, c) = (i >= step ? row[i - step] : 0, (int)above[i], i >= step ? above[i - step] : 0);
                        row[i] += (byte)(filter switch { 1 => a, 2 => b, 3 => (a + b) / 2, 4 => Paeth(a, b, c), _ => 0 });
                    }
                    for (var x = 0; x < columns; x++)
                        Pixel(row, x, rgba.AsSpan(((top + y * down) * width + left + x * across) * 4, 4));
                    (above, row) = (row, above);
                }
            }
        }
        catch (Exception e) when (e is IOException or InvalidDataException)
        {
            return null;
        }
        return (width, height, rgba);

        void Pixel(byte[] row, int x, Span<byte> to)
        {
            int Sample(int channel) => depth switch
            {
                8 => row[x * channels + channel],
                16 => row[(x * channels + channel) * 2],
                _ => row[x * depth / 8] >> (8 - depth - x * depth % 8) & (1 << depth) - 1,
            };
            to[3] = 255;
            switch (kind)
            {
                case 3:
                    var index = Sample(0);
                    if (index * 3 + 2 < palette.Length)
                        palette.Span.Slice(index * 3, 3).CopyTo(to);
                    if (index < clear.Length)
                        to[3] = clear.Span[index];
                    break;
                case 0 or 4:
                    var grey = Sample(0);
                    if (kind == 4)
                        to[3] = (byte)Sample(1);
                    else if (clear.Length >= 2 && BinaryPrimitives.ReadUInt16BigEndian(clear.Span) == (depth == 16 ? row[x * 2] << 8 | row[x * 2 + 1] : grey))
                        to[3] = 0;
                    to[0] = to[1] = to[2] = (byte)(depth < 8 ? grey * 255 / ((1 << depth) - 1) : grey);
                    break;
                default:
                    (to[0], to[1], to[2]) = ((byte)Sample(0), (byte)Sample(1), (byte)Sample(2));
                    if (kind == 6)
                        to[3] = (byte)Sample(3);
                    else if (clear.Length >= 6 && depth == 8 && clear.Span[1] == to[0] && clear.Span[3] == to[1] && clear.Span[5] == to[2])
                        to[3] = 0;
                    break;
            }
        }
    }

    static int Paeth(int a, int b, int c)
    {
        var p = a + b - c;
        var (pa, pb, pc) = (Math.Abs(p - a), Math.Abs(p - b), Math.Abs(p - c));
        return pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
    }

    public static string DataUri(int width, int height, byte[] rgba) =>
        "data:image/png;base64," + Convert.ToBase64String(Encode(width, height, rgba));

    static void Chunk(Stream output, string type, ReadOnlySpan<byte> data)
    {
        Span<byte> length = stackalloc byte[4];
        BinaryPrimitives.WriteInt32BigEndian(length, data.Length);
        output.Write(length);
        var typeBytes = System.Text.Encoding.ASCII.GetBytes(type);
        output.Write(typeBytes);
        output.Write(data);
        var crc = 0xFFFFFFFFu;
        foreach (var b in typeBytes) crc = CrcTable[(crc ^ b) & 0xFF] ^ (crc >> 8);
        foreach (var b in data) crc = CrcTable[(crc ^ b) & 0xFF] ^ (crc >> 8);
        Span<byte> crcBytes = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32BigEndian(crcBytes, crc ^ 0xFFFFFFFF);
        output.Write(crcBytes);
    }

    static uint[] BuildCrcTable()
    {
        var table = new uint[256];
        for (uint n = 0; n < 256; n++)
        {
            var c = n;
            for (var k = 0; k < 8; k++)
                c = (c & 1) != 0 ? 0xEDB88320 ^ (c >> 1) : c >> 1;
            table[n] = c;
        }
        return table;
    }
}
