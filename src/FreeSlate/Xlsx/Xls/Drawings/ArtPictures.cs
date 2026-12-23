using System.Buffers.Binary;
using System.IO.Compression;

namespace FreeSlate.Xlsx.Xls;

/// <summary>A picture as a part of a package holds it: the bytes of its file and what kind that is.</summary>
sealed record ArtPicture(byte[] Bytes, string Extension)
{
    /// <summary>The name of the part, once one of the sheets shows the picture.</summary>
    public string? Part;

    public string ContentType => Extension switch
    {
        "jpeg" => "image/jpeg",
        "gif" => "image/gif",
        "emf" => "image/x-emf",
        "wmf" => "image/x-wmf",
        "pict" => "image/pict",
        "bmp" => "image/bmp",
        "tiff" => "image/tiff",
        _ => "image/png",
    };
}

/// <summary>What the drawings of a workbook share ([MS-ODRAW] 2.2.12): the store of pictures and what shapes have that do not say otherwise.</summary>
sealed class ArtGroup
{
    /// <summary>The pictures by their numbers, from one; null for a place in the store that holds none.</summary>
    public readonly List<ArtPicture?> Pictures = [];
    public readonly ArtProperties Defaults = new();

    /// <summary>The most bytes a metafile may have when unpacked.</summary>
    const int Largest = 1 << 28;

    public ArtPicture? Picture(int number) => number >= 1 && number <= Pictures.Count ? Pictures[number - 1] : null;

    public static ArtGroup Read(byte[]? data)
    {
        var group = new ArtGroup();
        if (data != null)
            group.Records(data, 0, data.Length, 0);
        return group;
    }

    void Records(byte[] data, int at, int end, int depth)
    {
        while (at + 8 <= end)
        {
            var kind = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at)) >> 4;
            var type = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at + 2));
            var start = at + 8;
            var length = (int)Math.Min(BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(at + 4)), end - start);
            switch (type)
            {
                case 0xF000 or 0xF001 when depth < 4:
                    Records(data, start, start + length, depth + 1);
                    break;
                case 0xF007:
                    Pictures.Add(Entry(data.AsSpan(start, length)));
                    break;
                case >= 0xF018 and <= 0xF117 when depth > 1:
                    // A store may also hold pictures without the record that names them.
                    Pictures.Add(Blip(data.AsSpan(at, length + 8)));
                    break;
                case 0xF00B or 0xF121 or 0xF122:
                    Defaults.Add(data.AsSpan(start, length), kind);
                    break;
            }
            at = start + length;
        }
    }

    /// <summary>An entry of the store ([MS-ODRAW] 2.2.32): 36 bytes about the picture, its name, the picture itself.</summary>
    static ArtPicture? Entry(ReadOnlySpan<byte> entry)
    {
        if (entry.Length < 36)
            return null;
        var at = 36 + entry[33];
        return at + 8 <= entry.Length ? Blip(entry[at..]) : null;
    }

    /// <summary>
    /// A picture ([MS-ODRAW] 2.2.23): one or two check sums of 16 bytes, for a metafile 34 bytes on its size and how it is
    /// packed, for others one byte, then its data.
    /// </summary>
    public static ArtPicture? Blip(ReadOnlySpan<byte> record)
    {
        if (record.Length < 8)
            return null;
        var kind = BinaryPrimitives.ReadUInt16LittleEndian(record) >> 4;
        var type = BinaryPrimitives.ReadUInt16LittleEndian(record[2..]);
        var length = (int)Math.Min(BinaryPrimitives.ReadUInt32LittleEndian(record[4..]), record.Length - 8);
        var body = record.Slice(8, length);
        // The odd numbers of a kind say that a second check sum follows.
        var sums = (kind & 1) != 0 ? 32 : 16;
        if (type is >= 0xF01A and <= 0xF01C)
        {
            if (body.Length < sums + 34)
                return null;
            var head = body.Slice(sums, 34);
            byte[] data;
            if (head[32] == 0)
            {
                if (Unpacked(body[(sums + 34)..].ToArray()) is not { } unpacked)
                    return null;
                data = unpacked;
            }
            else
                data = body[(sums + 34)..].ToArray();
            return type switch
            {
                0xF01A => new ArtPicture(data, "emf"),
                0xF01B => new ArtPicture(Placeable(data, head), "wmf"),
                _ => new ArtPicture([.. new byte[512], .. data], "pict"),
            };
        }
        if (body.Length < sums + 1)
            return null;
        var bytes = body[(sums + 1)..].ToArray();
        return type switch
        {
            0xF01D or 0xF02A => new ArtPicture(bytes, "jpeg"),
            // Moving pictures are stored under the number of PNG (measured: two of the test files').
            0xF01E => new ArtPicture(bytes, bytes is [(byte)'G', (byte)'I', (byte)'F', ..] ? "gif" : "png"),
            0xF01F => Bitmap(bytes) is { } bitmap ? new ArtPicture(bitmap, "bmp") : null,
            0xF029 => new ArtPicture(bytes, "tiff"),
            _ => null,
        };
    }

    static byte[]? Unpacked(byte[] packed)
    {
        try
        {
            using var stream = new ZLibStream(new MemoryStream(packed), CompressionMode.Decompress);
            using var result = new MemoryStream();
            var buffer = new byte[81920];
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0)
            {
                result.Write(buffer, 0, read);
                if (result.Length > Largest)
                    return null;
            }
            return result.ToArray();
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>
    /// A Windows metafile with the head that says where it is drawn and how large, as Excel puts before it ([MS-WMF]
    /// 2.3.2.3): the bounds the store tells, so many units to an inch that they have the size it tells (measured: 1,712
    /// units for 1,565,453 EMU are 1,000 to an inch).
    /// </summary>
    static byte[] Placeable(byte[] data, ReadOnlySpan<byte> head)
    {
        if (data.Length >= 4 && BinaryPrimitives.ReadUInt32LittleEndian(data) == 0x9AC6CDD7)
            return data;
        var result = new byte[22 + data.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(result, 0x9AC6CDD7);
        for (var i = 0; i < 4; i++)
            BinaryPrimitives.WriteInt16LittleEndian(result.AsSpan(6 + i * 2), (short)Math.Clamp(BinaryPrimitives.ReadInt32LittleEndian(head[(4 + i * 4)..]), short.MinValue, short.MaxValue));
        var width = (double)BinaryPrimitives.ReadInt32LittleEndian(head[12..]) - BinaryPrimitives.ReadInt32LittleEndian(head[4..]);
        var size = BinaryPrimitives.ReadInt32LittleEndian(head[20..]);
        var inch = size > 0 && width > 0 ? Math.Clamp(Math.Round(width * 914400 / size), 1, 32767) : 1000;
        BinaryPrimitives.WriteUInt16LittleEndian(result.AsSpan(14), (ushort)inch);
        ushort check = 0;
        for (var i = 0; i < 20; i += 2)
            check ^= BinaryPrimitives.ReadUInt16LittleEndian(result.AsSpan(i));
        BinaryPrimitives.WriteUInt16LittleEndian(result.AsSpan(20), check);
        data.CopyTo(result, 22);
        return result;
    }

    /// <summary>A bitmap without the head of its file, with it: how large it is and where its points begin.</summary>
    public static byte[]? Bitmap(byte[] data)
    {
        if (data is [(byte)'B', (byte)'M', ..])
            return data;
        if (data.Length < 12)
            return null;
        var head = BinaryPrimitives.ReadInt32LittleEndian(data);
        int bits, colors, entry;
        if (head == 12)
            (bits, colors, entry) = (BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(10)), 0, 3);
        else if (head >= 40 && data.Length >= 40)
        {
            (bits, colors, entry) = (BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(14)), BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(32)), 4);
            // Three masks say where the parts of a color are.
            if (head == 40 && BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(16)) == 3)
                head += 12;
        }
        else
            return null;
        if (colors is <= 0 or > 256)
            colors = bits is >= 1 and <= 8 ? 1 << bits : 0;
        var points = (long)head + colors * entry;
        if (points > data.Length)
            return null;
        var result = new byte[14 + data.Length];
        (result[0], result[1]) = ((byte)'B', (byte)'M');
        BinaryPrimitives.WriteInt32LittleEndian(result.AsSpan(2), result.Length);
        BinaryPrimitives.WriteInt32LittleEndian(result.AsSpan(10), 14 + (int)points);
        data.CopyTo(result, 14);
        return result;
    }
}
