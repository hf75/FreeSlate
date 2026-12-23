using System.Buffers.Binary;
using System.IO.Compression;
using FreeSlate.Metafiles;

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
            0xF01F => Bitmap(bytes),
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

    /// <summary>The picture of an object of Excel 5.0 and 95: 2 a metafile of Windows behind eight bytes on its size, 9 a bitmap; 14 is the clipboard's number of a metafile of 32 bits.</summary>
    /// <param name="system">1 for Windows, 2 for a Macintosh, whose pictures are of a kind of their own.</param>
    public static ArtPicture? Older(ReadOnlySpan<byte> data, int format, int system)
    {
        if (format == 9)
            return Bitmap(data.ToArray());
        if (format != 2 || data.Length < 8)
            return null;
        if (system == 2)
            return new ArtPicture([.. new byte[512], .. data], "pict");
        var picture = data[8..];
        return new ArtPicture(Placeable(picture.ToArray(), Bounds(data, picture)), "wmf");
    }

    /// <summary>
    /// The head <see cref="Placeable"/> asks for, of a metafile that has none: the window the metafile opens itself, 96 of its units to an
    /// inch, as Excel writes it (measured); where it opens none, the size told before it in hundredths of a millimeter.
    /// </summary>
    static byte[] Bounds(ReadOnlySpan<byte> size, ReadOnlySpan<byte> metafile)
    {
        var head = new byte[34];
        void Put(int at, int value) => BinaryPrimitives.WriteInt32LittleEndian(head.AsSpan(at), value);
        int left = 0, top = 0, width = 0, height = 0;
        // Records behind a head of 18 bytes: the number of words, a function, its arguments, the last one first.
        for (var at = 18; at + 6 <= metafile.Length;)
        {
            var words = BinaryPrimitives.ReadUInt32LittleEndian(metafile[at..]);
            var function = BinaryPrimitives.ReadUInt16LittleEndian(metafile[(at + 4)..]);
            if (words < 3 || words > (metafile.Length - at) / 2)
                break;
            if (words >= 5 && function is 0x020B or 0x020C)
            {
                var (down, across) = (BinaryPrimitives.ReadInt16LittleEndian(metafile[(at + 6)..]), BinaryPrimitives.ReadInt16LittleEndian(metafile[(at + 8)..]));
                if (function == 0x020B)
                    (left, top) = (across, down);
                else
                {
                    (width, height) = (across, down);
                    break;
                }
            }
            at += (int)words * 2;
        }
        var inch = 96;
        if (width == 0 || height == 0)
            (left, top, width, height, inch) = (0, 0, BinaryPrimitives.ReadInt16LittleEndian(size[2..]), BinaryPrimitives.ReadInt16LittleEndian(size[4..]), 2540);
        Put(4, left);
        Put(8, top);
        Put(12, left + width);
        Put(16, top + height);
        Put(20, (int)Math.Min(Math.Abs((long)width) * 914400 / inch, int.MaxValue));
        return head;
    }

    /// <summary>The most points a bitmap may have to become a PNG; a larger one stays as it is.</summary>
    const int MostPoints = 1 << 24;

    /// <summary>A bitmap as a PNG, which is what Excel makes of one; one that is packed or has another head stays a bitmap.</summary>
    public static ArtPicture? Bitmap(byte[] data)
    {
        if (BitmapFile(data) is not { } file)
            return null;
        var bitmap = file.AsSpan(14);
        var points = BinaryPrimitives.ReadInt32LittleEndian(file.AsSpan(10)) - 14;
        var head = BinaryPrimitives.ReadInt32LittleEndian(bitmap);
        if (points < 12 || points > bitmap.Length)
            return new ArtPicture(file, "bmp");
        var (width, height, bits, packed) = head == 12
            ? (BinaryPrimitives.ReadUInt16LittleEndian(bitmap[4..]), Math.Abs((long)BinaryPrimitives.ReadInt16LittleEndian(bitmap[6..])), BinaryPrimitives.ReadUInt16LittleEndian(bitmap[10..]), 0)
            : (BinaryPrimitives.ReadInt32LittleEndian(bitmap[4..]), Math.Abs((long)BinaryPrimitives.ReadInt32LittleEndian(bitmap[8..])), BinaryPrimitives.ReadUInt16LittleEndian(bitmap[14..]), BinaryPrimitives.ReadInt32LittleEndian(bitmap[16..]));
        // Every row of points must be there, each filled up to four bytes.
        if (packed is not (0 or 3) || width <= 0 || height <= 0 || width * height > MostPoints || ((long)width * bits + 31) / 32 * 4 * height > bitmap.Length - points)
            return new ArtPicture(file, "bmp");
        return Dib.Decode(bitmap[..points], bitmap[points..]) is { Rgba: { } rgba } picture ? new ArtPicture(Png.Encode(picture.Width, picture.Height, rgba), "png") : new ArtPicture(file, "bmp");
    }

    /// <summary>A bitmap without the head of its file, with it: how large it is and where its points begin.</summary>
    static byte[]? BitmapFile(byte[] data)
    {
        if (data is [(byte)'B', (byte)'M', ..])
            return data.Length >= 26 + 14 ? data : null;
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
