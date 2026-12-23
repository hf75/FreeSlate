using System.Buffers.Binary;
using System.IO.Compression;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The pictures of a workbook's drawings, each once ([MS-ODRAW] 2.2.20): shapes name them by their numbers, from one. The
/// format holds PNG, JPEG and the bits of bitmaps as they are and metafiles packed; other pictures become PNG, as Excel
/// turns them.
/// </summary>
sealed class PictureStore
{
    const ushort Container = 0xF001, Entry = 0xF007, Emf = 0xF01A, Wmf = 0xF01B, Pict = 0xF01C, Jpeg = 0xF01D, Png = 0xF01E, Bits = 0xF01F;

    /// <summary>The kinds of pictures as the entries of the store name them.</summary>
    const int KindEmf = 2, KindWmf = 3, KindPict = 4, KindJpeg = 5, KindPng = 6, KindBits = 7;

    /// <summary>The largest picture taken apart, in bytes: what is larger stays out of the store.</summary>
    const int Largest = 256 << 20;

    sealed class Picture(byte[] id, int kind, byte[] record)
    {
        public readonly byte[] Id = id;
        public readonly int Kind = kind;

        /// <summary>The picture's record, with its header.</summary>
        public readonly byte[] Record = record;
        public int Uses;
    }

    readonly List<Picture> pictures = [];
    readonly Dictionary<string, int> numbers = [];

    public int Count => pictures.Count;

    /// <summary>The number of a picture, which one more shape uses now; 0 for one the format cannot hold and nothing here turns into one it can.</summary>
    public int Add(byte[] data)
    {
        if (data.Length is 0 or > Largest)
            return 0;
        var id = ManagedCrypto.Md5(data);
        var key = Convert.ToHexString(id);
        if (!numbers.TryGetValue(key, out var number))
        {
            var picture = Known(data, id);
            if (picture != null)
                pictures.Add(picture);
            number = picture == null ? 0 : pictures.Count;
            numbers[key] = number;
        }
        if (number > 0)
            pictures[number - 1].Uses++;
        return number;
    }

    /// <summary>The record of a picture that stands where it is used and not in a store; null for one the format cannot hold.</summary>
    public static byte[]? Alone(byte[] data) => data.Length is 0 or > Largest ? null : Known(data, ManagedCrypto.Md5(data))?.Record;

    static Picture? Known(byte[] data, byte[] id)
    {
        try
        {
            return Read(data, id);
        }
        catch (Exception e) when (e is InvalidDataException or FormatException or ArgumentException or IndexOutOfRangeException or OverflowException or NotSupportedException)
        {
            return null;
        }
    }

    /// <summary>The record of a picture; null for a kind that is not known.</summary>
    static Picture? Read(byte[] data, byte[] id)
    {
        // Metafiles stand packed in some files.
        if (data is [0x1F, 0x8B, ..])
            data = Unpacked(data);
        switch (data)
        {
            case [0x89, 0x50, 0x4E, 0x47, ..]:
                return new Picture(id, KindPng, Bitmap(Png, 0x6E0, id, data));
            case [0xFF, 0xD8, ..]:
                return new Picture(id, KindJpeg, Bitmap(Jpeg, 0x46A, id, data));
            // The bits of a bitmap without the header of its file: what lines are patterned with.
            case [0x28, 0x00, 0x00, 0x00, ..] when data.Length > 40:
                return new Picture(id, KindBits, Bitmap(Bits, 0x7A8, id, data));
            case [0x01, 0x00, 0x00, 0x00, ..] when data.Length >= 88 && BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(40)) == 0x464D4520:
            {
                // Its header says its bounds, and its size in hundredths of a millimeter.
                int At(int at) => BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(at));
                return new Picture(id, KindEmf, Metafile(Emf, 0x3D4, id, data, (At(8), At(12), At(16), At(20)), ((long)At(32) - At(24)) * 360, ((long)At(36) - At(28)) * 360));
            }
            case [0xD7, 0xCD, 0xC6, 0x9A, ..] when data.Length > 22:
            {
                // The header before a placeable metafile says its bounds and how many of its units an inch has.
                int At(int at) => BinaryPrimitives.ReadInt16LittleEndian(data.AsSpan(at));
                var inch = Math.Max(1, (int)BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(14)));
                return new Picture(id, KindWmf, Metafile(Wmf, 0x216, id, data.AsSpan(22), (At(6), At(8), At(10), At(12)), (At(10) - At(6)) * 914_400L / inch, (At(12) - At(8)) * 914_400L / inch));
            }
            case [0x01 or 0x02, 0x00, 0x09, 0x00, ..]:
                // Without such a header nothing says a size; the shape has one.
                return new Picture(id, KindWmf, Metafile(Wmf, 0x216, id, data, (0, 0, 1000, 1000), 914_400, 914_400));
        }
        if (IsPict(data))
        {
            // The file starts with 512 bytes of nothing; the picture's own frame follows its size, in points.
            int At(int at) => BinaryPrimitives.ReadInt16BigEndian(data.AsSpan(at));
            var (top, left, bottom, right) = (At(514), At(516), At(518), At(520));
            return new Picture(id, KindPict, Metafile(Pict, 0x542, id, data.AsSpan(512), (left, top, right, bottom), (right - left) * 12_700L, (bottom - top) * 12_700L));
        }
        return Pixels(data) is { } png ? new Picture(id, KindPng, Bitmap(Png, 0x6E0, id, png)) : null;
    }

    /// <summary>Whether data is a PICT file of its second version: after its size and frame it says that it is one.</summary>
    static bool IsPict(byte[] data) => data.Length > 530 && data.AsSpan(0, 8).IndexOfAnyExcept((byte)0) < 0 && data[522] == 0 && data[523] == 0x11 && data[524] == 2 && data[525] == 0xFF;

    /// <summary>A picture of pixels of another kind as PNG; null where it cannot be read.</summary>
    static byte[]? Pixels(byte[] data)
    {
        if (Gif.IsGif(data))
            return Gif.Decode(data) is { } gif ? Metafiles.Png.Encode(gif.Width, gif.Height, gif.Rgba) : null;
        if (Tiff.IsTiff(data))
            return Tiff.ToPng(data);
        if (JpegXr.IsJpegXr(data))
            return JpegXr.ToPng(data);
        if (data is [0x42, 0x4D, ..] && data.Length > 26)
        {
            var bits = BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(10));
            if (bits <= 14 || bits > data.Length)
                return null;
            return Dib.Decode(data.AsSpan(14, bits - 14), data.AsSpan(bits)) is { Rgba: { } rgba } bitmap ? Metafiles.Png.Encode(bitmap.Width, bitmap.Height, rgba) : null;
        }
        return null;
    }

    static byte[] Unpacked(byte[] data)
    {
        using var output = new MemoryStream();
        using var stream = new GZipStream(new MemoryStream(data, false), CompressionMode.Decompress);
        var buffer = new byte[81920];
        for (int read; (read = stream.Read(buffer)) > 0;)
        {
            if (output.Length + read > Largest)
                throw new InvalidDataException("The metafile is too large.");
            output.Write(buffer, 0, read);
        }
        return output.ToArray();
    }

    /// <summary>The record of a picture kept as its file is: what it is known by, a mark without meaning, the file.</summary>
    static byte[] Bitmap(ushort record, int instance, byte[] id, ReadOnlySpan<byte> data) =>
        new BiffWriter().U16(instance << 4).U16(record).I32(17 + data.Length).Bytes(id).U8(0xFF).Bytes(data).ToArray();

    /// <summary>The record of a metafile: what it is known by, its length, bounds and size in EMU, and the file packed ([MS-ODRAW] 2.2.31).</summary>
    static byte[] Metafile(ushort record, int instance, byte[] id, ReadOnlySpan<byte> data, (int Left, int Top, int Right, int Bottom) bounds, long width, long height)
    {
        using var packed = new MemoryStream();
        using (var stream = new ZLibStream(packed, CompressionLevel.Optimal, leaveOpen: true))
            stream.Write(data);
        static int Size(long emu) => (int)Math.Clamp(Math.Abs(emu), 0, int.MaxValue);
        return new BiffWriter().U16(instance << 4).U16(record).I32(50 + (int)packed.Length).Bytes(id)
            .I32(data.Length).I32(bounds.Left).I32(bounds.Top).I32(bounds.Right).I32(bounds.Bottom).I32(Size(width)).I32(Size(height)).I32((int)packed.Length)
            .U8(0).U8(0xFE).Bytes(packed.GetBuffer().AsSpan(0, (int)packed.Length)).ToArray();
    }

    /// <summary>Writes the store: for each picture its kind, what it is known by, how many shapes use it, and the picture.</summary>
    public void Write(BiffWriter output)
    {
        if (pictures.Count == 0)
            return;
        output.U16(pictures.Count << 4 | 0xF).U16(Container).I32(pictures.Sum(p => 44 + p.Record.Length));
        foreach (var picture in pictures)
        {
            // The kind for the Macintosh is PICT for a metafile.
            output.U16(picture.Kind << 4 | 2).U16(Entry).I32(36 + picture.Record.Length);
            output.U8(picture.Kind).U8(picture.Kind is KindEmf or KindWmf ? KindPict : picture.Kind).Bytes(picture.Id).U16(0xFF);
            output.I32(picture.Record.Length).I32(picture.Uses).I32(0).I32(0).Bytes(picture.Record);
        }
    }
}
