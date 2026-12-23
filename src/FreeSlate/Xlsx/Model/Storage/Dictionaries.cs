using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Text;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// The files *.dictionary ([MS-XLDM] 2.3.2.1): the distinct values of a column in the order of their numbers. Texts stand on pages, each packed
/// or not; so do bytes such as pictures, written as texts of Base64.
/// </summary>
static partial class Dictionaries
{
    // The kinds of dictionaries.
    const int Whole = 0, Real = 1, Texts = 2;

    // The marks around the texts of a page and what tells how its characters are packed.
    const uint PageBegins = 0xAABBCCDD, PageEnds = 0xABCDABCD, OneSet = 703121, SeveralSets = 703122;

    /// <summary>What precedes the values of a dictionary: the function of its index, the sizes of entries and bins, entries per bin, number of bins.</summary>
    const int IndexSize = 24;

    /// <summary>Reads the values of a dictionary, without the blank.</summary>
    /// <exception cref="InvalidDataException">The file is damaged.</exception>
    public static ModelValue[] Read(ModelType type, ReadOnlySpan<byte> file, StorageObject description)
    {
        var reader = new Bytes(file);
        var kind = reader.Int32();
        if (kind is Whole or Real)
        {
            reader.Take(IndexSize);
            var count = reader.Count();
            var size = reader.Int32();
            if (size != 8 && (size != 4 || kind != Whole))
                throw Damaged();
            var values = reader.Take(count, size);
            var result = new ModelValue[count];
            for (var i = 0; i < result.Length; i++)
            {
                result[i] = kind == Real ? Value(type, BinaryPrimitives.ReadDoubleLittleEndian(values[(i * 8)..]))
                    : Value(type, size == 8 ? BinaryPrimitives.ReadInt64LittleEndian(values[(i * 8)..]) : BinaryPrimitives.ReadInt32LittleEndian(values[(i * 4)..]));
            }
            return result;
        }
        if (kind != Texts)
            throw Damaged();
        if ((description.Number("DictionaryFlags", 1) & 1) != 0)
            reader.Take(IndexSize);
        return ReadTexts(type, reader);
    }

    /// <summary>A value of a column that keeps whole numbers: of money these are ten thousandths.</summary>
    public static ModelValue Value(ModelType type, long number) => type switch
    {
        ModelType.WholeNumber => ModelValue.Of(number),
        ModelType.Currency => ModelValue.OfMoney(number),
        ModelType.TrueFalse => ModelValue.Of(number != 0),
        ModelType.Date => ModelValue.OfDate(number),
        ModelType.DecimalNumber => ModelValue.Of((double)number),
        _ => throw Damaged(),
    };

    /// <summary>A value of a column that keeps floating-point numbers.</summary>
    public static ModelValue Value(ModelType type, double number) => type switch
    {
        ModelType.DecimalNumber => ModelValue.Of(number),
        ModelType.Date => ModelValue.OfDate(number),
        ModelType.WholeNumber => ModelValue.Of((long)number),
        ModelType.Currency => ModelValue.OfMoney((long)number),
        ModelType.TrueFalse => ModelValue.Of(number != 0),
        _ => throw Damaged(),
    };

    static ModelValue Value(ModelType type, string text)
    {
        if (type != ModelType.Binary)
            return type == ModelType.Text ? ModelValue.Of(text) : throw Damaged();
        var bytes = new byte[text.Length / 4 * 3 + 3];
        return Convert.TryFromBase64String(text, bytes, out var length) ? ModelValue.Of(bytes[..length]) : throw Damaged();
    }

    static ModelValue[] ReadTexts(ModelType type, Bytes reader)
    {
        var count = reader.Count();
        reader.Take(1 + 8); // whether a page is packed, and how long the longest text is
        var pages = reader.Count();
        // The places of the texts stand behind all pages.
        var texts = new List<(int First, int Count)>();
        var ahead = reader;
        for (var page = 0; page < pages; page++)
            texts.Add(SkipPage(ref ahead));
        if (ahead.Count() != count || ahead.Int32() != 8)
            throw Damaged();
        var places = ahead.Take(count, 8);

        var result = new ModelValue[count];
        var next = 0;
        foreach (var (first, amount) in texts)
        {
            if (first != next || amount > count - next)
                throw Damaged();
            next += amount;
            ReadPage(ref reader, places.Slice(first * 8, amount * 8), result.AsSpan(first, amount), type);
        }
        return next == count ? result : throw Damaged();
    }

    /// <summary>Goes past a page and tells which texts it has.</summary>
    static (int First, int Count) SkipPage(ref Bytes reader)
    {
        reader.Take(8 + 1); // what is asked again below; whether a text is missing
        int first = reader.Count(), count = reader.Count();
        var packed = reader.Byte() != 0;
        if (reader.UInt32() != PageBegins)
            throw Damaged();
        if (packed)
        {
            reader.Take(4);
            var mode = reader.UInt32();
            reader.Take(8 + (mode == OneSet ? 1 : 0) + 4 + Huffman.AlphabetSize);
        }
        else
            reader.Take(16);
        reader.Take(reader.Count());
        if (reader.UInt32() != PageEnds)
            throw Damaged();
        return (first, count);
    }

    static void ReadPage(ref Bytes reader, ReadOnlySpan<byte> places, Span<ModelValue> to, ModelType type)
    {
        reader.Take(8 + 1 + 8 + 8);
        var packed = reader.Byte() != 0;
        reader.Take(4);
        if (!packed)
        {
            reader.Take(16);
            // The texts one after the other, each with a zero behind it; its place is counted in characters.
            var text = MemoryMarshal.Cast<byte, char>(reader.Take(reader.Count()));
            for (var i = 0; i < to.Length; i++)
            {
                var at = BinaryPrimitives.ReadUInt32LittleEndian(places[(i * 8)..]);
                if (at >= (uint)text.Length || text[(int)at..].IndexOf('\0') is not (>= 0 and var length))
                    throw Damaged();
                to[i] = Value(type, new string(text.Slice((int)at, length)));
            }
        }
        else
        {
            var bits = reader.UInt32();
            var mode = reader.UInt32();
            if (mode is not (OneSet or SeveralSets))
                throw Damaged();
            reader.Take(8);
            var upper = mode == OneSet ? reader.Byte() : -1;
            reader.Take(4); // for how many bits a table is worth while
            var decoder = new Huffman(reader.Take(Huffman.AlphabetSize));
            var stream = reader.Take(reader.Count());
            if (bits > (stream.Length & ~1) * 8L)
                throw Damaged();
            for (var i = 0; i < to.Length; i++)
            {
                var at = BinaryPrimitives.ReadUInt32LittleEndian(places[(i * 8)..]);
                var end = i + 1 < to.Length ? BinaryPrimitives.ReadUInt32LittleEndian(places[(i * 8 + 8)..]) : bits;
                if (at > end || end > bits)
                    throw Damaged();
                to[i] = Value(type, decoder.Read(stream, at, end, upper));
            }
        }
        reader.Take(4);
    }

    internal static InvalidDataException Damaged() => new("A dictionary of the data model is damaged.");

    /// <summary>Reads numbers from the front of some bytes; at their end the file is damaged.</summary>
    ref struct Bytes(ReadOnlySpan<byte> bytes)
    {
        ReadOnlySpan<byte> rest = bytes;

        public ReadOnlySpan<byte> Take(int length)
        {
            if ((uint)length > (uint)rest.Length)
                throw Damaged();
            var taken = rest[..length];
            rest = rest[length..];
            return taken;
        }

        public ReadOnlySpan<byte> Take(int count, int size) => count <= rest.Length / size ? Take(count * size) : throw Damaged();

        public byte Byte() => Take(1)[0];
        public int Int32() => BinaryPrimitives.ReadInt32LittleEndian(Take(4));
        public uint UInt32() => BinaryPrimitives.ReadUInt32LittleEndian(Take(4));

        /// <summary>A number of 64 bits that counts something of the file: bytes, texts, pages.</summary>
        public int Count() => BinaryPrimitives.ReadUInt64LittleEndian(Take(8)) is <= int.MaxValue and var count ? (int)count : throw Damaged();
    }
}
