using System.Buffers.Binary;
using System.Runtime.InteropServices;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// Reads the records of a binary part one after the other ([MS-XLSB] 2.1.4): each is its type in one or two bytes, its
/// length in one to four, seven bits to a byte with the high bit saying that another follows, and that many bytes of
/// data. A record that does not fit into the part is the end of a damaged part.
/// </summary>
sealed class RecordReader(byte[] bytes)
{
    int at;

    /// <summary>The part the records are read from.</summary>
    public byte[] Part => bytes;

    /// <summary>The type of the record read last.</summary>
    public int Type { get; private set; } = -1;

    /// <summary>Where the record read last begins in the part, its header included.</summary>
    public int Offset { get; private set; }

    /// <summary>Where the data of the record read last begins and how many bytes it has.</summary>
    public int Start { get; private set; }

    public int Length { get; private set; }

    /// <summary>The data of the record read last.</summary>
    public Fields Data => new(bytes.AsSpan(Start, Length));

    public ReadOnlySpan<byte> Bytes => bytes.AsSpan(Start, Length);

    /// <summary>The whole record read last, header and data.</summary>
    public ReadOnlySpan<byte> Whole => bytes.AsSpan(Offset, Start + Length - Offset);

    /// <summary>Reads the next record; false at the end of the part.</summary>
    /// <exception cref="InvalidDataException">The record does not fit into the part.</exception>
    public bool Read()
    {
        if (at >= bytes.Length)
        {
            Type = -1;
            return false;
        }
        Offset = at;
        var type = 0;
        for (var i = 0; ; i++)
        {
            if (at >= bytes.Length || i == 2)
                throw new InvalidDataException("A record's type is cut short.");
            var b = bytes[at++];
            type |= (b & 0x7F) << (7 * i);
            if ((b & 0x80) == 0)
                break;
        }
        var length = 0;
        for (var i = 0; ; i++)
        {
            if (at >= bytes.Length || i == 4)
                throw new InvalidDataException("A record's length is cut short.");
            var b = bytes[at++];
            length |= (b & 0x7F) << (7 * i);
            if ((b & 0x80) == 0)
                break;
        }
        if (length > bytes.Length - at)
            throw new InvalidDataException($"A record of type {type} is longer than its part.");
        (Type, Start, Length) = (type, at, length);
        at += length;
        return true;
    }

    /// <summary>Where the next record begins: what <see cref="Seek"/> takes to come back to it.</summary>
    public int Next => at;

    /// <summary>Whether the next record is of a type.</summary>
    public bool Follows(int type) => type < 0x80
        ? at < bytes.Length && bytes[at] == type
        : at + 1 < bytes.Length && bytes[at] == (type & 0x7F | 0x80) && bytes[at + 1] == type >> 7;

    /// <summary>Goes back to a record's beginning (an <see cref="Offset"/>): the next Read reads it again.</summary>
    public void Seek(int offset) => at = Math.Clamp(offset, 0, bytes.Length);
}

/// <summary>
/// The fields of a record's data, read from the front ([MS-XLSB] 2.5): little-endian integers and numbers, texts of
/// UTF-16 characters after their count. Reading beyond the end is the end of a damaged record.
/// </summary>
ref struct Fields(ReadOnlySpan<byte> data)
{
    readonly ReadOnlySpan<byte> data = data;
    int at;

    /// <summary>The bytes not read yet.</summary>
    public readonly int Left => data.Length - at;

    public readonly int Position => at;

    public readonly int Length => data.Length;

    public readonly ReadOnlySpan<byte> Rest => data[at..];

    static InvalidDataException Short() => new("A record is cut short.");

    ReadOnlySpan<byte> Take(int count)
    {
        if (count < 0 || count > data.Length - at)
            throw Short();
        var span = data.Slice(at, count);
        at += count;
        return span;
    }

    public void Skip(int count) => Take(count);

    public ReadOnlySpan<byte> Bytes(int count) => Take(count);

    public byte U8() => Take(1)[0];

    public ushort U16() => BinaryPrimitives.ReadUInt16LittleEndian(Take(2));

    public short I16() => BinaryPrimitives.ReadInt16LittleEndian(Take(2));

    public uint U32() => BinaryPrimitives.ReadUInt32LittleEndian(Take(4));

    public int I32() => BinaryPrimitives.ReadInt32LittleEndian(Take(4));

    public double F64() => BinaryPrimitives.ReadDoubleLittleEndian(Take(8));

    /// <summary>A count that has to fit into what is left of the record, each item taking at least the given bytes.</summary>
    public int Count(int itemBytes = 1)
    {
        var count = U32();
        if (count > (uint)Left / (uint)Math.Max(1, itemBytes))
            throw Short();
        return (int)count;
    }

    /// <summary>An XLWideString: the count of its characters (four bytes), then the characters.</summary>
    public string Text()
    {
        var count = U32();
        if (count > (uint)Left / 2)
            throw Short();
        return Wide.Read(Take((int)count * 2));
    }

    /// <summary>An XLNullableWideString: a text, or no text where its count is 0xFFFFFFFF.</summary>
    public string? NullableText()
    {
        if (Left >= 4 && BinaryPrimitives.ReadUInt32LittleEndian(data[at..]) == uint.MaxValue)
        {
            at += 4;
            return null;
        }
        return Text();
    }

    /// <summary>A text whose characters are counted in a field before it of the given size (an LPWideString counts with two bytes).</summary>
    public string Characters(int count) => count == 0 ? "" : Wide.Read(Take(checked(count * 2)));
}

/// <summary>The characters of the records' texts, two bytes each, as they are: half of a pair stays where it stands alone.</summary>
static class Wide
{
    public static string Read(ReadOnlySpan<byte> data)
    {
        if (BitConverter.IsLittleEndian)
            return new string(MemoryMarshal.Cast<byte, char>(data));
        var text = new char[data.Length / 2];
        for (var i = 0; i < text.Length; i++)
            text[i] = (char)BinaryPrimitives.ReadUInt16LittleEndian(data[(2 * i)..]);
        return new string(text);
    }

    public static void Write(ReadOnlySpan<char> text, Span<byte> to)
    {
        if (BitConverter.IsLittleEndian)
        {
            MemoryMarshal.AsBytes(text).CopyTo(to);
            return;
        }
        for (var i = 0; i < text.Length; i++)
            BinaryPrimitives.WriteUInt16LittleEndian(to[(2 * i)..], text[i]);
    }
}
