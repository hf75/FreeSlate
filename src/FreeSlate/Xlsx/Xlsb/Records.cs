using System.Buffers;
using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// Reads the records of a binary part one after the other ([MS-XLSB] 2.1.4): each is its type in one or two bytes, its
/// length in one to four, seven bits to a byte with the high bit saying that another follows, and that many bytes of
/// data. A record that does not fit into the part is the end of a damaged part.
/// </summary>
sealed class RecordReader(byte[] bytes)
{
    int at;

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
        return Encoding.Unicode.GetString(Take((int)count * 2));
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
    public string Characters(int count) => count == 0 ? "" : Encoding.Unicode.GetString(Take(checked(count * 2)));
}

/// <summary>
/// Writes the records of a binary part: <see cref="Start"/> begins a record, the field methods add its data, and
/// <see cref="End"/> writes it with its header.
/// </summary>
sealed class RecordWriter
{
    readonly ArrayBufferWriter<byte> output = new(1 << 16);
    readonly ArrayBufferWriter<byte> data = new(1 << 10);
    int type = -1;

    public int Length => output.WrittenCount;

    public byte[] ToArray() => output.WrittenSpan.ToArray();

    /// <summary>Begins a record of a type; the one begun before has to be ended.</summary>
    public RecordWriter Start(int recordType)
    {
        if (type >= 0)
            throw new InvalidOperationException($"The record of type {type} was not ended.");
        type = recordType;
        data.Clear();
        return this;
    }

    /// <summary>Writes the record begun last.</summary>
    public void End()
    {
        if (type < 0)
            throw new InvalidOperationException("No record was begun.");
        Header(type, data.WrittenCount);
        output.Write(data.WrittenSpan);
        type = -1;
    }

    /// <summary>A record without data.</summary>
    public void Empty(int recordType) => Start(recordType).End();

    /// <summary>A record whose data is ready.</summary>
    public void Record(int recordType, ReadOnlySpan<byte> bytes)
    {
        Header(recordType, bytes.Length);
        output.Write(bytes);
    }

    /// <summary>A whole record as it was read, header and data.</summary>
    public void Raw(ReadOnlySpan<byte> record) => output.Write(record);

    void Header(int recordType, int length)
    {
        var span = output.GetSpan(6);
        var n = 0;
        if (recordType < 0x80)
            span[n++] = (byte)recordType;
        else
        {
            span[n++] = (byte)(recordType & 0x7F | 0x80);
            span[n++] = (byte)(recordType >> 7);
        }
        var rest = (uint)length;
        do
        {
            var b = (byte)(rest & 0x7F);
            rest >>= 7;
            span[n++] = rest != 0 ? (byte)(b | 0x80) : b;
        }
        while (rest != 0);
        output.Advance(n);
    }

    /// <summary>The bytes of the record begun last so far: what a field written later counts back to.</summary>
    public int Written => data.WrittenCount;

    public RecordWriter U8(int value)
    {
        data.GetSpan(1)[0] = (byte)value;
        data.Advance(1);
        return this;
    }

    public RecordWriter U16(int value)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(data.GetSpan(2), (ushort)value);
        data.Advance(2);
        return this;
    }

    public RecordWriter I32(int value)
    {
        BinaryPrimitives.WriteInt32LittleEndian(data.GetSpan(4), value);
        data.Advance(4);
        return this;
    }

    public RecordWriter U32(uint value)
    {
        BinaryPrimitives.WriteUInt32LittleEndian(data.GetSpan(4), value);
        data.Advance(4);
        return this;
    }

    public RecordWriter F64(double value)
    {
        BinaryPrimitives.WriteDoubleLittleEndian(data.GetSpan(8), value);
        data.Advance(8);
        return this;
    }

    public RecordWriter Bytes(ReadOnlySpan<byte> bytes)
    {
        data.Write(bytes);
        return this;
    }

    public RecordWriter Zeros(int count)
    {
        data.GetSpan(count)[..count].Clear();
        data.Advance(count);
        return this;
    }

    /// <summary>An XLWideString: the count of the characters, then the characters.</summary>
    public RecordWriter Text(string text)
    {
        I32(text.Length);
        return Characters(text);
    }

    /// <summary>An XLNullableWideString: no text is the count 0xFFFFFFFF.</summary>
    public RecordWriter NullableText(string? text) => text == null ? U32(uint.MaxValue) : Text(text);

    /// <summary>Characters alone, without their count.</summary>
    public RecordWriter Characters(string text)
    {
        var bytes = text.Length * 2;
        Encoding.Unicode.GetBytes(text, data.GetSpan(bytes));
        data.Advance(bytes);
        return this;
    }

    /// <summary>Overwrites four bytes of the record begun last at a place (a count known only once what it counts is written).</summary>
    public void Patch(int at, int value)
    {
        var span = data.WrittenSpan;
        if (at < 0 || at + 4 > span.Length)
            throw new ArgumentOutOfRangeException(nameof(at));
        // ArrayBufferWriter gives no writable view of what is written: the bytes are rewritten through a copy.
        var copy = span.ToArray();
        BinaryPrimitives.WriteInt32LittleEndian(copy.AsSpan(at), value);
        data.Clear();
        data.Write(copy);
    }
}
