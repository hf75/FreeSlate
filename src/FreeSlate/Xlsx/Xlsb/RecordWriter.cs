using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// Writes the records of a binary part one after the other ([MS-XLSB] 2.1.4), as <see cref="RecordReader"/> reads them:
/// the type in one or two bytes, the length in one to four, then the data.
/// </summary>
sealed class RecordWriter
{
    byte[] bytes;
    int count, begun = -1;

    public RecordWriter(int size = 4096) => bytes = new byte[size];

    /// <summary>How many bytes are written.</summary>
    public int Count => count;

    public ReadOnlySpan<byte> Written => bytes.AsSpan(0, count);

    public byte[] ToArray() => Written.ToArray();

    /// <summary>Begins a record: what is written next is its data, up to <see cref="End"/>.</summary>
    public RecordWriter Begin(int type)
    {
        if (begun >= 0)
            throw new InvalidOperationException("A record is open.");
        Ensure(8);
        if (type >= 128)
        {
            bytes[count++] = (byte)(type & 0x7F | 0x80);
            bytes[count++] = (byte)(type >> 7);
        }
        else
            bytes[count++] = (byte)type;
        // One byte for the length, which most records need no more of.
        bytes[count++] = 0;
        begun = count;
        return this;
    }

    public void End()
    {
        var length = count - begun;
        if (length < 128)
            bytes[begun - 1] = (byte)length;
        else
        {
            var more = length < 1 << 14 ? 1 : length < 1 << 21 ? 2 : length < 1 << 28 ? 3 : throw new InvalidDataException("A record is too long for the format.");
            Ensure(more);
            Buffer.BlockCopy(bytes, begun, bytes, begun + more, length);
            for (var i = 0; i <= more; i++)
                bytes[begun - 1 + i] = (byte)(length >> 7 * i & 0x7F | (i < more ? 0x80 : 0));
            count += more;
        }
        begun = -1;
    }

    /// <summary>A record without data.</summary>
    public RecordWriter Empty(int type)
    {
        Begin(type);
        End();
        return this;
    }

    /// <summary>Drops what was written since a count.</summary>
    public void Cut(int to) => count = to;

    void Ensure(int more)
    {
        if (count + more <= bytes.Length)
            return;
        var size = Math.Max((long)bytes.Length * 2, (long)count + more);
        if (count + (long)more > Array.MaxLength)
            throw new InvalidDataException("A part of the workbook is too large for the format.");
        Array.Resize(ref bytes, (int)Math.Min(size, Array.MaxLength));
    }

    Span<byte> Room(int size)
    {
        Ensure(size);
        var room = bytes.AsSpan(count, size);
        count += size;
        return room;
    }

    public RecordWriter U8(int value)
    {
        Ensure(1);
        bytes[count++] = (byte)value;
        return this;
    }

    public RecordWriter U16(int value)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(Room(2), (ushort)value);
        return this;
    }

    public RecordWriter I32(int value)
    {
        BinaryPrimitives.WriteInt32LittleEndian(Room(4), value);
        return this;
    }

    public RecordWriter U32(uint value)
    {
        BinaryPrimitives.WriteUInt32LittleEndian(Room(4), value);
        return this;
    }

    public RecordWriter F64(double value)
    {
        BinaryPrimitives.WriteDoubleLittleEndian(Room(8), value);
        return this;
    }

    public RecordWriter Bytes(ReadOnlySpan<byte> data)
    {
        data.CopyTo(Room(data.Length));
        return this;
    }

    public RecordWriter Zeros(int size)
    {
        Room(size).Clear();
        return this;
    }

    /// <summary>A text after the count of its characters in four bytes (XLWideString).</summary>
    public RecordWriter Text(ReadOnlySpan<char> text)
    {
        I32(text.Length);
        return Characters(text);
    }

    /// <summary>Characters without their count.</summary>
    public RecordWriter Characters(ReadOnlySpan<char> text)
    {
        Wide.Write(text, Room(text.Length * 2));
        return this;
    }

    /// <summary>A text or none, whose count is then 0xFFFFFFFF (XLNullableWideString).</summary>
    public RecordWriter NullableText(string? text) => text == null ? U32(uint.MaxValue) : Text(text);

    /// <summary>Puts a number written earlier in the record that is open to what it is by now.</summary>
    public void Set16(int at, int value) => BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(at), (ushort)value);

    /// <summary>A number written earlier in the record that is open.</summary>
    public int Get32(int at) => BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(at));

    /// <summary>Puts a number written earlier in the record that is open to what it is by now.</summary>
    public void Set32(int at, int value) => BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(at), value);
}
