using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// Writes the records of a BIFF8 stream ([MS-XLS] 2.1.4): a type, the length of the data, the data. A record holds 8,224
/// bytes at most; what is longer goes on in continuing records, whose kind depends on the record: Continue for those of
/// Excel 97, one of the later kinds with a header of its own for the records later versions added.
/// </summary>
sealed class BiffWriter
{
    /// <summary>The most bytes a record holds.</summary>
    public const int Largest = 8224;

    byte[] buffer = new byte[4096];
    int length, start = -1;
    ushort type;

    ushort continues;

    /// <summary>How many bytes the stream has; the place where the next record starts.</summary>
    public int Length => length;

    /// <summary>How many bytes of data the record being written has.</summary>
    public int Size => length - start - 4;

    public byte[] ToArray() => buffer.AsSpan(0, length).ToArray();

    public ReadOnlySpan<byte> Written => buffer.AsSpan(0, length);

    /// <summary>Forgets what is written; the room stays.</summary>
    public void Clear() => length = 0;

    Span<byte> Take(int count)
    {
        if (length + count > buffer.Length)
            Array.Resize(ref buffer, Math.Max(buffer.Length * 2, length + count));
        var span = buffer.AsSpan(length, count);
        length += count;
        return span;
    }

    /// <summary>
    /// Begins a record; what is longer than one record holds goes on in records of the kind given (Continue, unless the
    /// record is one of the later versions').
    /// </summary>
    public BiffWriter Begin(ushort type, ushort continues = Rt.Continue)
    {
        this.type = type;
        this.continues = continues;
        start = length;
        Take(4);
        return this;
    }

    /// <summary>Begins a record of the later versions, which starts with its type once more and ten bytes that say nothing here (FrtHeader).</summary>
    public BiffWriter BeginFuture(ushort type, ushort continues = Rt.ContinueFrt12) => Begin(type, continues).Header(type);

    /// <summary>
    /// Begins a record of the later versions that says which cells it is about (FrtRefHeader): programs that do not know
    /// it can move it with the cells.
    /// </summary>
    public BiffWriter BeginFuture(ushort type, in RangeRef cells, ushort continues = Rt.ContinueFrt12) => Begin(type, continues).Header(type, cells);

    /// <summary>The header of a later version's record: its type, no flags, no cells.</summary>
    public BiffWriter Header(ushort type) => U16(type).U16(0).U32(0).U32(0);

    /// <summary>The header of a later version's record that is about cells.</summary>
    public BiffWriter Header(ushort type, in RangeRef cells) =>
        U16(type).U16(1).U16(cells.Row).U16(cells.LastRow).U16(cells.Column).U16(cells.LastColumn);

    /// <summary>Ends the record: writes its type and length, and the records it goes on in.</summary>
    public void End()
    {
        var size = length - start - 4;
        if (size <= Largest)
        {
            BinaryPrimitives.WriteUInt16LittleEndian(buffer.AsSpan(start), type);
            BinaryPrimitives.WriteUInt16LittleEndian(buffer.AsSpan(start + 2), (ushort)size);
            start = -1;
            return;
        }
        var data = buffer.AsSpan(start + 4, size).ToArray();
        length = start;
        start = -1;
        Record(type, data.AsSpan(0, Largest));
        // The header a continuing record of the later versions starts with: twelve bytes, four for the oldest kind.
        var header = continues switch { Rt.Continue => 0, Rt.ContinueFrt => 4, _ => 12 };
        for (var at = Largest; at < size;)
        {
            var take = Math.Min(Largest - header, size - at);
            var span = Take(4 + header + take);
            span[..(4 + header)].Clear();
            BinaryPrimitives.WriteUInt16LittleEndian(span, continues);
            BinaryPrimitives.WriteUInt16LittleEndian(span[2..], (ushort)(header + take));
            if (header > 0)
                BinaryPrimitives.WriteUInt16LittleEndian(span[4..], continues);
            data.AsSpan(at, take).CopyTo(span[(4 + header)..]);
            at += take;
        }
    }


    /// <summary>How many bytes the record being written still takes.</summary>
    public int Room => Largest - Size;

    /// <summary>Ends the record and goes on in a continuing one.</summary>
    public void Next()
    {
        End();
        Begin(Rt.Continue);
    }

    /// <summary>A record of the data given, which fits into one.</summary>
    public void Record(ushort type, ReadOnlySpan<byte> data)
    {
        var span = Take(4 + data.Length);
        BinaryPrimitives.WriteUInt16LittleEndian(span, type);
        BinaryPrimitives.WriteUInt16LittleEndian(span[2..], (ushort)data.Length);
        data.CopyTo(span[4..]);
    }

    /// <summary>A record without data.</summary>
    public void Record(ushort type) => Record(type, []);

    /// <summary>A record of one number of two bytes, as most settings are.</summary>
    public void Record(ushort type, int value)
    {
        Span<byte> data = stackalloc byte[2];
        BinaryPrimitives.WriteUInt16LittleEndian(data, (ushort)value);
        Record(type, data);
    }

    /// <summary>A record of a yes or no.</summary>
    public void Record(ushort type, bool value) => Record(type, value ? 1 : 0);

    /// <summary>A record of a number with a fraction.</summary>
    public void Record(ushort type, double value)
    {
        Span<byte> data = stackalloc byte[8];
        BinaryPrimitives.WriteDoubleLittleEndian(data, value);
        Record(type, data);
    }

    /// <summary>Records written elsewhere, as they are.</summary>
    public void Append(ReadOnlySpan<byte> records) => records.CopyTo(Take(records.Length));

    public BiffWriter U8(int value)
    {
        Take(1)[0] = (byte)value;
        return this;
    }

    public BiffWriter U16(int value)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(Take(2), (ushort)value);
        return this;
    }

    public BiffWriter U32(uint value)
    {
        BinaryPrimitives.WriteUInt32LittleEndian(Take(4), value);
        return this;
    }

    public BiffWriter I32(int value) => U32((uint)value);

    public BiffWriter F64(double value)
    {
        BinaryPrimitives.WriteDoubleLittleEndian(Take(8), value);
        return this;
    }

    public BiffWriter Bytes(ReadOnlySpan<byte> bytes)
    {
        bytes.CopyTo(Take(bytes.Length));
        return this;
    }

    public BiffWriter Zeros(int count)
    {
        Take(count).Clear();
        return this;
    }

    /// <summary>Puts a number of two bytes at a place written before.</summary>
    public void PutU16(int at, int value) => BinaryPrimitives.WriteUInt16LittleEndian(buffer.AsSpan(at), (ushort)value);

    /// <summary>A number of four bytes that is written already.</summary>
    public int I32At(int at) => BinaryPrimitives.ReadInt32LittleEndian(buffer.AsSpan(at));

    /// <summary>Puts a number of four bytes at a place written before.</summary>
    public void PutI32(int at, int value) => BinaryPrimitives.WriteInt32LittleEndian(buffer.AsSpan(at), value);

    /// <summary>Whether every character of a text has a code of one byte: such texts are stored with one byte each.</summary>
    public static bool IsNarrow(ReadOnlySpan<char> text) => !text.ContainsAnyExceptInRange('\0', '\u00FF');

    /// <summary>The characters of a text, one byte each or two.</summary>
    public BiffWriter Characters(ReadOnlySpan<char> text, bool wide)
    {
        if (wide)
        {
            var span = Take(text.Length * 2);
            for (var i = 0; i < text.Length; i++)
                BinaryPrimitives.WriteUInt16LittleEndian(span[(i * 2)..], text[i]);
        }
        else
        {
            var span = Take(text.Length);
            for (var i = 0; i < text.Length; i++)
                span[i] = (byte)text[i];
        }
        return this;
    }

    /// <summary>A text with the count of its characters in two bytes, a byte that says how they are stored, and the characters (XLUnicodeString).</summary>
    public BiffWriter Text(ReadOnlySpan<char> text)
    {
        U16(text.Length);
        return Uncounted(text);
    }

    /// <summary>A text with the count of its characters in one byte (ShortXLUnicodeString), always stored with two bytes each where asked for.</summary>
    public BiffWriter ShortText(ReadOnlySpan<char> text, bool wide = false)
    {
        U8(text.Length);
        wide |= !IsNarrow(text);
        return U8(wide ? 1 : 0).Characters(text, wide);
    }

    /// <summary>A text whose count of characters stands elsewhere: the byte that says how they are stored, and the characters (XLUnicodeStringNoCch).</summary>
    public BiffWriter Uncounted(ReadOnlySpan<char> text)
    {
        var wide = !IsNarrow(text);
        return U8(wide ? 1 : 0).Characters(text, wide);
    }

    /// <summary>A text as the later versions write it: the count of its characters in two bytes and the characters with two bytes each (LPWideString).</summary>
    public BiffWriter WideText(ReadOnlySpan<char> text) => U16(text.Length).Characters(text, true);
}
