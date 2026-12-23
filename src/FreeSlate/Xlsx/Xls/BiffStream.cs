using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The records of a BIFF stream ([MS-XLS] 2.1.4): a type and the length of the data, then the data. A record holds
/// 8,224 bytes at most; what is longer goes on in Continue records right after it, which <see cref="Read"/> joins to
/// the record, keeping where each began: characters of a string that go on in a Continue record start there with a
/// byte of their own that says how they are stored.
/// </summary>
sealed class BiffStream(byte[] data)
{
    /// <summary>Where the next record starts.</summary>
    public int Position { get; set; }

    public int Length => data.Length;

    public byte[] Data => data;

    /// <summary>The next record with what Continue records add to it; false at the stream's end.</summary>
    /// <exception cref="InvalidDataException">A record runs past the stream's end.</exception>
    public bool Read(BiffRecord record, bool join = true)
    {
        if (Position + 4 > data.Length)
            return false;
        var type = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(Position));
        var size = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(Position + 2));
        var start = Position + 4;
        if (start + size > data.Length)
        {
            // A last record cut short: what there is of it.
            size = (ushort)(data.Length - start);
        }
        record.Type = type;
        record.Offset = Position;
        Position = start + size;
        if (!join || !Continues(Position))
        {
            record.Set(data, start, size, null);
            return true;
        }
        // Continue records: their data joined behind the record's.
        var joined = new MemoryStream(size * 2);
        joined.Write(data, start, size);
        var breaks = new List<int>();
        while (Continues(Position))
        {
            var length = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(Position + 2));
            var at = Position + 4;
            length = (ushort)Math.Min(length, data.Length - at);
            if (BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(Position)) == ContinueFrt)
            {
                // The data of a ContinueFrt record follows a header of its own ([MS-XLS] 2.4.60, FrtHeaderOld, 4 bytes).
                var header = Math.Min(4, (int)length);
                at += header;
                length -= (ushort)header;
            }
            breaks.Add((int)joined.Length);
            joined.Write(data, at, length);
            Position = at + length;
        }
        record.Set(joined.GetBuffer(), 0, (int)joined.Length, breaks.ToArray());
        return true;
    }

    /// <summary>The type of the record at the reader's place without reading it; -1 at the end.</summary>
    public int PeekType() => Position + 4 <= data.Length ? BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(Position)) : -1;

    /// <summary>The most bytes a record of BIFF8 holds; what is longer goes on in Continue records.</summary>
    public const int MostData = 8224;

    const ushort ContinueFrt = 0x0812;

    /// <summary>Whether a Continue record stands there, or a ContinueFrt record, which goes on with the records of newer features.</summary>
    bool Continues(int at) => at + 4 <= data.Length && BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at)) is Rt.Continue or ContinueFrt;
}

/// <summary>A record's data and a place in it, read in the little-endian order of the format.</summary>
sealed class BiffRecord
{
    /// <summary>
    /// The code page of the strings of a file older than BIFF8: their characters are bytes, without the byte of flags
    /// before them that says how BIFF8 stores its own. Null for BIFF8.
    /// </summary>
    public Encoding? CodePage;

    byte[] buffer = [];
    int start;
    int[]? breaks;

    public ushort Type;

    /// <summary>Where the record's header stands in the stream.</summary>
    public int Offset;

    public int Length { get; private set; }

    /// <summary>The place in the data the next read starts at.</summary>
    public int Position;

    public int Remaining => Length - Position;

    internal void Set(byte[] bytes, int offset, int length, int[]? continued)
    {
        buffer = bytes;
        start = offset;
        Length = length;
        breaks = continued is { Length: > 0 } ? continued : null;
        Position = 0;
    }

    /// <summary>A record of the bytes given, for structures read out of other data (a drawing's records, a formula).</summary>
    public static BiffRecord Over(byte[] bytes, int offset = 0, int length = -1)
    {
        var record = new BiffRecord();
        record.Set(bytes, offset, length < 0 ? bytes.Length - offset : length, null);
        return record;
    }

    /// <summary>The record's data as a span (of the record alone and its Continue records joined).</summary>
    public ReadOnlySpan<byte> Span => buffer.AsSpan(start, Length);

    public byte[] ToArray() => Span.ToArray();

    InvalidDataException Short() => new($"Record 0x{Type:X4} at {Offset} is shorter than its contents.");

    void Need(int count)
    {
        if (count < 0 || Position + count > Length)
            throw Short();
    }

    public byte U8()
    {
        Need(1);
        return buffer[start + Position++];
    }

    public ushort U16()
    {
        Need(2);
        var value = BinaryPrimitives.ReadUInt16LittleEndian(buffer.AsSpan(start + Position));
        Position += 2;
        return value;
    }

    public short I16() => (short)U16();

    public uint U32()
    {
        Need(4);
        var value = BinaryPrimitives.ReadUInt32LittleEndian(buffer.AsSpan(start + Position));
        Position += 4;
        return value;
    }

    public int I32() => (int)U32();

    public double F64()
    {
        Need(8);
        var value = BinaryPrimitives.ReadDoubleLittleEndian(buffer.AsSpan(start + Position));
        Position += 8;
        return value;
    }

    public ReadOnlySpan<byte> Bytes(int count)
    {
        Need(count);
        var span = buffer.AsSpan(start + Position, count);
        Position += count;
        return span;
    }

    public void Skip(int count)
    {
        Need(count);
        Position += count;
    }

    /// <summary>Peeks at a byte of the data without moving; -1 beyond its end.</summary>
    public int Peek(int at) => at >= 0 && at < Length ? buffer[start + at] : -1;

    /// <summary>The place where the data of the Continue record after a place starts; the record's length where none follows.</summary>
    public int NextBreak(int from)
    {
        if (breaks != null)
        {
            foreach (var at in breaks)
            {
                if (at > from)
                    return at;
            }
        }
        return Length;
    }

    /// <summary>Whether a Continue record's data starts at a place.</summary>
    bool IsBreak(int at) => breaks != null && System.Array.IndexOf(breaks, at) >= 0;


    /// <summary>An LPWideString: the count of characters (two bytes), then characters of two bytes each.</summary>
    public string XLUnicodeStringNoCchCounted()
    {
        var count = U16();
        if (count * 2 > Remaining)
            throw Short();
        return Encoding.Unicode.GetString(Bytes(count * 2));
    }

    /// <summary>
    /// Characters of a string ([MS-XLS] 2.5.293): one byte each (the low byte of characters up to U+00FF) or two. Where
    /// they go on in a Continue record, its first byte says anew how they are stored there; so it does where they start
    /// right at one.
    /// </summary>
    public string Chars(int count, bool wide)
    {
        if (count <= 0)
            return "";
        if (count > Remaining)
            throw Short();
        if (CodePage != null)
            return CodePage.GetString(Bytes(count));
        var text = new StringBuilder(count);
        while (count > 0)
        {
            if (IsBreak(Position))
                wide = (U8() & 1) != 0;
            var room = NextBreak(Position) - Position;
            var take = wide ? Math.Min(count, room / 2) : Math.Min(count, room);
            if (take <= 0)
                throw Short();
            var span = buffer.AsSpan(start + Position, take * (wide ? 2 : 1));
            if (wide)
            {
                for (var i = 0; i < take; i++)
                    text.Append((char)BinaryPrimitives.ReadUInt16LittleEndian(span[(i * 2)..]));
            }
            else
            {
                foreach (var b in span)
                    text.Append((char)b);
            }
            Position += span.Length;
            count -= take;
        }
        return text.ToString();
    }

    /// <summary>The byte that says how BIFF8 stores the characters after it; older files have none.</summary>
    bool Wide() => CodePage == null && (U8() & 1) != 0;

    /// <summary>An XLUnicodeString: the count of characters (two bytes), a byte of flags, the characters.</summary>
    public string XLUnicodeString()
    {
        var count = U16();
        return Chars(count, Wide());
    }

    /// <summary>A ShortXLUnicodeString: the count of characters (one byte), a byte of flags, the characters.</summary>
    public string ShortXLUnicodeString()
    {
        var count = U8();
        return Chars(count, Wide());
    }

    /// <summary>A string whose count of characters BIFF8 gives in two bytes and the versions before it in one (a number format, a header).</summary>
    public string XLUnicodeStringOnceShort() => CodePage == null ? XLUnicodeString() : ShortXLUnicodeString();

    /// <summary>An XLUnicodeStringNoCch: a byte of flags and the characters, their count given apart.</summary>
    public string XLUnicodeStringNoCch(int count) => count == 0 ? "" : Chars(count, Wide());
}
