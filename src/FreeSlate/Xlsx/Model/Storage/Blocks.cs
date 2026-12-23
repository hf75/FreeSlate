using System.Buffers.Binary;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// How the files of a model are packed ([MS-XLDM] 2.7.5): in blocks of up to 4,096 bytes, each with its size before and after packing
/// and, unless packing did not help, the bytes as [MS-XCA] 2.3 "Plain LZ77" packs them.
/// </summary>
static class Blocks
{
    const int BlockSize = 4096;

    /// <summary>How far back a repeated piece may lie, and how short it may be.</summary>
    const int Window = 8192, Shortest = 3;

    /// <summary>Unpacks a file.</summary>
    /// <exception cref="InvalidDataException">The bytes are damaged, or the file is longer than the limit.</exception>
    public static byte[] Unpack(ReadOnlySpan<byte> packed, long limit)
    {
        // The sizes of all blocks first: a damaged file is found before anything is unpacked.
        long total = 0;
        for (var at = 0; at < packed.Length;)
        {
            if (packed.Length - at < 4)
                throw Damaged();
            total += BinaryPrimitives.ReadUInt16LittleEndian(packed[at..]);
            at += 4 + BinaryPrimitives.ReadUInt16LittleEndian(packed[(at + 2)..]);
            if (at > packed.Length)
                throw Damaged();
        }
        if (total > limit || total > Array.MaxLength)
            throw new InvalidDataException("A file of the data model is longer than it says.");

        // Room is made as the blocks fill it: a small damaged file cannot ask for much.
        var unpacked = new byte[Math.Min(total, 1 << 20)];
        var to = 0;
        for (var at = 0; at < packed.Length;)
        {
            int size = BinaryPrimitives.ReadUInt16LittleEndian(packed[at..]), length = BinaryPrimitives.ReadUInt16LittleEndian(packed[(at + 2)..]);
            var block = packed.Slice(at + 4, length);
            if (to + size > unpacked.Length)
                Array.Resize(ref unpacked, (int)Math.Min(total, Math.Max(unpacked.Length * 2L, to + size)));
            if (size == length)
                block.CopyTo(unpacked.AsSpan(to));
            else
                Unpack(block, unpacked.AsSpan(to, size));
            at += 4 + length;
            to += size;
        }
        return unpacked;
    }

    /// <summary>Unpacks one block; it has to fill the room to the last byte.</summary>
    static void Unpack(ReadOnlySpan<byte> packed, Span<byte> to)
    {
        int at = 0, written = 0, left = 0, half = -1;
        uint flags = 0;
        while (written < to.Length)
        {
            if (left == 0)
            {
                flags = at + 4 <= packed.Length ? BinaryPrimitives.ReadUInt32LittleEndian(packed[at..]) : throw Damaged();
                at += 4;
                left = 32;
            }
            left--;
            if ((flags >> left & 1) == 0)
            {
                to[written++] = at < packed.Length ? packed[at++] : throw Damaged();
                continue;
            }
            if (at + 2 > packed.Length)
                throw Damaged();
            int pair = BinaryPrimitives.ReadUInt16LittleEndian(packed[at..]), offset = (pair >> 3) + 1;
            at += 2;
            long length = pair & 7;
            if (length == 7)
            {
                // Longer pieces: four more bits, of which two pieces share a byte, then a byte, then two, then four.
                if (half < 0)
                {
                    half = at < packed.Length ? at++ : throw Damaged();
                    length = packed[half] & 15;
                }
                else
                {
                    length = packed[half] >> 4;
                    half = -1;
                }
                if (length == 15)
                {
                    length = at < packed.Length ? packed[at++] : throw Damaged();
                    if (length == 255)
                    {
                        length = at + 2 <= packed.Length ? BinaryPrimitives.ReadUInt16LittleEndian(packed[at..]) : throw Damaged();
                        at += 2;
                        if (length == 0)
                        {
                            length = at + 4 <= packed.Length ? BinaryPrimitives.ReadUInt32LittleEndian(packed[at..]) : throw Damaged();
                            at += 4;
                        }
                        if (length < 15 + 7)
                            throw Damaged();
                        length -= 15 + 7;
                    }
                    length += 15;
                }
                length += 7;
            }
            length += Shortest;
            if (offset > written || length > to.Length - written)
                throw Damaged();
            // Byte by byte: the piece may reach into what it writes itself.
            for (var end = written + (int)length; written < end; written++)
                to[written] = to[written - offset];
        }
    }

    /// <summary>Packs a file.</summary>
    public static byte[] Pack(ReadOnlySpan<byte> bytes)
    {
        using var result = new MemoryStream(bytes.Length / 2 + 16);
        var packed = new byte[BlockSize];
        var heads = new short[1 << 12];
        var before = new short[BlockSize];
        Span<byte> sizes = stackalloc byte[4];
        for (var at = 0; at < bytes.Length; at += BlockSize)
        {
            var block = bytes[at..Math.Min(bytes.Length, at + BlockSize)];
            var length = Pack(block, packed, heads, before);
            var piece = length < 0 ? block : packed.AsSpan(0, length);
            BinaryPrimitives.WriteUInt16LittleEndian(sizes, (ushort)block.Length);
            BinaryPrimitives.WriteUInt16LittleEndian(sizes[2..], (ushort)piece.Length);
            result.Write(sizes);
            result.Write(piece);
        }
        return result.ToArray();
    }

    /// <summary>Packs one block; -1 where it would not be shorter.</summary>
    static int Pack(ReadOnlySpan<byte> bytes, Span<byte> to, short[] heads, short[] before)
    {
        Array.Fill(heads, (short)-1);
        var room = bytes.Length - 1;
        int flagsAt = 0, written = 4, count = 0, half = -1;
        uint flags = 0;
        for (var at = 0; at < bytes.Length;)
        {
            // Never more than four bytes of flags, two for a piece and seven for its length.
            if (written + 16 > room)
                return -1;
            var (length, offset) = Repeated(bytes, at, heads, before);
            flags <<= 1;
            if (length < Shortest)
            {
                to[written++] = bytes[at];
                Remember(bytes, at++, heads, before);
            }
            else
            {
                flags |= 1;
                WritePiece(to, ref written, ref half, length - Shortest, offset - 1);
                for (var end = at + length; at < end; at++)
                    Remember(bytes, at, heads, before);
            }
            if (++count == 32)
            {
                BinaryPrimitives.WriteUInt32LittleEndian(to[flagsAt..], flags);
                (flagsAt, count, flags) = (written, 0, 0);
                written += 4;
            }
        }
        // What is left of the flags says "a piece" where the bytes end.
        flags = count == 0 ? uint.MaxValue : flags << (32 - count) | uint.MaxValue >> count;
        BinaryPrimitives.WriteUInt32LittleEndian(to[flagsAt..], flags);
        return written;
    }

    static void WritePiece(Span<byte> to, ref int written, ref int half, int length, int offset)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(to[written..], (ushort)(offset << 3 | Math.Min(length, 7)));
        written += 2;
        if (length < 7)
            return;
        length -= 7;
        if (half < 0)
        {
            half = written;
            to[written++] = (byte)Math.Min(length, 15);
        }
        else
        {
            to[half] |= (byte)(Math.Min(length, 15) << 4);
            half = -1;
        }
        if (length < 15)
            return;
        length -= 15;
        to[written++] = (byte)Math.Min(length, 255);
        if (length < 255)
            return;
        BinaryPrimitives.WriteUInt16LittleEndian(to[written..], (ushort)(length + 7 + 15));
        written += 2;
    }

    static int Hash(ReadOnlySpan<byte> bytes, int at) => (bytes[at] << 8 ^ bytes[at + 1] << 4 ^ bytes[at + 2]) * 0x9E5 >> 4 & 0xFFF;

    static void Remember(ReadOnlySpan<byte> bytes, int at, short[] heads, short[] before)
    {
        if (at + Shortest > bytes.Length)
            return;
        ref var head = ref heads[Hash(bytes, at)];
        before[at] = head;
        head = (short)at;
    }

    /// <summary>The longest piece from a place on that stood before it, among the last places that begin alike.</summary>
    static (int Length, int Offset) Repeated(ReadOnlySpan<byte> bytes, int at, short[] heads, short[] before)
    {
        var (best, offset) = (0, 0);
        if (at + Shortest > bytes.Length)
            return default;
        var tries = 48;
        for (int place = heads[Hash(bytes, at)]; place >= 0 && at - place <= Window && tries-- > 0; place = before[place])
        {
            var length = bytes[at..].CommonPrefixLength(bytes[place..]);
            if (length > best)
                (best, offset) = (length, at - place);
        }
        return (best, offset);
    }

    static InvalidDataException Damaged() => new("A file of the data model is damaged: its packed bytes make no sense.");
}
