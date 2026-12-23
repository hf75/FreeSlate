using System.Buffers.Binary;

namespace FreeSlate.Vba.Storage;

/// <summary>
/// The compression of a project's streams ([MS-OVBA] 2.4.1): pieces of 4096 bytes, each a sequence of bytes and of copies of
/// what came before in the same piece, eight of them behind a byte that says which is which.
/// </summary>
static class VbaCompression
{
    const int Piece = 4096;

    /// <summary>What a stream holds from a place on.</summary>
    /// <param name="stream">The stream.</param>
    /// <param name="start">Where the compressed part begins: before it a module keeps its compiled form.</param>
    /// <param name="limit">How many bytes it may become; a few bytes can stand for a thousand times as many.</param>
    public static byte[] Expand(byte[] stream, int start, int limit)
    {
        if (start < 0 || start >= stream.Length || stream[start] != 1)
            throw new InvalidDataException("A stream of the project does not begin as compressed ones do.");
        var output = new MemoryStream();
        var piece = new byte[Piece];
        for (var at = start + 1; at < stream.Length;)
        {
            if (at + 2 > stream.Length)
                break;
            var header = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at));
            var end = Math.Min(at + (header & 0x0FFF) + 3, stream.Length);
            if ((header >> 12 & 7) != 3)
                throw new InvalidDataException("A compressed stream of the project is damaged.");
            at += 2;
            var length = 0;
            if (header >> 15 == 0)
            {
                // A piece that did not become shorter stands as it is.
                length = Math.Min(end - at, Piece);
                stream.AsSpan(at, length).CopyTo(piece);
                at += length;
            }
            else
            {
                while (at < end)
                {
                    int flags = stream[at++];
                    for (var bit = 0; bit < 8 && at < end; bit++)
                    {
                        if ((flags >> bit & 1) == 0)
                        {
                            if (length >= Piece)
                                throw new InvalidDataException("A compressed stream of the project is damaged.");
                            piece[length++] = stream[at++];
                            continue;
                        }
                        if (at + 2 > end)
                            throw new InvalidDataException("A compressed stream of the project is damaged.");
                        var token = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at));
                        at += 2;
                        var bits = LengthBits(length);
                        var (count, from) = ((token & (1 << bits) - 1) + 3, length - (token >> bits) - 1);
                        if (from < 0 || length + count > Piece)
                            throw new InvalidDataException("A compressed stream of the project is damaged.");
                        // Byte by byte: a copy may repeat what it has just written.
                        for (var k = 0; k < count; k++)
                            piece[length++] = piece[from + k];
                    }
                }
            }
            if (output.Length + length > limit)
                throw new InvalidDataException("A stream of the project is larger than any program is.");
            output.Write(piece, 0, length);
        }
        return output.ToArray();
    }

    /// <summary>The compressed form of bytes: for each place the longest text that came before, of equally long ones the nearest, as the specification describes it.</summary>
    public static byte[] Compress(ReadOnlySpan<byte> data)
    {
        var output = new MemoryStream(data.Length / 2 + 16);
        output.WriteByte(1);
        Span<byte> two = stackalloc byte[2];
        var chunk = new byte[Piece + Piece / 8 + 32];
        // For each three bytes the last place they were seen at, and from each place the one before: only those can begin a copy.
        var last = new int[1 << 12];
        var before = new int[Piece];
        for (var start = 0; start < data.Length; start += Piece)
        {
            var piece = data.Slice(start, Math.Min(Piece, data.Length - start));
            Array.Fill(last, -1);
            var (at, size) = (0, 0);
            while (at < piece.Length)
            {
                var flags = size++;
                chunk[flags] = 0;
                for (var bit = 0; bit < 8 && at < piece.Length; bit++)
                {
                    var (length, offset) = (0, 0);
                    if (at + 3 <= piece.Length)
                    {
                        for (var from = last[Hash(piece, at)]; from >= 0; from = before[from])
                        {
                            var same = piece[at..].CommonPrefixLength(piece[from..]);
                            if (same > length)
                                (length, offset) = (same, at - from);
                        }
                    }
                    var next = at + 1;
                    if (length >= 3)
                    {
                        var bits = LengthBits(at);
                        length = Math.Min(length, (1 << bits) + 2);
                        chunk[flags] |= (byte)(1 << bit);
                        BinaryPrimitives.WriteUInt16LittleEndian(chunk.AsSpan(size), (ushort)(offset - 1 << bits | length - 3));
                        size += 2;
                        next = at + length;
                    }
                    else
                        chunk[size++] = piece[at];
                    for (; at < next; at++)
                    {
                        if (at + 3 > piece.Length)
                            continue;
                        var hash = Hash(piece, at);
                        (before[at], last[hash]) = (last[hash], at);
                    }
                }
            }
            if (size > Piece)
            {
                // Nothing repeats: the piece as it is, which then has to be a full one.
                Array.Clear(chunk);
                piece.CopyTo(chunk);
                size = Piece;
                BinaryPrimitives.WriteUInt16LittleEndian(two, 3 << 12 | Piece - 1);
            }
            else
                BinaryPrimitives.WriteUInt16LittleEndian(two, (ushort)(1 << 15 | 3 << 12 | size - 1));
            output.Write(two);
            output.Write(chunk, 0, size);
        }
        return output.ToArray();

        static int Hash(ReadOnlySpan<byte> bytes, int at) => (bytes[at] ^ bytes[at + 1] << 4 ^ bytes[at + 2] << 7) & (1 << 12) - 1;
    }

    /// <summary>How many of a copy's 16 bits say how long it is: the farther into the piece, the more are needed to say from where.</summary>
    static int LengthBits(int position)
    {
        var bits = 4;
        while (1 << bits < position)
            bits++;
        return 16 - bits;
    }
}
