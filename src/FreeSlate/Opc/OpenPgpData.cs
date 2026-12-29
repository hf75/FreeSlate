using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Opc;

/// <summary>Reads what stands one behind the other in OpenPGP (RFC 9580, section 3), within the bounds of its bytes.</summary>
sealed class OpenPgpFields(byte[] bytes)
{
    int at;

    /// <summary>How many bytes were read, and how many are left.</summary>
    public int Taken => at;
    public int Left => bytes.Length - at;

    public byte Byte() => Bytes(1)[0];

    /// <summary>A number of up to four bytes, the highest first.</summary>
    public uint Number(int count)
    {
        var number = 0u;
        foreach (var part in Bytes(count))
            number = number << 8 | part;
        return number;
    }

    /// <exception cref="InvalidDataException">There are not as many left.</exception>
    public byte[] Bytes(long count)
    {
        if (count < 0 || count > Left)
            throw new InvalidDataException("The OpenPGP data is cut short.");
        at += (int)count;
        return bytes[(at - (int)count)..at];
    }

    /// <summary>A whole number of any size (3.2): two bytes say how many bits it has.</summary>
    public byte[] Integer() => Bytes((Number(2) + 7) / 8);

    public byte[] Rest() => Bytes(Left);
}

/// <summary>Writes what stands one behind the other in OpenPGP.</summary>
sealed class OpenPgpOutput
{
    readonly MemoryStream bytes = new();

    public OpenPgpOutput Byte(int value)
    {
        bytes.WriteByte((byte)value);
        return this;
    }

    public OpenPgpOutput Number(long value, int count)
    {
        for (var i = count - 1; i >= 0; i--)
            bytes.WriteByte((byte)(value >> 8 * i));
        return this;
    }

    public OpenPgpOutput Bytes(ReadOnlySpan<byte> value)
    {
        bytes.Write(value);
        return this;
    }

    /// <summary>A whole number of any size, whose bytes are given.</summary>
    public OpenPgpOutput Integer(ReadOnlySpan<byte> value)
    {
        value = value.TrimStart((byte)0);
        return Number(value.Length == 0 ? 0 : value.Length * 8 - (7 - int.Log2(value[0])), 2).Bytes(value);
    }

    public byte[] ToArray() => bytes.ToArray();
}

/// <summary>A packet of OpenPGP (RFC 9580, section 4): what kind of thing it is, by its number, and what it says.</summary>
readonly record struct OpenPgpPacket(int Kind, byte[] Body)
{
    /// <summary>The kinds the engine reads or writes.</summary>
    public const int SentKey = 1, Signature = 2, SecretKey = 5, PublicKey = 6, SecretSubkey = 7, Compressed = 8, Unprotected = 9, Literal = 11, UserId = 13, PublicSubkey = 14, Picture = 17, Protected = 18, Chunked = 20;

    /// <summary>More of them no key ring has that somebody keeps for one document.</summary>
    const int Most = 200_000;

    /// <summary>All packets of the bytes, one behind the other.</summary>
    /// <exception cref="InvalidDataException">The bytes are none, or cut short.</exception>
    public static List<OpenPgpPacket> Read(byte[] bytes)
    {
        var all = new List<OpenPgpPacket>();
        var fields = new OpenPgpFields(bytes);
        while (fields.Left > 0)
        {
            var head = fields.Byte();
            if ((head & 0x80) == 0 || all.Count == Most)
                throw new InvalidDataException("The bytes are no OpenPGP data.");
            all.Add((head & 0x40) == 0
                ? new OpenPgpPacket(head >> 2 & 15, fields.Bytes((head & 3) == 3 ? fields.Left : fields.Number(1 << (head & 3))))
                : new OpenPgpPacket(head & 63, Content(fields)));
        }
        return all;
    }

    /// <summary>What a packet of the newer form says: its length stands in one, two or five bytes, or it comes in parts that each have theirs.</summary>
    static byte[] Content(OpenPgpFields fields)
    {
        MemoryStream? parts = null;
        while (true)
        {
            var first = fields.Byte();
            var partial = first is >= 224 and < 255;
            var part = fields.Bytes(partial ? 1L << (first & 31) : first < 192 ? first : first < 224 ? (first - 192 << 8) + fields.Byte() + 192 : fields.Number(4));
            if (!partial && parts == null)
                return part;
            (parts ??= new MemoryStream()).Write(part);
            if (!partial)
                return parts.ToArray();
        }
    }

    /// <summary>The packet as it is written.</summary>
    public byte[] ToArray()
    {
        var output = new OpenPgpOutput().Byte(0xC0 | Kind);
        if (Body.Length < 192)
            output.Byte(Body.Length);
        else if (Body.Length < 8384)
            output.Number(Body.Length - 192 + (192 << 8), 2);
        else
            output.Byte(255).Number(Body.Length, 4);
        return output.Bytes(Body).ToArray();
    }
}

/// <summary>OpenPGP data written as text (RFC 9580, section 6).</summary>
static class OpenPgpArmor
{
    /// <summary>The bytes of data that is written as text, of each block of it, or those of data that is not.</summary>
    /// <exception cref="InvalidDataException">There is no such data.</exception>
    public static List<byte[]> Read(byte[] data)
    {
        // The first byte of a packet has its highest bit set, which no text of the kind has, except for the mark of its encoding.
        if (data is [>= 0x80, ..] and not [0xEF, 0xBB, 0xBF, ..])
            return [data];
        var blocks = new List<byte[]>();
        using var lines = new StringReader(Encoding.Latin1.GetString(data));
        while (lines.ReadLine() is { } line)
        {
            if (!line.Contains("-----BEGIN PGP ", StringComparison.Ordinal))
                continue;
            var text = new StringBuilder();
            var head = true;
            while (lines.ReadLine()?.Trim() is { } next && !next.StartsWith("-----END", StringComparison.Ordinal))
            {
                // Before the data stand lines that say something of it, and an empty one; behind it a sum, which is not to be relied on (6.1).
                if (head && (next.Length == 0 || next.Contains(':', StringComparison.Ordinal)))
                    head = next.Length > 0;
                else if (!next.StartsWith('='))
                {
                    text.Append(next);
                    head = false;
                }
            }
            try
            {
                blocks.Add(Convert.FromBase64String(text.ToString()));
            }
            catch (FormatException e)
            {
                throw new InvalidDataException("The OpenPGP data is damaged.", e);
            }
        }
        return blocks.Count > 0 ? blocks : throw new InvalidDataException("The bytes are no OpenPGP data.");
    }

    /// <param name="kind">What it is: PUBLIC KEY BLOCK, SIGNATURE, MESSAGE.</param>
    public static string Write(string kind, byte[] data)
    {
        var text = new StringBuilder($"-----BEGIN PGP {kind}-----\n\n");
        var written = Convert.ToBase64String(data);
        for (var at = 0; at < written.Length; at += 64)
            text.Append(written, at, Math.Min(64, written.Length - at)).Append('\n');
        // Older programs want the sum, which newer ones do not look at.
        Span<byte> sum = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32BigEndian(sum, Sum(data));
        return text.Append('=').Append(Convert.ToBase64String(sum[1..])).Append($"\n-----END PGP {kind}-----\n").ToString();
    }

    static uint Sum(byte[] data)
    {
        var sum = 0xB704CEu;
        foreach (var part in data)
        {
            sum ^= (uint)part << 16;
            for (var bit = 0; bit < 8; bit++)
                sum = (sum << 1) ^ ((sum & 0x800000) != 0 ? 0x1864CFBu : 0);
        }
        return sum & 0xFFFFFF;
    }
}
