using System.Security.Cryptography;

namespace FreeSlate.Opc;

/// <summary>
/// A signature of OpenPGP (RFC 9580, section 5.2): of bytes, or one by which a key says something of itself, of the name of its
/// holder or of another key.
/// </summary>
sealed class OpenPgpSignature
{
    /// <summary>The kinds of signatures: of bytes; of a key and a name (four, by how sure the signer was); by which a main key vouches for another, and that one for it; of a key alone; and by which keys are taken back.</summary>
    public const int OfBytes = 0x00, OfName = 0x10, OfNameSurely = 0x13, OfSubkey = 0x18, OfMain = 0x19, OfKey = 0x1F, KeyBack = 0x20, SubkeyBack = 0x28;

    readonly byte[] said, salt, left, value;

    public int Version { get; }
    public int Kind { get; }
    public int Algorithm { get; }
    public int Hash { get; }

    /// <summary>When it was made, and for how many seconds it is good; null where it does not say.</summary>
    public DateTimeOffset? Made { get; private set; }
    public long? Life { get; private set; }

    /// <summary>How many seconds after it was made the key is good; null for ever.</summary>
    public long? KeyLife { get; private set; }

    /// <summary>What the key may be used for (5.2.3.29); null where it does not say.</summary>
    public int? Uses { get; private set; }

    /// <summary>Which key made it, by its fingerprint or the shorter number; null where it does not say.</summary>
    public byte[]? Fingerprint { get; private set; }
    public byte[]? Id { get; private set; }

    /// <summary>The signature within this one: a key that signs says so that it belongs to the main one.</summary>
    public OpenPgpSignature? Within { get; private set; }

    /// <summary>Whether it says something of itself that is important and not known.</summary>
    bool odd;

    /// <summary>Whether it can be told if it holds: nothing in it is not known, and its digest is not MD5, which can be had for other data, too.</summary>
    public bool IsKnown => !odd && Hash != 1 && OpenPgpCrypto.HasDigest(Hash);

    /// <summary>Reads the body of a packet.</summary>
    /// <exception cref="InvalidDataException">It is cut short, or no signature.</exception>
    /// <exception cref="NotSupportedException">It is of a version that is not known.</exception>
    public OpenPgpSignature(byte[] body, bool within = false)
    {
        var fields = new OpenPgpFields(body);
        Version = fields.Byte();
        switch (Version)
        {
            case 3:
                if (fields.Byte() != 5)
                    throw new InvalidDataException("The OpenPGP signature is damaged.");
                said = fields.Bytes(5);
                (Kind, Made, Id) = (said[0], Time(new OpenPgpFields(said[1..]).Number(4)), fields.Bytes(8));
                (Algorithm, Hash) = (fields.Byte(), fields.Byte());
                (salt, left, value) = ([], fields.Bytes(2), fields.Rest());
                break;
            case 4 or 5 or 6:
                (Kind, Algorithm, Hash) = (fields.Byte(), fields.Byte(), fields.Byte());
                var width = Version == 6 ? 4 : 2;
                Read(fields.Bytes(fields.Number(width)), true, within);
                said = body[..fields.Taken];
                Read(fields.Bytes(fields.Number(width)), false, within);
                left = fields.Bytes(2);
                salt = Version == 6 ? fields.Bytes(fields.Byte()) : [];
                value = fields.Rest();
                break;
            default:
                throw new NotSupportedException($"The OpenPGP signature is of a version that is not known ({Version}).");
        }
    }

    static DateTimeOffset Time(uint seconds) => DateTimeOffset.FromUnixTimeSeconds(seconds);

    /// <summary>What the signature says beside what it is of (5.2.3.7). What was not signed itself tells only where to look.</summary>
    void Read(byte[] all, bool signed, bool within)
    {
        var fields = new OpenPgpFields(all);
        while (fields.Left > 0)
        {
            var first = fields.Byte();
            var part = new OpenPgpFields(fields.Bytes(first < 192 ? first : first < 255 ? (first - 192 << 8) + fields.Byte() + 192 : fields.Number(4)));
            var kind = part.Byte();
            switch (kind & 0x7F)
            {
                case 2 when signed:
                    Made = Time(part.Number(4));
                    break;
                case 3 when signed:
                    Life = part.Number(4) is > 0 and var life ? life : null;
                    break;
                case 9 when signed:
                    KeyLife = part.Number(4) is > 0 and var time ? time : null;
                    break;
                case 27 when signed:
                    Uses = part.Left > 0 ? part.Byte() : 0;
                    break;
                case 16:
                    Id = part.Bytes(8);
                    break;
                case 33:
                    part.Byte();
                    Fingerprint = part.Rest();
                    break;
                // One within one within one is nothing that is made.
                case 32 when !within:
                    try
                    {
                        Within = new OpenPgpSignature(part.Rest(), true);
                    }
                    catch (NotSupportedException)
                    {
                        // Of a version that is not known: then the key it is of does not count.
                    }
                    break;
                // Others that say nothing of whether it holds: how the key wants to be written to, addresses, why a key was taken back.
                case (>= 2 and <= 7) or 9 or 11 or 12 or (>= 21 and <= 31) or 34 or 35 or 39:
                    break;
                default:
                    // Marks of the signer's own (20) are known to nobody here either.
                    odd |= signed && (kind & 0x80) != 0;
                    break;
            }
        }
    }

    /// <summary>Whether a key made this signature of data, whatever else is to be said of the key.</summary>
    public bool Holds(OpenPgpPart key, params ReadOnlySpan<byte[]> data)
    {
        // Keys of version 6 make such signatures and no others, nor others those.
        if (key.Material is not { Signs: true } material || !IsKnown || (Version == 6) != (key.Version == 6) || Algorithm != key.Algorithm && !(Algorithm is 1 or 3 && key.Algorithm is 1 or 3))
            return false;
        var digest = Digest(Version, Kind, Hash, salt, said, 0, data);
        // LibrePGP does not say whether what is hashed of a document beside it counts for the length: the sum tells it.
        if (Version == 5 && Kind <= 1 && !digest.AsSpan().StartsWith(left))
            digest = Digest(Version, Kind, Hash, salt, said, 6, data);
        return digest.AsSpan().StartsWith(left) && material.Holds(Hash, digest, value);
    }

    /// <summary>The digest that is signed (5.2.4): of the data, what the signature says of itself, and how much that is.</summary>
    /// <param name="more">What is added to that number.</param>
    static byte[] Digest(int version, int kind, int hash, byte[] salt, byte[] said, int more, ReadOnlySpan<byte[]> data)
    {
        var end = new OpenPgpOutput();
        if (version >= 4)
        {
            // A signature of version 5 is of the name and the date of a document, too: those beside a document have none (LibrePGP, 5.2.4).
            if (version == 5 && kind <= 1)
                end.Bytes(new byte[6]);
            end.Byte(version).Byte(0xFF).Number(said.Length + more, version == 5 ? 8 : 4);
        }
        return OpenPgpCrypto.Hash(hash, [salt, .. data, said, end.ToArray()]);
    }

    /// <summary>Signs data, in SHA-512; the packet.</summary>
    /// <param name="more">What it is to say beside when it was made and by which key: subpackets.</param>
    public static byte[] Make(OpenPgpPart key, int kind, DateTimeOffset time, byte[] more, params ReadOnlySpan<byte[]> data)
    {
        const int Hash = OpenPgpCrypto.Sha512;
        var (version, width) = key.Version == 6 ? (6, 4) : (4, 2);
        byte[] about = [5, 0x80 | 2, .. new OpenPgpOutput().Number(time.ToUnixTimeSeconds(), 4).ToArray(), (byte)(key.Fingerprint.Length + 2), 0x80 | 33, (byte)key.Version, .. key.Fingerprint, .. more];
        var said = new OpenPgpOutput().Byte(version).Byte(kind).Byte(key.Algorithm).Byte(Hash).Number(about.Length, width).Bytes(about).ToArray();
        // As many random bytes as the digest wants (5.2.3; table 23).
        var salt = version == 6 ? RandomNumberGenerator.GetBytes(32) : [];
        var digest = Digest(version, kind, Hash, salt, said, 0, data);
        byte[] beside = version == 6 ? [] : [9, 16, .. key.Id];
        var body = new OpenPgpOutput().Bytes(said).Number(beside.Length, width).Bytes(beside).Bytes(digest.AsSpan(0, 2));
        if (version == 6)
            body.Byte(salt.Length).Bytes(salt);
        return new OpenPgpPacket(OpenPgpPacket.Signature, body.Bytes(key.Material!.Sign(Hash, digest)).ToArray()).ToArray();
    }
}
