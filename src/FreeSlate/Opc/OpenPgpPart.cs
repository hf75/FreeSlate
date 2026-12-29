namespace FreeSlate.Opc;

/// <summary>
/// One of the key pairs a key of OpenPGP consists of (RFC 9580, section 5.5): the main one, which says whose it is and vouches for the
/// others, or one beside it.
/// </summary>
sealed class OpenPgpPart
{
    /// <summary>What the packet says of the public key; its fingerprint is the digest of that.</summary>
    public byte[] Body { get; }

    public int Version { get; }
    public DateTimeOffset Created { get; }
    public int Algorithm { get; }

    /// <summary>The numbers of the key; null where the algorithm is not known.</summary>
    public OpenPgpMaterial? Material { get; }

    /// <summary>The digest a key is known by, and the shorter number that stands for it.</summary>
    public byte[] Fingerprint { get; }
    public byte[] Id { get; }

    /// <summary>Whether it stands beside the main one.</summary>
    public bool Beside { get; }

    /// <summary>The secret numbers as the packet has them; null where it has only the public ones.</summary>
    public OpenPgpSecret? Secret { get; }

    /// <summary>What was signed behind it: the bodies of the packets.</summary>
    public List<byte[]> Signatures { get; } = [];

    /// <exception cref="InvalidDataException">The packet is cut short, or its numbers are none of a key.</exception>
    /// <exception cref="NotSupportedException">The key is of a kind that is not known.</exception>
    public OpenPgpPart(OpenPgpPacket packet)
    {
        var secret = packet.Kind is OpenPgpPacket.SecretKey or OpenPgpPacket.SecretSubkey;
        Beside = packet.Kind is OpenPgpPacket.PublicSubkey or OpenPgpPacket.SecretSubkey;
        var fields = new OpenPgpFields(packet.Body);
        Version = fields.Byte();
        if (Version is not (4 or 5 or 6))
            throw new NotSupportedException($"The OpenPGP key is of version {Version}, which is not known.");
        Created = DateTimeOffset.FromUnixTimeSeconds(fields.Number(4));
        Algorithm = fields.Byte();
        // Newer keys say how long their numbers are; of the older ones only those can be told from what follows that are known.
        var length = Version == 4 ? -1 : (int)Math.Min(fields.Number(4), int.MaxValue);
        var start = fields.Taken;
        Material = OpenPgpMaterial.Read(Algorithm, length < 0 ? fields : new OpenPgpFields(fields.Bytes(length)));
        if (Material == null && length < 0)
        {
            // Nobody could say where the secret numbers begin, and they would go out with the public ones.
            if (secret)
                throw new NotSupportedException($"The secret OpenPGP key is of a kind that is not known (number {Algorithm}).");
            fields.Rest();
        }
        Body = packet.Body[..fields.Taken];
        if (length < 0 && !secret && fields.Left > 0 || start > Body.Length)
            throw new InvalidDataException("The OpenPGP key is damaged.");
        if (secret && Material != null)
            Secret = OpenPgpSecret.Read(fields, this);
        Fingerprint = OpenPgpCrypto.Hash(Version == 4 ? OpenPgpCrypto.Sha1 : OpenPgpCrypto.Sha256, Framed);
        Id = Version == 4 ? Fingerprint[^8..] : Fingerprint[..8];
    }

    /// <summary>The key as it is hashed, for its fingerprint and in signatures (5.5.4).</summary>
    public byte[] Framed => new OpenPgpOutput().Byte(Version switch { 4 => 0x99, 5 => 0x9A, _ => 0x9B }).Number(Body.Length, Version == 4 ? 2 : 4).Bytes(Body).ToArray();

    /// <summary>The fingerprint as it goes into the agreement of two keys: of the keys of version 5, which have a longer one, its beginning (LibrePGP, 13.5).</summary>
    public byte[] Agreeing => Version == 5 ? Fingerprint[..20] : Fingerprint;

    /// <summary>Whether a number or a fingerprint is this key's.</summary>
    public bool Is(ReadOnlySpan<byte> known) => known.SequenceEqual(Id) || known.SequenceEqual(Fingerprint);

    /// <summary>The packet of the public key alone.</summary>
    public OpenPgpPacket Public => new(Beside ? OpenPgpPacket.PublicSubkey : OpenPgpPacket.PublicKey, Body);
}

/// <summary>
/// The secret numbers of a key as they stand in its packet (RFC 9580, section 5.5.3): mostly enciphered with a passphrase. They are held
/// against the public ones when they are opened: a wrong number could give the others away.
/// </summary>
sealed class OpenPgpSecret
{
    readonly OpenPgpPart part;
    readonly OpenPgpStretching? way;
    readonly int usage, cipher, mode;
    readonly byte[] vector = [], data;

    OpenPgpSecret(OpenPgpPart part, OpenPgpFields fields)
    {
        this.part = part;
        usage = fields.Byte();
        // Newer keys say how long what follows is, which is known from what it says.
        if (part.Version == 5 || part.Version == 6 && usage != 0)
            fields.Byte();
        if (usage is 253 or 254 or 255)
        {
            cipher = fields.Byte();
            mode = usage == 253 ? fields.Byte() : 0;
            if (part.Version == 6 && usage != 255)
                fields.Byte();
            way = OpenPgpStretching.Read(fields);
            if (way.Kind == OpenPgpStretching.Elsewhere)
            {
                data = [];
                return;
            }
        }
        else if (usage != 0)
            // The oldest way: the digest of the passphrase is the key.
            (cipher, way) = (usage, new OpenPgpStretching(0, 1, [], 0));
        if (usage == 253 && part.Version == 5 || usage == 255 && part.Version == 6)
            throw new NotSupportedException("The secret key is protected in a way that is not known.");
        if (usage != 0)
            vector = fields.Bytes(usage == 253 ? OpenPgpCrypto.Nonce(mode) : OpenPgpCrypto.Cipher(cipher).Engine.GetBlockSize());
        if (part.Version == 5)
            fields.Number(4);
        data = fields.Rest();
    }

    public static OpenPgpSecret Read(OpenPgpFields fields, OpenPgpPart part) => new(part, fields);

    /// <summary>Whether the secret numbers are not here: GnuPG says so of keys on a card, or whose holder keeps them elsewhere.</summary>
    public bool IsElsewhere => way?.Kind == OpenPgpStretching.Elsewhere;

    /// <summary>Whether a passphrase protects them.</summary>
    public bool IsProtected => usage != 0;

    /// <summary>Whether they are opened.</summary>
    public bool IsOpen { get; private set; }

    /// <summary>Opens them; false where the passphrase is another one.</summary>
    /// <exception cref="InvalidDataException">They are damaged, or not those of the public key.</exception>
    public bool Open(string? passphrase)
    {
        if (IsOpen)
            return true;
        if (IsElsewhere || IsProtected && passphrase == null)
            return false;
        if (Plain(passphrase ?? "") is not { } plain)
            return false;
        part.Material!.Take(new OpenPgpFields(plain));
        return IsOpen = true;
    }

    /// <summary>The secret numbers without what tells that they are right; null where that does not fit.</summary>
    byte[]? Plain(string passphrase)
    {
        if (usage == 0)
            // Without a passphrase no wrong one can be told from damage.
            return part.Version == 6 ? data : Summed(data) ?? throw new InvalidDataException("The secret part of the OpenPGP key is damaged.");
        var key = way!.Key(passphrase, OpenPgpCrypto.Cipher(cipher).Size);
        if (usage == 253)
        {
            var kind = (byte)(0xC0 | (part.Beside ? OpenPgpPacket.SecretSubkey : OpenPgpPacket.SecretKey));
            return OpenPgpCrypto.Tagged(cipher, mode, OpenPgpCrypto.Derived(OpenPgpCrypto.Sha256, key, null, [kind, (byte)part.Version, (byte)cipher, (byte)mode], key.Length), vector, [kind, .. part.Body], data, close: false);
        }
        var plain = OpenPgpCrypto.Feedback(cipher, key, vector, data, close: false);
        if (usage != 254)
            return Summed(plain);
        return plain.Length > 20 && OpenPgpCrypto.Hash(OpenPgpCrypto.Sha1, plain[..^20]).AsSpan().SequenceEqual(plain.AsSpan(plain.Length - 20)) ? plain[..^20] : null;
    }

    /// <summary>Numbers without the sum behind them, two bytes; null where it is another one.</summary>
    static byte[]? Summed(byte[] plain) => plain.Length > 2 && (plain.AsSpan(0, plain.Length - 2).ToArray().Sum(b => b) & 0xFFFF) == (plain[^2] << 8 | plain[^1]) ? plain[..^2] : null;
}
