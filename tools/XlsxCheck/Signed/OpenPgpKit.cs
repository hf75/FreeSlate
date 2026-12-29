using System.Buffers.Binary;
using System.IO.Compression;
using System.Numerics;
using System.Security.Cryptography;
using System.Text;
using Org.BouncyCastle.Math.EC.Rfc7748;
using Org.BouncyCastle.Math.EC.Rfc8032;

namespace XlsxCheck.Signed;

/// <summary>What an OpenPGP key made for a check is like: as GnuPG makes one, unless said otherwise.</summary>
sealed record OpenPgpMaking
{
    public string? Name { get; init; } = "Ann Example <ann@example.org>";

    /// <summary>The kind of the main key and of the one beside it, null for none: rsa, p256, p384, p521, old25519 (as GnuPG has it), new25519 or huge.</summary>
    public string Main { get; init; } = "old25519";
    public string? Beside { get; init; } = "old25519";

    public int Version { get; init; } = 4;
    public DateTimeOffset Made { get; init; } = new(2024, 5, 6, 7, 8, 9, TimeSpan.Zero);

    /// <summary>For how many seconds each of them is good; null for ever.</summary>
    public uint? Life { get; init; }
    public uint? BesideLife { get; init; }

    /// <summary>What they may be used for: 1 to vouch for others, 2 to sign, 12 to encrypt.</summary>
    public byte Uses { get; init; } = 3;
    public byte BesideUses { get; init; } = 12;

    /// <summary>Whether they were taken back.</summary>
    public bool Back { get; init; }
    public bool BesideBack { get; init; }

    /// <summary>Whether one beside the main one that signs says itself that it belongs to that.</summary>
    public bool Agrees { get; init; } = true;

    /// <summary>What protects the secret numbers, and how: with a digest or a sum behind them, with a tag, in the oldest way ("old"), or they are elsewhere.</summary>
    public string? Passphrase { get; init; }
    public string Protection { get; init; } = "digest";
}

/// <summary>A pair of keys: its numbers as the packets have them, and what is done with it.</summary>
/// <param name="Hash">The number of the digest that fits its size.</param>
/// <param name="Sign">Signs a digest.</param>
/// <param name="Close">Encrypts a session's key: which it is, the fingerprint of the key it is for, and whether in the older form.</param>
sealed record OpenPgpPair(int Algorithm, byte[] Open, byte[] Secret, int Hash, Func<byte[], byte[]> Sign, Func<byte[], byte[], bool, byte[]>? Close);

/// <summary>A key as it was made.</summary>
sealed record OpenPgpMade(OpenPgpMaking How, OpenPgpPair Main, OpenPgpPair? Beside, byte[] Fingerprint, byte[] BesideFingerprint, byte[] Open, byte[] Secret)
{
    public string Name => Convert.ToHexString(Fingerprint);

    /// <summary>The number older messages and signatures name a key by.</summary>
    public static byte[] Id(byte[] fingerprint) => fingerprint.Length == 20 ? fingerprint[^8..] : fingerprint[..8];
}

/// <summary>
/// Makes keys, messages and signatures of OpenPGP for the checks (RFC 9580), with the ciphers and digests of .NET: the engine never writes
/// a secret key, and what it reads has to come from somebody else than itself.
/// </summary>
static class OpenPgpKit
{
    static byte[] Two(int number) => [(byte)(number >> 8), (byte)number];
    static byte[] Four(long number) => [(byte)(number >> 24), (byte)(number >> 16), (byte)(number >> 8), (byte)number];
    static byte[] Eight(ulong number)
    {
        var bytes = new byte[8];
        BinaryPrimitives.WriteUInt64BigEndian(bytes, number);
        return bytes;
    }

    /// <summary>A whole number, with how many bits it has before it.</summary>
    public static byte[] Integer(ReadOnlySpan<byte> number)
    {
        number = number.TrimStart((byte)0);
        return [.. Two(number.Length == 0 ? 0 : number.Length * 8 + 24 - BitOperations.LeadingZeroCount((uint)number[0])), .. number];
    }

    /// <summary>A packet, in the newer form or in the one GnuPG writes keys in.</summary>
    public static byte[] Packet(int kind, byte[] body, bool older = false) => older ? [(byte)(0x81 | kind << 2), .. Two(body.Length), .. body]
        : [(byte)(0xC0 | kind), .. body.Length < 192 ? [(byte)body.Length] : body.Length < 8384 ? Two(body.Length + 0xBF40) : [255, .. Four(body.Length)], .. body];

    static byte[] Hashed(int hash, byte[] data) => hash switch { 2 => SHA1.HashData(data), 8 => SHA256.HashData(data), 9 => SHA384.HashData(data), _ => SHA512.HashData(data) };
    static HashAlgorithmName Named(int hash) => hash switch { 2 => HashAlgorithmName.SHA1, 8 => HashAlgorithmName.SHA256, 9 => HashAlgorithmName.SHA384, _ => HashAlgorithmName.SHA512 };

    /// <summary>The session's key with the number of its cipher before it where it goes with it, and the sum behind it.</summary>
    static byte[] Summed(byte[] session, bool older) => [.. older ? [9] : Array.Empty<byte>(), .. session, .. Two(session.Sum(b => b))];

    /// <summary>A key enciphered with another one (RFC 3394).</summary>
    static byte[] Wrapped(byte[] with, byte[] key)
    {
        using var aes = Aes.Create();
        aes.Key = with;
        var (check, parts, count) = (0xA6A6A6A6A6A6A6A6ul, key.ToArray(), key.Length / 8);
        for (var step = 0; step < 6 * count; step++)
        {
            var at = 8 * (step % count);
            var block = aes.EncryptEcb([.. Eight(check), .. parts[at..(at + 8)]], PaddingMode.None);
            check = BinaryPrimitives.ReadUInt64BigEndian(block) ^ (ulong)(step + 1);
            block.AsSpan(8).CopyTo(parts.AsSpan(at));
        }
        return [.. Eight(check), .. parts];
    }

    /// <summary>What two keys of the older form make of the number they have in common (11.5): a key for another.</summary>
    static byte[] Agreed(byte[] shared, byte[] curve, byte[] ways, byte[] fingerprint, byte[] session)
    {
        var with = Hashed(ways[2], [0, 0, 0, 1, .. shared, .. curve, 18, .. ways, .. "Anonymous Sender    "u8, .. fingerprint])[..(ways[3] == 9 ? 32 : 16)];
        var said = Summed(session, true);
        var fill = 8 - said.Length % 8;
        var data = Wrapped(with, [.. said, .. Enumerable.Repeat((byte)fill, fill)]);
        return [(byte)data.Length, .. data];
    }

    /// <summary>A pair of a kind, to sign with or to encrypt for.</summary>
    static OpenPgpPair Pair(string kind, bool signs)
    {
        switch (kind)
        {
            case "rsa":
                {
                    var rsa = RSA.Create(2048);
                    var n = rsa.ExportParameters(true);
                    // The fourth number is one of the first prime to the second: the two change places against .NET's.
                    return new OpenPgpPair(1, [.. Integer(n.Modulus), .. Integer(n.Exponent)], [.. Integer(n.D), .. Integer(n.Q), .. Integer(n.P), .. Integer(n.InverseQ)], 8,
                        d => Integer(rsa.SignHash(d, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1)), (session, _, older) => Integer(rsa.Encrypt(Summed(session, older), RSAEncryptionPadding.Pkcs1)));
                }
            case "huge":
                // A key of 16384 bits nobody has the secret of: its signatures say what they should, but do not hold.
                return new OpenPgpPair(1, [.. Integer([0x80, .. RandomNumberGenerator.GetBytes(2046), 1]), .. Integer([0x7F, .. RandomNumberGenerator.GetBytes(6), 1])], [], 8, _ => Integer([1, .. RandomNumberGenerator.GetBytes(2046)]), null);
            case "p256" or "p384" or "p521":
                {
                    var (curve, id, hash) = kind switch
                    {
                        "p256" => (ECCurve.NamedCurves.nistP256, "082A8648CE3D030107", 8),
                        "p384" => (ECCurve.NamedCurves.nistP384, "052B81040022", 9),
                        _ => (ECCurve.NamedCurves.nistP521, "052B81040023", 10),
                    };
                    static byte[] Point(ECParameters n) => Integer([4, .. n.Q.X!, .. n.Q.Y!]);
                    var name = Convert.FromHexString(id);
                    if (signs)
                    {
                        var key = ECDsa.Create(curve);
                        var n = key.ExportParameters(true);
                        return new OpenPgpPair(19, [.. name, .. Point(n)], Integer(n.D), hash, d => key.SignHash(d) is var value ? [.. Integer(value.AsSpan(0, value.Length / 2)), .. Integer(value.AsSpan(value.Length / 2))] : [], null);
                    }
                    var own = ECDiffieHellman.Create(curve);
                    var numbers = own.ExportParameters(true);
                    byte[] ways = [3, 1, (byte)hash, (byte)(hash == 8 ? 7 : 9)];
                    return new OpenPgpPair(18, [.. name, .. Point(numbers), .. ways], Integer(numbers.D), hash, _ => [], (session, fingerprint, _) =>
                    {
                        using var once = ECDiffieHellman.Create(curve);
                        return [.. Point(once.ExportParameters(false)), .. Agreed(once.DeriveRawSecretAgreement(own.PublicKey), name, ways, fingerprint, session)];
                    });
                }
        }
        var (secret, open, older) = (RandomNumberGenerator.GetBytes(32), new byte[32], kind == "old25519");
        if (signs)
        {
            Ed25519.GeneratePublicKey(secret, 0, open, 0);
            byte[] Signed(byte[] digest)
            {
                var value = new byte[64];
                Ed25519.Sign(secret, 0, digest, 0, digest.Length, value, 0);
                return older ? [.. Integer(value.AsSpan(0, 32)), .. Integer(value.AsSpan(32))] : value;
            }
            return older ? new OpenPgpPair(22, [.. Convert.FromHexString("092B06010401DA470F01"), .. Integer([0x40, .. open])], Integer(secret), 10, Signed, null) : new OpenPgpPair(27, open, secret, 10, Signed, null);
        }
        // Some bits of such a secret are always the same (RFC 7748, 5).
        (secret[0], secret[31]) = ((byte)(secret[0] & 0xF8), (byte)(secret[31] & 0x7F | 0x40));
        X25519.ScalarMultBase(secret, 0, open, 0);
        (byte[] Open, byte[] Shared) Once()
        {
            var (one, point, shared) = (RandomNumberGenerator.GetBytes(32), new byte[32], new byte[32]);
            X25519.ScalarMultBase(one, 0, point, 0);
            X25519.ScalarMult(one, 0, open, 0, shared, 0);
            return (point, shared);
        }
        if (older)
        {
            var name = Convert.FromHexString("0A2B060104019755010501");
            byte[] ways = [3, 1, 8, 7];
            return new OpenPgpPair(18, [.. name, .. Integer([0x40, .. open]), .. ways], Integer([.. secret.Reverse()]), 8, _ => [],
                (session, fingerprint, _) => Once() is var (point, shared) ? [.. Integer([0x40, .. point]), .. Agreed(shared, name, ways, fingerprint, session)] : []);
        }
        return new OpenPgpPair(25, open, secret, 8, _ => [], (session, _, named) =>
        {
            var (point, shared) = Once();
            var data = Wrapped(HKDF.DeriveKey(HashAlgorithmName.SHA256, [.. point, .. open, .. shared], 16, null, "OpenPGP X25519"u8.ToArray()), session);
            return [.. point, .. named ? [(byte)(data.Length + 1), 9] : new[] { (byte)data.Length }, .. data];
        });
    }

    /// <summary>Data in the feedback mode of AES, whatever its length is.</summary>
    static byte[] Feedback(byte[] key, byte[] vector, byte[] data)
    {
        using var aes = Aes.Create();
        aes.Key = key;
        byte[] filled = [.. data, .. new byte[(16 - data.Length % 16) % 16]];
        return aes.EncryptCfb(filled, vector, PaddingMode.None, 128)[..data.Length];
    }

    static byte[] Framed(int version, byte[] body) => version == 6 ? [0x9B, .. Four(body.Length), .. body] : [0x99, .. Two(body.Length), .. body];

    static byte[] Subpacket(int kind, byte[] body) => [.. body.Length + 1 is var length && length < 192 ? [(byte)length] : Two(length + 0xBF40), (byte)kind, .. body];

    /// <summary>The body of a signature.</summary>
    /// <param name="said">What it says beside its time and who made it.</param>
    static byte[] Signature(OpenPgpPair by, int version, byte[] fingerprint, int kind, DateTimeOffset? time, byte[] said, byte[] data, int? hash = null)
    {
        var used = hash ?? by.Hash;
        byte[] Length(int length) => version == 6 ? Four(length) : Two(length);
        byte[] about = [.. time is { } t ? Subpacket(2, Four(t.ToUnixTimeSeconds())) : [], .. Subpacket(33, [(byte)version, .. fingerprint]), .. said];
        byte[] head = [(byte)version, (byte)kind, (byte)by.Algorithm, (byte)used, .. Length(about.Length), .. about];
        var salt = version == 6 ? RandomNumberGenerator.GetBytes(used switch { 8 => 16, 9 => 24, _ => 32 }) : [];
        var digest = Hashed(used, [.. salt, .. data, .. head, (byte)version, 0xFF, .. Four(head.Length)]);
        byte[] beside = version == 6 ? [] : Subpacket(16, OpenPgpMade.Id(fingerprint));
        return [.. head, .. Length(beside.Length), .. beside, .. digest[..2], .. version == 6 ? [(byte)salt.Length, .. salt] : Array.Empty<byte>(), .. by.Sign(digest)];
    }

    public static OpenPgpMade Make(OpenPgpMaking how)
    {
        var older = how.Version != 6;
        var (main, beside) = (Pair(how.Main, true), how.Beside == null ? null : Pair(how.Beside, (how.BesideUses & 12) == 0));
        byte[] Body(OpenPgpPair pair) => [(byte)how.Version, .. Four(how.Made.ToUnixTimeSeconds()), (byte)pair.Algorithm, .. older ? Array.Empty<byte>() : Four(pair.Open.Length), .. pair.Open];
        var (body, second) = (Body(main), beside == null ? [] : Body(beside));
        byte[] Known(byte[] key) => older ? SHA1.HashData(Framed(how.Version, key)) : SHA256.HashData(Framed(how.Version, key));
        var (fingerprint, other) = (Known(body), Known(second));
        byte[] By(OpenPgpPair pair, byte[] print, int kind, byte[] said, params byte[][] data) => Signature(pair, how.Version, print, kind, how.Made.AddMinutes(1), said, [.. data.SelectMany(d => d)]);
        byte[] Ends(uint? life) => life is { } seconds ? Subpacket(9, Four(seconds)) : [];
        var (first, both) = (Framed(how.Version, body), (byte[])[.. Framed(how.Version, body), .. Framed(how.Version, second)]);
        var after = new List<byte[]>();
        void Signed(byte[] signature) => after.Add(Packet(2, signature, older));
        byte[] own = [.. Subpacket(27, [how.Uses]), .. Ends(how.Life)];
        if (how.Back)
            Signed(By(main, fingerprint, 0x20, Subpacket(29, [2, .. "lost"u8]), first));
        if (!older || how.Name == null)
            Signed(By(main, fingerprint, 0x1F, own, first));
        if (how.Name != null)
        {
            var name = Encoding.UTF8.GetBytes(how.Name);
            after.Add(Packet(13, name, older));
            Signed(By(main, fingerprint, 0x13, own, first, [0xB4, .. Four(name.Length)], name));
        }
        var (behind, count) = (new List<byte[]>(), after.Count);
        if (beside != null)
        {
            if (how.BesideBack)
                Signed(By(main, fingerprint, 0x28, [], both));
            var agreed = (how.BesideUses & 12) == 0 && how.Agrees ? Subpacket(32, By(beside, other, 0x19, [], both)) : [];
            Signed(By(main, fingerprint, 0x18, [.. Subpacket(27, [how.BesideUses]), .. Ends(how.BesideLife), .. agreed], both));
            behind.AddRange(after[count..]);
            after.RemoveRange(count, after.Count - count);
        }
        byte[] All(bool secret) =>
        [
            .. Packet(secret ? 5 : 6, secret ? Locked(how, 5, body, main.Secret) : body, older), .. after.SelectMany(a => a),
            .. beside == null ? [] : Packet(secret ? 7 : 14, secret ? Locked(how, 7, second, beside.Secret) : second, older), .. behind.SelectMany(b => b),
        ];
        return new OpenPgpMade(how, main, beside, fingerprint, other, All(false), All(true));
    }

    /// <summary>A key with its secret numbers, protected as it is wanted.</summary>
    static byte[] Locked(OpenPgpMaking how, int kind, byte[] body, byte[] secret)
    {
        if (how.Protection == "elsewhere" && kind == 5)
            return [.. body, 255, 0, 101, 0, .. "GNU"u8, 1];
        byte[] sum = Two(secret.Sum(b => b));
        if (how.Passphrase == null)
            return how.Version == 6 ? [.. body, 0, .. secret] : [.. body, 0, .. secret, .. sum];
        var (pass, salt, vector) = (Encoding.UTF8.GetBytes(how.Passphrase), RandomNumberGenerator.GetBytes(8), RandomNumberGenerator.GetBytes(16));
        if (how.Protection == "old")
            return [.. body, 7, .. vector, .. Feedback(MD5.HashData(pass), vector, [.. secret, .. sum])];
        // 65536 bytes of salt and passphrase over and over, which the byte 96 says.
        byte[] way = [3, 8, .. salt, 96];
        byte[] once = [.. salt, .. pass];
        var key = SHA256.HashData([.. Enumerable.Range(0, 65536).Select(i => once[i % once.Length])]);
        if (how.Protection == "tag")
        {
            var head = (byte)(0xC0 | kind);
            using var aes = new AesGcm(HKDF.DeriveKey(HashAlgorithmName.SHA256, key, 32, null, [head, (byte)how.Version, 9, 3]), 16);
            var (nonce, data, tag, signed) = (vector[..12], new byte[secret.Length], new byte[16], (byte[])[head, .. body]);
            aes.Encrypt(nonce, secret, data, tag, signed);
            return how.Version == 6 ? [.. body, 253, (byte)(3 + way.Length + nonce.Length), 9, 3, (byte)way.Length, .. way, .. nonce, .. data, .. tag] : [.. body, 253, 9, 3, .. way, .. nonce, .. data, .. tag];
        }
        var plain = how.Protection == "sum" ? (byte[])[.. secret, .. sum] : [.. secret, .. SHA1.HashData(secret)];
        byte[] about = how.Version == 6 ? [(byte)(2 + way.Length + 16), 9, (byte)way.Length, .. way, .. vector] : [9, .. way, .. vector];
        return [.. body, (byte)(how.Protection == "sum" ? 255 : 254), .. about, .. Feedback(key, vector, plain)];
    }

    /// <summary>Data as text, as LibreOffice had it from GnuPG at first.</summary>
    public static byte[] Text(string kind, byte[] data) =>
        Encoding.ASCII.GetBytes($"-----BEGIN PGP {kind}-----\r\nVersion: none\r\n\r\n{Convert.ToBase64String(data, Base64FormattingOptions.InsertLineBreaks)}\r\n=AAAA\r\n-----END PGP {kind}-----\r\n");

    /// <summary>A signature of data, by the main key or the one beside it.</summary>
    /// <param name="kind">0 for bytes, 1 for text.</param>
    public static byte[] Sign(OpenPgpMade by, byte[] data, DateTimeOffset? time = null, bool beside = false, int kind = 0, byte[]? said = null, int? hash = null) =>
        Packet(2, Signature(beside ? by.Beside! : by.Main, by.How.Version, beside ? by.BesideFingerprint : by.Fingerprint, kind, time ?? by.How.Made.AddDays(1), said ?? [], data, hash));

    /// <summary>What a message says to one key: the session's key.</summary>
    /// <param name="hidden">Whether it keeps to itself for whom it is.</param>
    public static byte[] Sent(OpenPgpMade to, byte[] session, bool hidden = false)
    {
        var (pair, print) = to.Beside is { Close: not null } beside ? (beside, to.BesideFingerprint) : (to.Main, to.Fingerprint);
        var older = to.How.Version != 6;
        var data = pair.Close!(session, print, older);
        return Packet(1, older ? [3, .. hidden ? new byte[8] : OpenPgpMade.Id(print), (byte)pair.Algorithm, .. data]
            : [6, .. hidden ? [0] : (byte[])[(byte)(print.Length + 1), 6, .. print], (byte)pair.Algorithm, .. data]);
    }

    /// <summary>The packet with data in it, packed so many times.</summary>
    public static byte[] Content(byte[] data, int packed = 0)
    {
        var content = Packet(11, [(byte)'b', 0, 0, 0, 0, 0, .. data]);
        for (; packed > 0; packed--)
        {
            using var into = new MemoryStream();
            using (var stream = new ZLibStream(into, CompressionLevel.Optimal, true))
                stream.Write(content);
            content = Packet(8, [2, .. into.ToArray()]);
        }
        return content;
    }

    /// <summary>Content enciphered with a session's key: in the feedback mode with a digest, or in pieces with tags.</summary>
    public static byte[] Closed(byte[] session, byte[] content, bool newer = false)
    {
        if (!newer)
        {
            var start = RandomNumberGenerator.GetBytes(16);
            byte[] plain = [.. start, .. start[^2..], .. content, 0xD3, 20];
            return Packet(18, [1, .. Feedback(session, new byte[16], [.. plain, .. SHA1.HashData(plain)])]);
        }
        byte[] about = [0xD2, 2, 9, 3, 0];
        var salt = RandomNumberGenerator.GetBytes(32);
        var made = HKDF.DeriveKey(HashAlgorithmName.SHA256, session, 32 + 4, salt, about);
        using var aes = new AesGcm(made[..32], 16);
        var (output, count) = (new List<byte>([.. about[1..], .. salt]), 0ul);
        // Pieces of 64 bytes, the smallest there are.
        for (var at = 0; at < content.Length; at += 64)
            Piece(content[at..Math.Min(at + 64, content.Length)], about);
        Piece([], [.. about, .. Eight((ulong)content.Length)]);
        return Packet(18, [.. output]);

        void Piece(byte[] piece, byte[] beside)
        {
            var (nonce, data, tag) = ((byte[])[.. made[32..], .. Eight(count++)], new byte[piece.Length], new byte[16]);
            aes.Encrypt(nonce, piece, data, tag, beside);
            output.AddRange([.. data, .. tag]);
        }
    }

    /// <summary>A message for the holders of keys, all of them of one form.</summary>
    public static byte[] Message(byte[] data, params OpenPgpMade[] to)
    {
        var session = RandomNumberGenerator.GetBytes(32);
        return [.. to.SelectMany(t => Sent(t, session)), .. Closed(session, Content(data), to[0].How.Version == 6)];
    }

    /// <summary>A file of OpenDocument as LibreOffice encrypts it for the holders of keys: each entry with one key, which the manifest has for each of them.</summary>
    /// <param name="standard">Whether in the words of the standard, or in LibreOffice's own, which it had before.</param>
    /// <param name="message">What the manifest has for one of them in place of the message with the key.</param>
    public static byte[] Sealed(byte[] file, bool standard, OpenPgpMade[] to, Func<byte[], OpenPgpMade, byte[]>? message = null)
    {
        const string Sum = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha256-1k";
        var key = RandomNumberGenerator.GetBytes(32);
        var (own, info) = standard ? ("manifest", "keyinfo") : ("loext", "KeyInfo");
        var keys = string.Concat(to.Select(t =>
        {
            var known = Convert.ToBase64String([.. Encoding.ASCII.GetBytes(t.Name), 0]);
            return $"<{own}:encrypted-key><{own}:encryption-method {own}:PGPAlgorithm=\"http://www.w3.org/2001/04/xmlenc#rsa-oaep-mgf1p\"/><{own}:{info}><{own}:PGPData><{own}:PGPKeyID>{known}</{own}:PGPKeyID><{own}:PGPKeyPacket>{known}</{own}:PGPKeyPacket></{own}:PGPData></{own}:{info}>"
                + $"<{own}:CipherData><{own}:CipherValue>{Convert.ToBase64String(message?.Invoke(key, t) ?? Message(key, t))}</{own}:CipherValue></{own}:CipherData></{own}:encrypted-key>";
        }));
        using var aes = Aes.Create();
        aes.Key = key;
        using var source = new ZipArchive(new MemoryStream(file));
        using var result = new MemoryStream();
        using (var target = new ZipArchive(result, ZipArchiveMode.Create, true))
        {
            var said = "";
            foreach (var entry in source.Entries.Where(e => e.FullName != "META-INF/manifest.xml"))
            {
                using var from = entry.Open();
                using var plain = new MemoryStream();
                from.CopyTo(plain);
                var data = plain.ToArray();
                if (entry.FullName != "mimetype")
                {
                    using var packed = new MemoryStream();
                    using (var stream = new DeflateStream(packed, CompressionLevel.Optimal, true))
                        stream.Write(data);
                    var (vector, small) = (RandomNumberGenerator.GetBytes(16), packed.ToArray());
                    said += $"<manifest:file-entry manifest:full-path=\"{entry.FullName}\" manifest:media-type=\"{(entry.FullName.EndsWith(".xml", StringComparison.Ordinal) ? "text/xml" : "")}\" manifest:size=\"{data.Length}\"><manifest:encryption-data manifest:checksum-type=\"{Sum}\" manifest:checksum=\"{Convert.ToBase64String(SHA256.HashData(small[..Math.Min(1024, small.Length)]))}\">"
                        + $"<manifest:algorithm manifest:algorithm-name=\"http://www.w3.org/2001/04/xmlenc#aes256-cbc\" manifest:initialisation-vector=\"{Convert.ToBase64String(vector)}\"/><manifest:key-derivation manifest:key-derivation-name=\"PGP\"/></manifest:encryption-data></manifest:file-entry>";
                    data = aes.EncryptCbc(small, vector);
                }
                Put(entry.FullName, data);
            }
            Put("META-INF/manifest.xml", Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\" xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\" manifest:version=\"1.2\">"
                + $"{(standard ? keys : $"<loext:keyinfo>{keys}</loext:keyinfo>")}<manifest:file-entry manifest:full-path=\"/\" manifest:version=\"1.2\" manifest:media-type=\"application/vnd.oasis.opendocument.text\"/>{said}</manifest:manifest>"));

            void Put(string name, byte[] data)
            {
                using var to = target.CreateEntry(name, CompressionLevel.NoCompression).Open();
                to.Write(data);
            }
        }
        return result.ToArray();
    }
}
