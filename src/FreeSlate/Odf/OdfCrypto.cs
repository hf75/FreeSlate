using System.Buffers.Binary;
using System.IO.Compression;
using System.Numerics;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Odf;

/// <summary>
/// The encryption of OpenDocument packages (ODF 1.3 part 2, 3.4): each entry packed and then enciphered by itself, its
/// key derived from the password, a salt and a number of rounds the manifest names. Read are the ways of ODF 1.0 and 1.1
/// (SHA-1, PBKDF2, Blowfish), of 1.2 and later (SHA-256, PBKDF2, AES in CBC mode) and the one LibreOffice has written since
/// 2024 (Argon2id and AES in GCM mode over the whole package in one entry); written is that of 1.2, which all read, and that of
/// LibreOffice for files whose macros are signed.
/// </summary>
static class OdfCrypto
{
    /// <summary>How an entry is enciphered, as the manifest says it (manifest:encryption-data).</summary>
    public sealed record Seal(string Algorithm, byte[] Iv, string Derivation, int KeySize, int Rounds, byte[] Salt, string? StartKey, int Memory, int Lanes, string? ChecksumType, byte[]? Checksum)
    {
        public static Seal? Of(XElement entry)
        {
            if (entry.Element(OdfNs.Manifest + "encryption-data") is not { } data || data.Element(OdfNs.Manifest + "algorithm") is not { } algorithm
                || data.Element(OdfNs.Manifest + "key-derivation") is not { } derivation)
                return null;
            static string? Text(XElement? element, string name) => (string?)element?.Attribute(OdfNs.Manifest + name);
            static byte[] Bytes(string? text) => Convert.FromBase64String(text ?? "");
            int Number(string? text, int otherwise) => int.TryParse(text, System.Globalization.CultureInfo.InvariantCulture, out var number) ? number : otherwise;
            string? Argon(string name) => (string?)derivation.Attribute(OdfNs.Loext + name) ?? Text(derivation, name);
            try
            {
                return new Seal(Text(algorithm, "algorithm-name") ?? "", Bytes(Text(algorithm, "initialisation-vector")), Text(derivation, "key-derivation-name") ?? "PBKDF2",
                    Number(Text(derivation, "key-size"), 16), Number(Argon("argon2-iterations") ?? Text(derivation, "iteration-count"), 1024), Bytes(Text(derivation, "salt")),
                    Text(data.Element(OdfNs.Manifest + "start-key-generation"), "start-key-generation-name"), Number(Argon("argon2-memory"), 65536), Number(Argon("argon2-lanes"), 4),
                    Text(data, "checksum-type"), Text(data, "checksum") is { Length: > 0 } sum ? Bytes(sum) : null);
            }
            catch (FormatException e)
            {
                throw new InvalidDataException("The manifest says of an encrypted entry what cannot be read.", e);
            }
        }
    }

    /// <summary>The keys derived so far: entries of older files share salt and rounds seldom, those of one file its password.</summary>
    public sealed class Keys(string password)
    {
        readonly Dictionary<string, byte[]> known = [];

        public byte[] For(Seal seal)
        {
            var name = $"{seal.Derivation}|{seal.StartKey}|{seal.KeySize}|{seal.Rounds}|{seal.Memory}|{seal.Lanes}|{Convert.ToBase64String(seal.Salt)}";
            if (known.TryGetValue(name, out var key))
                return key;
            var text = Encoding.UTF8.GetBytes(password);
            var start = seal.StartKey?.EndsWith("sha256", StringComparison.OrdinalIgnoreCase) == true ? SHA256.HashData(text) : Sha1(text);
            // Hostile numbers would keep the reader busy for hours or fill the memory.
            if (seal.KeySize is < 1 or > 64 || seal.Rounds is < 1 or > 10_000_000 || seal.Memory is < 8 or > 1 << 21 || seal.Lanes is < 1 or > 64)
                throw new InvalidDataException("The manifest asks for a key in a way no program does.");
            return known[name] = seal.Derivation.EndsWith("argon2id", StringComparison.OrdinalIgnoreCase)
                ? Argon2.Id(start, seal.Salt, seal.Rounds, seal.Memory, seal.Lanes, seal.KeySize)
                : Rfc2898DeriveBytes.Pbkdf2(start, seal.Salt, seal.Rounds, HashAlgorithmName.SHA1, seal.KeySize);
        }
    }

    // The older files name SHA-1 for their keys and checksums; there is nothing else to open them with.
#pragma warning disable CA5350
    static byte[] Sha1(ReadOnlySpan<byte> data) => SHA1.HashData(data);
#pragma warning restore CA5350

    /// <summary>The package a file holds in one entry, opened with the key; null where the password is a wrong one.</summary>
    public static byte[]? OpenWhole(Seal seal, Keys keys, byte[] data, long limit)
    {
        if (!seal.Algorithm.EndsWith("-gcm", StringComparison.OrdinalIgnoreCase))
            throw new NotSupportedException($"The file is encrypted in a way that is not known: {seal.Algorithm}.");
        var body = seal.Iv.Length > 0 && data.AsSpan().StartsWith(seal.Iv) ? data.AsSpan(seal.Iv.Length) : data;
        // It is packed as any other entry is.
        return AesGcmMode.Decrypt(keys.For(seal), seal.Iv, body) is { } opened ? opened.AsSpan().StartsWith("PK"u8) ? opened : Unpacked(opened, limit) : null;
    }

    /// <summary>An entry's bytes opened with the key; null where the password is a wrong one.</summary>
    public static byte[]? Open(Seal seal, Keys keys, byte[] data, long limit)
    {
        var key = keys.For(seal);
        byte[] packed;
        if (seal.Algorithm.EndsWith("blowfish", StringComparison.OrdinalIgnoreCase) || seal.Algorithm.StartsWith("Blowfish", StringComparison.OrdinalIgnoreCase))
            packed = new Blowfish(key).DecryptCfb(seal.Iv, data);
        else if (seal.Algorithm.EndsWith("-gcm", StringComparison.OrdinalIgnoreCase))
        {
            // The vector stands before the data as well, as XML encryption has it.
            var body = seal.Iv.Length > 0 && data.AsSpan().StartsWith(seal.Iv) ? data.AsSpan(seal.Iv.Length) : data;
            if (AesGcmMode.Decrypt(key, seal.Iv, body) is not { } opened)
                return null;
            packed = opened;
        }
        else if (seal.Algorithm.EndsWith("-cbc", StringComparison.OrdinalIgnoreCase))
        {
            if (data.Length == 0 || data.Length % 16 != 0 || seal.Iv.Length != 16)
                throw new InvalidDataException("An encrypted entry is cut short.");
            packed = OfficeCrypto.DecryptCbc(key, seal.Iv, data);
            // The last byte says how many were put behind to fill the last block.
            var fill = packed[^1];
            if (fill is < 1 or > 16)
                return null;
            packed = packed[..^fill];
        }
        else
            throw new NotSupportedException($"The file is encrypted in a way that is not known: {seal.Algorithm}.");
        if (seal.Checksum is { } expected && seal.ChecksumType is { } kind)
        {
            var head = kind.EndsWith("1k", StringComparison.OrdinalIgnoreCase) ? packed.AsSpan(0, Math.Min(1024, packed.Length)) : packed.AsSpan();
            var sum = kind.Contains("256", StringComparison.Ordinal) ? SHA256.HashData(head) : Sha1(head);
            if (!sum.AsSpan().SequenceEqual(expected))
                return null;
        }
        try
        {
            return Unpacked(packed, limit);
        }
        catch (InvalidDataException) when (seal.Checksum == null)
        {
            return null;
        }
    }

    static byte[] Unpacked(byte[] packed, long limit)
    {
        using var unpacked = new MemoryStream();
        using var stream = new DeflateStream(new MemoryStream(packed), CompressionMode.Decompress);
        var chunk = new byte[81920];
        int read;
        while ((read = stream.Read(chunk)) > 0)
        {
            unpacked.Write(chunk, 0, read);
            if (unpacked.Length > limit)
                throw new InvalidDataException("An encrypted entry unpacks to more than a document's part may be.");
        }
        return unpacked.ToArray();
    }

    /// <summary>
    /// A package enciphered as a whole, as LibreOffice has done it since 2024: packed once more, it is the one entry of another. What is
    /// signed in it stays as it was signed.
    /// </summary>
    /// <param name="type">What kind of document it is.</param>
    /// <param name="version">The version its manifest names.</param>
    public static byte[] Whole(byte[] package, string type, string version, string password)
    {
        const int Passes = 3, Memory = 1 << 16, Lanes = 4;
        var (iv, salt) = (RandomNumberGenerator.GetBytes(12), RandomNumberGenerator.GetBytes(16));
        var key = Argon2.Id(SHA256.HashData(Encoding.UTF8.GetBytes(password)), salt, Passes, Memory, Lanes, 32);
        byte[] data = [.. iv, .. AesGcmMode.Encrypt(key, iv, Packed(package))];
        var (m, own) = (OdfNs.Manifest, OdfNs.Loext);
        var manifest = new XElement(m + "manifest", new XAttribute(XNamespace.Xmlns + "manifest", m.NamespaceName), new XAttribute(XNamespace.Xmlns + "loext", own.NamespaceName), new XAttribute(m + "version", version),
            new XElement(m + "file-entry", new XAttribute(m + "full-path", OdfPackage.WholeName), new XAttribute(m + "media-type", type), new XAttribute(m + "size", package.Length),
                new XElement(m + "encryption-data",
                    new XElement(m + "algorithm", new XAttribute(m + "algorithm-name", "http://www.w3.org/2009/xmlenc11#aes256-gcm"), new XAttribute(m + "initialisation-vector", Convert.ToBase64String(iv))),
                    new XElement(m + "start-key-generation", new XAttribute(m + "start-key-generation-name", "http://www.w3.org/2001/04/xmlenc#sha256"), new XAttribute(m + "key-size", 32)),
                    new XElement(m + "key-derivation", new XAttribute(m + "key-derivation-name", "urn:org:documentfoundation:names:experimental:office:manifest:argon2id"),
                        new XAttribute(own + "argon2-iterations", Passes), new XAttribute(own + "argon2-memory", Memory), new XAttribute(own + "argon2-lanes", Lanes),
                        new XAttribute(m + "salt", Convert.ToBase64String(salt)), new XAttribute(m + "key-size", 32)))));
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            Put("mimetype", Encoding.ASCII.GetBytes(type), CompressionLevel.NoCompression);
            Put(OdfPackage.WholeName, data, CompressionLevel.NoCompression);
            Put(OdfPackage.ManifestName, OdfPackageWriter.Bytes(manifest), CompressionLevel.Optimal);

            void Put(string name, byte[] bytes, CompressionLevel level)
            {
                var entry = zip.CreateEntry(name, level);
                entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var stream = entry.Open();
                stream.Write(bytes);
            }
        }
        return buffer.ToArray();
    }

    static byte[] Packed(byte[] plain)
    {
        using var buffer = new MemoryStream();
        using (var stream = new DeflateStream(buffer, CompressionLevel.Optimal, leaveOpen: true))
            stream.Write(plain);
        return buffer.ToArray();
    }

    public const int Rounds = 100_000;

    /// <summary>
    /// Packs and enciphers an entry as ODF 1.2 has it and writes what the manifest says of it. All entries of a file have one
    /// salt, so that one key opens them; each has a vector of its own.
    /// </summary>
    public static (byte[] Data, XElement Manifest) Close(byte[] key, byte[] salt, byte[] plain)
    {
        var packed = Packed(plain);
        var iv = RandomNumberGenerator.GetBytes(16);
        var fill = 16 - packed.Length % 16;
        var padded = new byte[packed.Length + fill];
        packed.CopyTo(padded, 0);
        RandomNumberGenerator.Fill(padded.AsSpan(packed.Length));
        padded[^1] = (byte)fill;
        var data = OfficeCrypto.EncryptCbc(key, iv, padded);
        var m = OdfNs.Manifest;
        return (data, new XElement(m + "encryption-data",
            new XAttribute(m + "checksum-type", "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha256-1k"),
            new XAttribute(m + "checksum", Convert.ToBase64String(SHA256.HashData(packed.AsSpan(0, Math.Min(1024, packed.Length))))),
            new XElement(m + "algorithm", new XAttribute(m + "algorithm-name", "http://www.w3.org/2001/04/xmlenc#aes256-cbc"), new XAttribute(m + "initialisation-vector", Convert.ToBase64String(iv))),
            new XElement(m + "key-derivation", new XAttribute(m + "key-derivation-name", "PBKDF2"), new XAttribute(m + "key-size", 32), new XAttribute(m + "iteration-count", Rounds),
                new XAttribute(m + "salt", Convert.ToBase64String(salt))),
            new XElement(m + "start-key-generation", new XAttribute(m + "start-key-generation-name", "http://www.w3.org/2000/09/xmldsig#sha256"), new XAttribute(m + "key-size", 32))));
    }

    /// <summary>A new salt and the key it makes of a password.</summary>
    public static (byte[] Key, byte[] Salt) NewKey(string password)
    {
        var salt = RandomNumberGenerator.GetBytes(16);
        return (Rfc2898DeriveBytes.Pbkdf2(SHA256.HashData(Encoding.UTF8.GetBytes(password)), salt, Rounds, HashAlgorithmName.SHA1, 32), salt);
    }
}

/// <summary>
/// Blowfish (B. Schneier, 1993) in the feedback mode OpenDocument 1.0 uses it in: whole blocks of 64 bits fed back. Its tables
/// are the digits of pi behind the point, which are calculated.
/// </summary>
sealed class Blowfish
{
    static readonly Lazy<uint[]> Pi = new(() =>
    {
        // Pi by Machin's formula, 16 atan(1/5) - 4 atan(1/239), as a whole number of 2^-bits.
        const int Words = 18 + 4 * 256, Bits = Words * 32, Guard = 64;
        var one = BigInteger.One << (Bits + Guard);
        BigInteger Arc(int x)
        {
            var (term, sum, square) = (one / x, BigInteger.Zero, x * x);
            for (var n = 1; !term.IsZero; n += 2)
            {
                sum += n % 4 == 1 ? term / n : -(term / n);
                term /= square;
            }
            return sum;
        }
        var fraction = (16 * Arc(5) - 4 * Arc(239) >> Guard) - (new BigInteger(3) << Bits);
        var bytes = fraction.ToByteArray(isUnsigned: true, isBigEndian: true);
        var whole = new byte[Words * 4];
        bytes.CopyTo(whole, whole.Length - bytes.Length);
        return [.. Enumerable.Range(0, Words).Select(i => BinaryPrimitives.ReadUInt32BigEndian(whole.AsSpan(i * 4)))];
    });

    readonly uint[] p = Pi.Value[..18], s = Pi.Value[18..];

    public Blowfish(byte[] key)
    {
        for (var (i, at) = (0, 0); i < 18; i++)
        {
            uint word = 0;
            for (var k = 0; k < 4; k++, at++)
                word = word << 8 | key[at % key.Length];
            p[i] ^= word;
        }
        var (left, right) = (0u, 0u);
        for (var i = 0; i < 18; i += 2)
        {
            Encrypt(ref left, ref right);
            (p[i], p[i + 1]) = (left, right);
        }
        for (var i = 0; i < s.Length; i += 2)
        {
            Encrypt(ref left, ref right);
            (s[i], s[i + 1]) = (left, right);
        }
    }

    void Encrypt(ref uint left, ref uint right)
    {
        for (var i = 0; i < 16; i += 2)
        {
            left ^= p[i];
            right ^= F(left);
            right ^= p[i + 1];
            left ^= F(right);
        }
        (left, right) = (right ^ p[17], left ^ p[16]);
    }

    uint F(uint x) => ((s[x >> 24] + s[256 + (x >> 16 & 255)]) ^ s[512 + (x >> 8 & 255)]) + s[768 + (x & 255)];

    public byte[] DecryptCfb(byte[] iv, byte[] data)
    {
        if (iv.Length < 8)
            throw new InvalidDataException("An encrypted entry has no vector to begin with.");
        var plain = new byte[data.Length];
        var (left, right) = (BinaryPrimitives.ReadUInt32BigEndian(iv), BinaryPrimitives.ReadUInt32BigEndian(iv.AsSpan(4)));
        Span<byte> stream = stackalloc byte[8], block = stackalloc byte[8];
        for (var at = 0; at < data.Length; at += 8)
        {
            Encrypt(ref left, ref right);
            BinaryPrimitives.WriteUInt32BigEndian(stream, left);
            BinaryPrimitives.WriteUInt32BigEndian(stream[4..], right);
            var count = Math.Min(8, data.Length - at);
            for (var i = 0; i < count; i++)
                plain[at + i] = (byte)(data[at + i] ^ stream[i]);
            block.Clear();
            data.AsSpan(at, count).CopyTo(block);
            (left, right) = (BinaryPrimitives.ReadUInt32BigEndian(block), BinaryPrimitives.ReadUInt32BigEndian(block[4..]));
        }
        return plain;
    }
}

/// <summary>AES in Galois/Counter Mode (NIST SP 800-38D) over the engine's own block cipher calls, for where the platform has none.</summary>
static class AesGcmMode
{
    /// <summary>The data without its tag of 16 bytes at the end, decrypted; null where the tag does not fit.</summary>
    public static byte[]? Decrypt(byte[] key, byte[] iv, ReadOnlySpan<byte> data)
    {
        if (data.Length < 16 || iv.Length != 12)
            throw new InvalidDataException("An encrypted entry is cut short.");
        var cipher = data[..^16];
        var stream = Stream(key, iv, cipher.Length);
        return CryptographicOperations.FixedTimeEquals(Tag(stream, cipher), data[^16..]) ? Through(stream, cipher) : null;
    }

    /// <summary>The data enciphered, with its tag of 16 bytes behind it.</summary>
    public static byte[] Encrypt(byte[] key, byte[] iv, ReadOnlySpan<byte> plain)
    {
        var stream = Stream(key, iv, plain.Length);
        var cipher = Through(stream, plain);
        return [.. cipher, .. Tag(stream, cipher)];
    }

    /// <summary>
    /// The blocks counted up from the vector, enciphered: the zeros its tag is made with, one for the tag, the others for the
    /// data. In CBC mode each block would take in the one before, so that they go through one by one.
    /// </summary>
    static byte[] Stream(byte[] key, byte[] iv, int length)
    {
        var blocks = (length + 15) / 16;
        var counters = new byte[(blocks + 2) * 16];
        for (var i = 1; i < blocks + 2; i++)
        {
            iv.CopyTo(counters, i * 16);
            BinaryPrimitives.WriteUInt32BigEndian(counters.AsSpan(i * 16 + 12), (uint)i);
        }
        return OfficeCrypto.EncryptEcb(key, counters);
    }

    static byte[] Tag(byte[] stream, ReadOnlySpan<byte> cipher)
    {
        var sum = Hash(stream.AsSpan(0, 16), cipher);
        for (var i = 0; i < 16; i++)
            sum[i] ^= stream[16 + i];
        return sum;
    }

    static byte[] Through(byte[] stream, ReadOnlySpan<byte> data)
    {
        var result = data.ToArray();
        for (var i = 0; i < result.Length; i++)
            result[i] ^= stream[32 + i];
        return result;
    }

    /// <summary>GHASH of the data, nothing before it: products in GF(2^128).</summary>
    static byte[] Hash(ReadOnlySpan<byte> key, ReadOnlySpan<byte> data)
    {
        // The multiples of the key by the sixteen values of four bits, for each of the 32 places: 512 values of 128 bits.
        var table = new UInt128[32 * 16];
        var power = BinaryPrimitives.ReadUInt128BigEndian(key);
        var reduce = new UInt128(0xE100000000000000, 0);
        for (var place = 0; place < 32; place++)
        {
            for (var bit = 8; bit > 0; bit >>= 1)
            {
                for (var value = 0; value < 16; value++)
                {
                    if ((value & bit) != 0)
                        table[place * 16 + value] ^= power;
                }
                var odd = (power & 1) != 0;
                power >>= 1;
                if (odd)
                    power ^= reduce;
            }
        }
        UInt128 Times(UInt128 x)
        {
            UInt128 product = 0;
            for (var place = 0; place < 32; place++)
                product ^= table[place * 16 + (int)(uint)(x >> (124 - 4 * place) & 15)];
            return product;
        }
        UInt128 sum = 0;
        Span<byte> block = stackalloc byte[16];
        for (var at = 0; at < data.Length; at += 16)
        {
            block.Clear();
            data.Slice(at, Math.Min(16, data.Length - at)).CopyTo(block);
            sum = Times(sum ^ BinaryPrimitives.ReadUInt128BigEndian(block));
        }
        sum = Times(sum ^ new UInt128(0, (ulong)data.Length * 8));
        var result = new byte[16];
        BinaryPrimitives.WriteUInt128BigEndian(result, sum);
        return result;
    }
}

/// <summary>Argon2id, version 1.3 (RFC 9106), and the BLAKE2b (RFC 7693) it is built on.</summary>
static class Argon2
{
    const int Slices = 4;

    /// <param name="memory">In blocks of 1024 bytes.</param>
    public static byte[] Id(byte[] password, byte[] salt, int rounds, int memory, int lanes, int length)
    {
        static byte[] Number(int value)
        {
            var bytes = new byte[4];
            BinaryPrimitives.WriteInt32LittleEndian(bytes, value);
            return bytes;
        }
        var first = Blake2b([.. Number(lanes), .. Number(length), .. Number(memory), .. Number(rounds), .. Number(0x13), .. Number(2), .. Number(password.Length), .. password,
            .. Number(salt.Length), .. salt, .. Number(0), .. Number(0)], 64);
        var segment = memory / (Slices * lanes);
        var columns = segment * Slices;
        var blocks = new ulong[lanes][];
        for (var lane = 0; lane < lanes; lane++)
        {
            blocks[lane] = new ulong[columns * 128];
            for (var column = 0; column < 2; column++)
            {
                var bytes = Long([.. first, .. Number(column), .. Number(lane)], 1024);
                for (var i = 0; i < 128; i++)
                    blocks[lane][column * 128 + i] = BinaryPrimitives.ReadUInt64LittleEndian(bytes.AsSpan(i * 8));
            }
        }
        for (var pass = 0; pass < rounds; pass++)
        {
            for (var slice = 0; slice < Slices; slice++)
            {
                var (at, part) = (pass, slice);
                if (lanes > 1 && !OperatingSystem.IsBrowser())
                    Parallel.For(0, lanes, lane => Fill(blocks, at, part, lane, segment, columns, rounds));
                else
                {
                    for (var lane = 0; lane < lanes; lane++)
                        Fill(blocks, at, part, lane, segment, columns, rounds);
                }
            }
        }
        var last = new ulong[128];
        for (var lane = 0; lane < lanes; lane++)
        {
            for (var i = 0; i < 128; i++)
                last[i] ^= blocks[lane][(columns - 1) * 128 + i];
        }
        var end = new byte[1024];
        for (var i = 0; i < 128; i++)
            BinaryPrimitives.WriteUInt64LittleEndian(end.AsSpan(i * 8), last[i]);
        return Long(end, length);
    }

    /// <summary>Fills a quarter of a lane: in the first half of the first pass the places looked back at are not told by the data.</summary>
    static void Fill(ulong[][] blocks, int pass, int slice, int lane, int segment, int columns, int rounds)
    {
        var lanes = blocks.Length;
        var independent = pass == 0 && slice < Slices / 2;
        var (input, addresses, zero) = (new ulong[128], new ulong[128], new ulong[128]);
        if (independent)
            (input[0], input[1], input[2], input[3], input[4], input[5]) = ((ulong)pass, (ulong)lane, (ulong)slice, (ulong)(lanes * columns), (ulong)rounds, 2);
        var own = blocks[lane];
        for (var i = pass == 0 && slice == 0 ? 2 : 0; i < segment; i++)
        {
            if (independent && (i % 128 == 0 || i == 2))
            {
                if (i % 128 == 0 || input[6] == 0)
                {
                    input[6]++;
                    Mix(zero, input, addresses, 0, false);
                    Mix(zero, addresses.ToArray(), addresses, 0, false);
                }
            }
            var column = slice * segment + i;
            var before = (column == 0 ? columns : column) - 1;
            var random = independent ? addresses[i % 128] : own[before * 128];
            var other = pass == 0 && slice == 0 ? lane : (int)((random >> 32) % (ulong)lanes);
            // How many blocks may be looked back at, and the first of them.
            var same = other == lane;
            var finished = pass == 0 ? slice * segment : columns - segment;
            var area = (ulong)(finished + (same ? i - 1 : i == 0 ? -1 : 0));
            var x = random & 0xFFFFFFFF;
            x = x * x >> 32;
            var back = area - 1 - (area * x >> 32);
            var start = pass == 0 ? 0 : (slice + 1) % Slices * segment;
            var reference = (int)(((ulong)start + back) % (ulong)columns);
            Mix(own.AsSpan(before * 128, 128), blocks[other].AsSpan(reference * 128, 128), own, column * 128, pass > 0);
        }
    }

    /// <summary>The compression function G of two blocks, written into a third, or mixed into what stands there.</summary>
    static void Mix(ReadOnlySpan<ulong> x, ReadOnlySpan<ulong> y, ulong[] target, int at, bool into)
    {
        Span<ulong> r = stackalloc ulong[128], z = stackalloc ulong[128];
        for (var i = 0; i < 128; i++)
            r[i] = x[i] ^ y[i];
        r.CopyTo(z);
        for (var i = 0; i < 128; i += 16)
            Round(z, i, i + 1, i + 2, i + 3, i + 4, i + 5, i + 6, i + 7, i + 8, i + 9, i + 10, i + 11, i + 12, i + 13, i + 14, i + 15);
        for (var i = 0; i < 16; i += 2)
            Round(z, i, i + 1, i + 16, i + 17, i + 32, i + 33, i + 48, i + 49, i + 64, i + 65, i + 80, i + 81, i + 96, i + 97, i + 112, i + 113);
        for (var i = 0; i < 128; i++)
            target[at + i] = (into ? target[at + i] : 0) ^ r[i] ^ z[i];
    }

    static void Round(Span<ulong> v, int v0, int v1, int v2, int v3, int v4, int v5, int v6, int v7, int v8, int v9, int v10, int v11, int v12, int v13, int v14, int v15)
    {
        Quarter(ref v[v0], ref v[v4], ref v[v8], ref v[v12]);
        Quarter(ref v[v1], ref v[v5], ref v[v9], ref v[v13]);
        Quarter(ref v[v2], ref v[v6], ref v[v10], ref v[v14]);
        Quarter(ref v[v3], ref v[v7], ref v[v11], ref v[v15]);
        Quarter(ref v[v0], ref v[v5], ref v[v10], ref v[v15]);
        Quarter(ref v[v1], ref v[v6], ref v[v11], ref v[v12]);
        Quarter(ref v[v2], ref v[v7], ref v[v8], ref v[v13]);
        Quarter(ref v[v3], ref v[v4], ref v[v9], ref v[v14]);
    }

    static void Quarter(ref ulong a, ref ulong b, ref ulong c, ref ulong d)
    {
        static ulong Product(ulong x, ulong y) => 2 * (x & 0xFFFFFFFF) * (y & 0xFFFFFFFF);
        a += b + Product(a, b);
        d = BitOperations.RotateRight(d ^ a, 32);
        c += d + Product(c, d);
        b = BitOperations.RotateRight(b ^ c, 24);
        a += b + Product(a, b);
        d = BitOperations.RotateRight(d ^ a, 16);
        c += d + Product(c, d);
        b = BitOperations.RotateRight(b ^ c, 63);
    }

    /// <summary>The hash H' of any length (RFC 9106, 3.3).</summary>
    static byte[] Long(byte[] data, int length)
    {
        var size = new byte[4];
        BinaryPrimitives.WriteInt32LittleEndian(size, length);
        if (length <= 64)
            return Blake2b([.. size, .. data], length);
        var result = new byte[length];
        var part = Blake2b([.. size, .. data], 64);
        var at = 0;
        for (; length - at > 64; at += 32)
        {
            part.AsSpan(0, 32).CopyTo(result.AsSpan(at));
            part = Blake2b(part, length - at - 32 > 64 ? 64 : length - at - 32);
        }
        part.CopyTo(result, at);
        return result;
    }

    static readonly ulong[] Initial =
    [
        0x6a09e667f3bcc908, 0xbb67ae8584caa73b, 0x3c6ef372fe94f82b, 0xa54ff53a5f1d36f1, 0x510e527fade682d1, 0x9b05688c2b3e6c1f, 0x1f83d9abfb41bd6b, 0x5be0cd19137e2179,
    ];

    static readonly byte[] Orders =
    [
        0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 14, 10, 4, 8, 9, 15, 13, 6, 1, 12, 0, 2, 11, 7, 5, 3, 11, 8, 12, 0, 5, 2, 15, 13, 10, 14, 3, 6, 7, 1, 9, 4,
        7, 9, 3, 1, 13, 12, 11, 14, 2, 6, 5, 10, 4, 0, 15, 8, 9, 0, 5, 7, 2, 4, 10, 15, 14, 1, 11, 12, 6, 8, 3, 13, 2, 12, 6, 10, 0, 11, 8, 3, 4, 13, 7, 5, 15, 14, 1, 9,
        12, 5, 1, 15, 14, 13, 4, 10, 0, 7, 6, 3, 9, 2, 8, 11, 13, 11, 7, 14, 12, 1, 3, 9, 5, 0, 15, 4, 8, 6, 2, 10, 6, 15, 14, 9, 11, 3, 0, 8, 12, 2, 13, 7, 1, 4, 10, 5,
        10, 2, 8, 4, 7, 6, 1, 5, 15, 11, 9, 14, 3, 12, 13, 0,
    ];

    /// <summary>BLAKE2b without a key, 1 to 64 bytes long.</summary>
    public static byte[] Blake2b(byte[] data, int length)
    {
        var h = Initial.ToArray();
        h[0] ^= 0x01010000 ^ (ulong)length;
        Span<ulong> m = stackalloc ulong[16], v = stackalloc ulong[16];
        Span<byte> block = stackalloc byte[128];
        var at = 0;
        bool last;
        do
        {
            var count = Math.Min(128, data.Length - at);
            block.Clear();
            data.AsSpan(at, count).CopyTo(block);
            at += count;
            last = at >= data.Length;
            for (var i = 0; i < 16; i++)
                m[i] = BinaryPrimitives.ReadUInt64LittleEndian(block[(i * 8)..]);
            h.CopyTo(v);
            Initial.CopyTo(v[8..]);
            v[12] ^= (ulong)at;
            if (last)
                v[14] = ~v[14];
            for (var round = 0; round < 12; round++)
            {
                var order = Orders.AsSpan(round % 10 * 16, 16);
                Step(v, 0, 4, 8, 12, m[order[0]], m[order[1]]);
                Step(v, 1, 5, 9, 13, m[order[2]], m[order[3]]);
                Step(v, 2, 6, 10, 14, m[order[4]], m[order[5]]);
                Step(v, 3, 7, 11, 15, m[order[6]], m[order[7]]);
                Step(v, 0, 5, 10, 15, m[order[8]], m[order[9]]);
                Step(v, 1, 6, 11, 12, m[order[10]], m[order[11]]);
                Step(v, 2, 7, 8, 13, m[order[12]], m[order[13]]);
                Step(v, 3, 4, 9, 14, m[order[14]], m[order[15]]);
            }
            for (var i = 0; i < 8; i++)
                h[i] ^= v[i] ^ v[i + 8];
        }
        while (!last);
        var whole = new byte[64];
        for (var i = 0; i < 8; i++)
            BinaryPrimitives.WriteUInt64LittleEndian(whole.AsSpan(i * 8), h[i]);
        return whole[..length];

        static void Step(Span<ulong> v, int a, int b, int c, int d, ulong x, ulong y)
        {
            v[a] += v[b] + x;
            v[d] = BitOperations.RotateRight(v[d] ^ v[a], 32);
            v[c] += v[d];
            v[b] = BitOperations.RotateRight(v[b] ^ v[c], 24);
            v[a] += v[b] + y;
            v[d] = BitOperations.RotateRight(v[d] ^ v[a], 16);
            v[c] += v[d];
            v[b] = BitOperations.RotateRight(v[b] ^ v[c], 63);
        }
    }
}
