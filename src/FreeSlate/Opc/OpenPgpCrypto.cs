using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using Org.BouncyCastle.Crypto;
using Org.BouncyCastle.Crypto.Digests;
using Org.BouncyCastle.Crypto.Engines;
using Org.BouncyCastle.Crypto.Generators;
using Org.BouncyCastle.Crypto.Modes;
using Org.BouncyCastle.Crypto.Parameters;

namespace FreeSlate.Opc;

/// <summary>
/// The ciphers, their modes, the digests and the ways to a key that OpenPGP names by numbers (RFC 9580, sections 3.7, 5.13, 9 and 11).
/// All of it is managed code: a browser has none of the ciphers.
/// </summary>
static class OpenPgpCrypto
{
    /// <summary>The numbers of what the engine writes with.</summary>
    public const int Aes256 = 9, Sha1 = 2, Sha256 = 8, Sha512 = 10, Ocb = 2;

    /// <summary>A block cipher, and how long its keys are.</summary>
    /// <exception cref="NotSupportedException">None has that number.</exception>
    public static (IBlockCipher Engine, int Size) Cipher(int id) => id switch
    {
        1 => (new IdeaEngine(), 16),
        2 => (new DesEdeEngine(), 24),
        3 => (new Cast5Engine(), 16),
        4 => (new BlowfishEngine(), 16),
        7 or 8 or 9 => (new AesEngine(), 16 + 8 * (id - 7)),
        10 => (new TwofishEngine(), 32),
        11 or 12 or 13 => (new CamelliaEngine(), 16 + 8 * (id - 11)),
        _ => throw new NotSupportedException($"OpenPGP data is encrypted with a cipher that is not known (number {id})."),
    };

    /// <exception cref="NotSupportedException">None has that number.</exception>
    public static IDigest Digest(int id) => id switch
    {
        1 => new MD5Digest(),
        2 => new Sha1Digest(),
        3 => new RipeMD160Digest(),
        8 => new Sha256Digest(),
        9 => new Sha384Digest(),
        10 => new Sha512Digest(),
        11 => new Sha224Digest(),
        12 => new Sha3Digest(256),
        14 => new Sha3Digest(512),
        _ => throw new NotSupportedException($"OpenPGP data has a digest that is not known (number {id})."),
    };

    /// <summary>Whether a digest is one of these.</summary>
    public static bool HasDigest(int id) => id is (>= 1 and <= 3) or (>= 8 and <= 12) or 14;

    public static byte[] Hash(int id, params ReadOnlySpan<byte[]> parts)
    {
        var digest = Digest(id);
        foreach (var part in parts)
            digest.BlockUpdate(part, 0, part.Length);
        return Finish(digest);
    }

    public static byte[] Finish(IDigest digest)
    {
        var result = new byte[digest.GetDigestSize()];
        digest.DoFinal(result, 0);
        return result;
    }

    /// <summary>
    /// Data in the feedback mode of OpenPGP (12.9): each block is mixed with the one before it, enciphered. A last block may be
    /// shorter than others.
    /// </summary>
    public static byte[] Feedback(int cipher, byte[] key, byte[] vector, byte[] data, bool close)
    {
        var (engine, size) = Cipher(cipher);
        if (key.Length != size)
            throw new InvalidDataException("The key in the OpenPGP data has another length than its cipher wants.");
        engine.Init(true, new KeyParameter(key));
        var (before, stream, result) = (vector.ToArray(), new byte[engine.GetBlockSize()], new byte[data.Length]);
        for (var at = 0; at < data.Length; at += stream.Length)
        {
            engine.ProcessBlock(before, 0, stream, 0);
            var count = Math.Min(stream.Length, data.Length - at);
            for (var i = 0; i < count; i++)
                result[at + i] = (byte)(data[at + i] ^ stream[i]);
            (close ? result : data).AsSpan(at, count).CopyTo(before);
        }
        return result;
    }

    /// <summary>How long the number is that a mode with a tag (5.13.3 to 5.13.5: EAX, OCB, GCM) takes for each piece of data.</summary>
    /// <exception cref="NotSupportedException">There is no mode of that number.</exception>
    public static int Nonce(int mode) => mode switch
    {
        1 => 16,
        2 => 15,
        3 => 12,
        _ => throw new NotSupportedException($"OpenPGP data is encrypted in a mode that is not known (number {mode})."),
    };

    /// <summary>Data in a mode that has a tag of 16 bytes behind it; null where that does not fit.</summary>
    /// <param name="beside">What the tag is of beside the data.</param>
    public static byte[]? Tagged(int cipher, int mode, byte[] key, byte[] nonce, byte[] beside, byte[] data, bool close)
    {
        var (engine, size) = Cipher(cipher);
        if (key.Length != size || engine.GetBlockSize() != 16 || nonce.Length != Nonce(mode))
            throw new InvalidDataException("The key in the OpenPGP data has another length than its cipher wants.");
        IAeadCipher tagged = mode switch { 1 => new EaxBlockCipher(engine), 2 => new OcbBlockCipher(engine, Cipher(cipher).Engine), _ => new GcmBlockCipher(engine) };
        tagged.Init(close, new AeadParameters(new KeyParameter(key), 128, nonce, beside));
        if (!close && data.Length < 16)
            return null;
        try
        {
            var result = new byte[tagged.GetOutputSize(data.Length)];
            var length = tagged.ProcessBytes(data, 0, data.Length, result, 0);
            length += tagged.DoFinal(result, length);
            return result[..length];
        }
        catch (InvalidCipherTextException)
        {
            return null;
        }
    }

    /// <summary>A key made of another secret one (RFC 5869).</summary>
    public static byte[] Derived(int hash, byte[] secret, byte[]? salt, byte[] info, int length)
    {
        var generator = new HkdfBytesGenerator(Digest(hash));
        generator.Init(new HkdfParameters(secret, salt, info));
        var result = new byte[length];
        generator.GenerateBytes(result, 0, length);
        return result;
    }

    /// <summary>A key enciphered with another one (RFC 3394).</summary>
    public static byte[] Wrap(byte[] with, byte[] key)
    {
        var engine = new AesEngine();
        engine.Init(true, new KeyParameter(with));
        byte[] result = [0xA6, 0xA6, 0xA6, 0xA6, 0xA6, 0xA6, 0xA6, 0xA6, .. key];
        var (count, block) = (key.Length / 8, new byte[16]);
        for (var step = 0; step < 6 * count; step++)
        {
            var at = 8 * (step % count + 1);
            result.AsSpan(0, 8).CopyTo(block);
            result.AsSpan(at, 8).CopyTo(block.AsSpan(8));
            engine.ProcessBlock(block, 0, block, 0);
            BinaryPrimitives.WriteUInt64BigEndian(result, BinaryPrimitives.ReadUInt64BigEndian(block) ^ (ulong)(step + 1));
            block.AsSpan(8).CopyTo(result.AsSpan(at));
        }
        return result;
    }

    /// <summary>The key that was enciphered with another one (RFC 3394); null where it was another than this.</summary>
    public static byte[]? Unwrap(byte[] with, byte[] data)
    {
        if (data.Length < 24 || data.Length % 8 != 0)
            return null;
        var engine = new AesEngine();
        engine.Init(false, new KeyParameter(with));
        var (result, count, block) = (data.ToArray(), data.Length / 8 - 1, new byte[16]);
        for (var step = 6 * count - 1; step >= 0; step--)
        {
            var at = 8 * (step % count + 1);
            BinaryPrimitives.WriteUInt64BigEndian(block, BinaryPrimitives.ReadUInt64BigEndian(result) ^ (ulong)(step + 1));
            result.AsSpan(at, 8).CopyTo(block.AsSpan(8));
            engine.ProcessBlock(block, 0, block, 0);
            block.AsSpan(0, 8).CopyTo(result);
            block.AsSpan(8).CopyTo(result.AsSpan(at));
        }
        return result.AsSpan(0, 8).IndexOfAnyExcept((byte)0xA6) < 0 ? result[8..] : null;
    }
}

/// <summary>How a passphrase becomes a key (RFC 9580, 3.7.1).</summary>
/// <param name="Kind">0 its digest, 1 with a salt before it, 3 both over and over, 4 Argon2; 101 GnuPG's word that the secret key is not there.</param>
/// <param name="Count">How many bytes are hashed; for Argon2 how often its memory is gone through.</param>
sealed record OpenPgpStretching(int Kind, int Hash, byte[] Salt, int Count, int Lanes = 0, int Memory = 0)
{
    /// <summary>The kind that says that the secret key is elsewhere, on a card or with another computer.</summary>
    public const int Elsewhere = 101;

    /// <exception cref="NotSupportedException">There is no kind of that number.</exception>
    public static OpenPgpStretching Read(OpenPgpFields fields)
    {
        var kind = fields.Byte();
        switch (kind)
        {
            case 0:
                return new OpenPgpStretching(kind, fields.Byte(), [], 0);
            case 1:
                return new OpenPgpStretching(kind, fields.Byte(), fields.Bytes(8), 0);
            case 3:
                var (hash, salt, count) = (fields.Byte(), fields.Bytes(8), fields.Byte());
                return new OpenPgpStretching(kind, hash, salt, 16 + (count & 15) << (count >> 4) + 6);
            case 4:
                salt = fields.Bytes(16);
                var (passes, lanes, memory) = (fields.Byte(), fields.Byte(), fields.Byte());
                if (memory > 30 || !Odf.Argon2.Takes(passes, 1 << memory, lanes))
                    throw new InvalidDataException("The secret key asks for its passphrase in a way no program does.");
                return new OpenPgpStretching(kind, 0, salt, passes, lanes, 1 << memory);
            case Elsewhere:
                return new OpenPgpStretching(kind, 0, [], 0);
            default:
                throw new NotSupportedException($"The secret key is protected in a way that is not known (number {kind}).");
        }
    }

    /// <summary>The key of so many bytes a passphrase becomes.</summary>
    public byte[] Key(string passphrase, int size)
    {
        var text = Encoding.UTF8.GetBytes(passphrase);
        if (Kind == 4)
            return Odf.Argon2.Id(text, Salt, Count, Memory, Lanes, size);
        byte[] once = [.. Salt, .. text];
        var all = Math.Max(Count, once.Length);
        // The same bytes over and over are gone through faster in long pieces.
        var piece = new byte[once.Length == 0 ? 0 : Math.Min(all, (65536 / once.Length + 1) * once.Length)];
        for (var i = 0; i < piece.Length; i++)
            piece[i] = once[i % once.Length];
        var key = new List<byte>();
        // Where one digest is too short for the key, others are made with zeros before.
        for (var zeros = 0; key.Count < size; zeros++)
            key.AddRange(Digest(new byte[zeros], piece, all));
        return [.. key.Take(size)];
    }

    /// <summary>The digest of some bytes and of so many of a piece that comes over and over. GnuPG has 65 million of them, which .NET's own digests go through many times faster.</summary>
    byte[] Digest(byte[] before, byte[] piece, int count)
    {
        if (Hash is OpenPgpCrypto.Sha1 or OpenPgpCrypto.Sha256 or OpenPgpCrypto.Sha512)
        {
            using var fast = IncrementalHash.CreateHash(Hash switch { OpenPgpCrypto.Sha1 => HashAlgorithmName.SHA1, OpenPgpCrypto.Sha256 => HashAlgorithmName.SHA256, _ => HashAlgorithmName.SHA512 });
            fast.AppendData(before);
            for (var at = 0; at < count; at += piece.Length)
                fast.AppendData(piece, 0, Math.Min(piece.Length, count - at));
            return fast.GetHashAndReset();
        }
        var digest = OpenPgpCrypto.Digest(Hash);
        digest.BlockUpdate(before, 0, before.Length);
        for (var at = 0; at < count; at += piece.Length)
            digest.BlockUpdate(piece, 0, Math.Min(piece.Length, count - at));
        return OpenPgpCrypto.Finish(digest);
    }
}
