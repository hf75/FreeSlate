using System.Buffers.Binary;
using System.IO.Compression;
using System.Security.Cryptography;
using Org.BouncyCastle.Utilities.Bzip2;

namespace FreeSlate.Opc;

/// <summary>
/// Messages of OpenPGP (RFC 9580, sections 5.1, 5.13 and 10.3) for the holders of keys, as they carry the key of a file of OpenDocument.
/// Those that nothing keeps from being changed on the way (5.7) are refused.
/// </summary>
static class OpenPgpMessage
{
    /// <summary>The most a message may unpack to, and how often it may be packed: it holds the key of a file, 32 bytes.</summary>
    const int Largest = 1 << 20, Deepest = 4;

    /// <summary>For how many keys a message may be: opening one that does not say for which takes its time for each.</summary>
    const int Most = 1000;

    /// <summary>For whom a message is: the fingerprints of the keys it was encrypted for or their numbers, in hexadecimal digits; empty for one that keeps it to itself.</summary>
    /// <exception cref="InvalidDataException">The bytes are no message.</exception>
    public static List<string> For(byte[] message) => Sent(OpenPgpPacket.Read(message)).ConvertAll(s => Convert.ToHexString(s.Key));

    /// <summary>What of a message is sent to one key: the newer form names it by its version and its fingerprint, the older one by its number, which is zero where it is not to be known.</summary>
    static List<(int Version, int Of, byte[] Key, int Algorithm, byte[] Data)> Sent(List<OpenPgpPacket> packets)
    {
        var all = new List<(int, int, byte[], int, byte[])>();
        foreach (var packet in packets.Where(p => p.Kind == OpenPgpPacket.SentKey).Take(Most))
        {
            var fields = new OpenPgpFields(packet.Body);
            var version = fields.Byte();
            if (version is not (3 or 6))
                continue;
            var length = version == 3 ? 8 : fields.Byte();
            var of = version == 6 && length > 0 ? fields.Byte() : 0;
            var key = fields.Bytes(of > 0 ? length - 1 : length);
            all.Add((version, of, version == 3 && key.AsSpan().IndexOfAnyExcept((byte)0) < 0 ? [] : key, fields.Byte(), fields.Rest()));
        }
        return all;
    }

    /// <summary>What a message holds, opened with a key; null for one that is for others.</summary>
    /// <param name="tries">How often the key may still be tried: each time takes its time, and somebody could name it a thousand times.</param>
    /// <exception cref="PasswordException">The key's secret part is not here, or protected with a passphrase that is missing.</exception>
    /// <exception cref="InvalidDataException">The bytes are no message, or were changed.</exception>
    /// <exception cref="NotSupportedException">The message is encrypted in a way that is not known.</exception>
    public static byte[]? Open(byte[] message, OpenPgpKey key, ref int tries)
    {
        var packets = OpenPgpPacket.Read(message);
        var sealing = packets.FindIndex(p => p.Kind is OpenPgpPacket.Protected or OpenPgpPacket.Chunked or OpenPgpPacket.Unprotected);
        if (sealing < 0)
            throw new InvalidDataException("The OpenPGP message holds nothing that is encrypted.");
        var data = packets[sealing];
        if (data.Kind == OpenPgpPacket.Unprotected)
            throw new NotSupportedException("The OpenPGP message is encrypted in the oldest way, which does not tell whether it was changed.");
        PasswordException? locked = null;
        var named = false;
        foreach (var (version, of, known, algorithm, sent) in Sent(packets[..sealing]))
        {
            // The two forms go with one form of the data each (10.3.2.1).
            if ((version == 6) != (data is { Kind: OpenPgpPacket.Protected, Body: [2, ..] }))
                continue;
            foreach (var part in known.Length > 0 ? key.Find(known) is { } one && (version == 3 || one.Version == of) ? [one] : [] : key.ToEncrypt)
            {
                if (part.Algorithm != algorithm && !(part.Algorithm is 1 or 2 && algorithm is 1 or 2) || part.Material is not { Encrypts: true })
                    continue;
                OpenPgpMaterial material;
                try
                {
                    material = key.Unlocked(part);
                }
                catch (PasswordException e) when (known.Length == 0)
                {
                    // It may be for another part, or for others.
                    locked = e;
                    continue;
                }
                if (--tries < 0)
                    throw new InvalidDataException("The OpenPGP message is encrypted for one key more often than messages are.");
                if (material.Open(sent, part.Agreeing, version == 3) is { } session)
                    return Held(Plain(data, session), 0) ?? throw new InvalidDataException("The OpenPGP message holds nothing.");
                named |= known.Length > 0;
            }
        }
        // One that names the key was encrypted for it.
        return named ? throw new InvalidDataException("The OpenPGP message was changed, or is damaged.") : locked != null ? throw locked : null;
    }

    /// <summary>The packets within the encrypted data.</summary>
    static byte[] Plain(OpenPgpPacket data, OpenPgpSession session) => (data.Kind == OpenPgpPacket.Chunked ? Chunked(data.Body, session) : data.Body is [2, ..] ? Newer(data.Body, session.Key) : Older(data.Body, session))
        ?? throw new InvalidDataException("The OpenPGP message was changed, or is damaged.");

    /// <summary>Data in the feedback mode with a digest behind it (5.13.1).</summary>
    static byte[]? Older(byte[] body, OpenPgpSession session)
    {
        if (body is not [1, ..])
            throw new NotSupportedException("The OpenPGP message is encrypted in a way that is not known.");
        var block = OpenPgpCrypto.Cipher(session.Cipher).Engine.GetBlockSize();
        var plain = OpenPgpCrypto.Feedback(session.Cipher, session.Key, new byte[block], body[1..], close: false);
        // First random bytes, the last two of them twice; behind it a packet with the digest of all that is before that.
        const int Behind = 22;
        return plain.Length >= block + 2 + Behind && plain[^Behind] == 0xD3 && plain[^(Behind - 1)] == 20
            && CryptographicOperations.FixedTimeEquals(OpenPgpCrypto.Hash(OpenPgpCrypto.Sha1, plain[..^20]), plain.AsSpan(plain.Length - 20)) ? plain[(block + 2)..^Behind] : null;
    }

    /// <summary>Data in pieces that have a tag each, and one for all of them (5.13.2).</summary>
    static byte[]? Newer(byte[] body, byte[] key)
    {
        var fields = new OpenPgpFields(body);
        byte[] about = [0xC0 | OpenPgpPacket.Protected, .. fields.Bytes(4)];
        var (secret, start) = Made(key, fields.Bytes(32), about);
        return Pieces(fields.Rest(), about, secret, _ => about, index => [.. start, .. Eight(index)]);
    }

    /// <summary>The key and the beginning of the numbers for the pieces, which are made of the session's key.</summary>
    static (byte[] Key, byte[] Start) Made(byte[] key, byte[] salt, byte[] about)
    {
        var size = OpenPgpCrypto.Cipher(about[2]).Size;
        if (key.Length != size)
            throw new InvalidDataException("The key in the OpenPGP data has another length than its cipher wants.");
        var made = OpenPgpCrypto.Derived(OpenPgpCrypto.Sha256, key, salt, about, size + OpenPgpCrypto.Nonce(about[3]) - 8);
        return (made[..size], made[size..]);
    }

    /// <summary>The same in the packet GnuPG has for it, which came before (LibrePGP, 5.16): the pieces are counted in what stands beside them, too.</summary>
    static byte[]? Chunked(byte[] body, OpenPgpSession session)
    {
        var fields = new OpenPgpFields(body);
        byte[] about = [0xC0 | OpenPgpPacket.Chunked, .. fields.Bytes(4)];
        if (about[1] != 1 || about[2] != session.Cipher)
            throw new NotSupportedException("The OpenPGP message is encrypted in a way that is not known.");
        var start = fields.Bytes(OpenPgpCrypto.Nonce(about[3]));
        return Pieces(fields.Rest(), about, session.Key, index => [.. about, .. Eight(index)], index =>
        {
            var number = start.ToArray();
            var end = number.AsSpan(number.Length - 8);
            BinaryPrimitives.WriteUInt64BigEndian(end, BinaryPrimitives.ReadUInt64BigEndian(end) ^ (ulong)index);
            return number;
        });
    }

    static byte[] Eight(long number)
    {
        var bytes = new byte[8];
        BinaryPrimitives.WriteInt64BigEndian(bytes, number);
        return bytes;
    }

    /// <summary>Opens all pieces; null where one was changed or taken away.</summary>
    /// <param name="beside">What a piece's tag is of beside it.</param>
    /// <param name="number">The number a piece is enciphered with.</param>
    static byte[]? Pieces(byte[] data, byte[] about, byte[] key, Func<long, byte[]> beside, Func<long, byte[]> number)
    {
        if (about[4] > 16)
            throw new InvalidDataException("The OpenPGP message is cut into pieces larger than they may be.");
        const int Tag = 16;
        var (size, plain, index) = (1 << about[4] + 6, new MemoryStream(), 0L);
        var end = data.Length - Tag;
        for (var at = 0; at < end; index++)
        {
            var length = Math.Min(size + Tag, end - at);
            if (OpenPgpCrypto.Tagged(about[2], about[3], key, number(index), beside(index), data[at..(at + length)], close: false) is not { } piece)
                return null;
            plain.Write(piece);
            at += length;
        }
        return end >= 0 && OpenPgpCrypto.Tagged(about[2], about[3], key, number(index), [.. beside(index), .. Eight(plain.Length)], data[end..], close: false) != null ? plain.ToArray() : null;
    }

    /// <summary>The data in a message's packets, unpacked; null where they hold none.</summary>
    static byte[]? Held(byte[] bytes, int depth)
    {
        foreach (var packet in OpenPgpPacket.Read(bytes))
        {
            var fields = new OpenPgpFields(packet.Body);
            switch (packet.Kind)
            {
                case OpenPgpPacket.Literal:
                    // Whether it is text, the name of a file and a time, all of which nobody signs.
                    fields.Byte();
                    fields.Bytes(fields.Byte());
                    fields.Bytes(4);
                    return fields.Rest();
                case OpenPgpPacket.Compressed when depth < Deepest:
                    return Held(Unpacked(fields.Byte(), fields.Rest()), depth + 1);
            }
        }
        return null;
    }

    static byte[] Unpacked(int way, byte[] data)
    {
        if (way == 0)
            return data;
        try
        {
            using var packed = new MemoryStream(data, writable: false);
            using Stream stream = way switch
            {
                1 => new DeflateStream(packed, CompressionMode.Decompress),
                2 => new ZLibStream(packed, CompressionMode.Decompress),
                3 => new CBZip2InputStream(packed),
                _ => throw new NotSupportedException($"The OpenPGP message is packed in a way that is not known (number {way})."),
            };
            var result = new byte[Largest + 1];
            var length = 0;
            for (int read; length < result.Length && (read = stream.Read(result, length, result.Length - length)) > 0;)
                length += read;
            return length <= Largest ? result[..length] : throw new InvalidDataException("The OpenPGP message is larger than the key of a file is.");
        }
        catch (Exception e) when (e is IOException or InvalidOperationException or IndexOutOfRangeException)
        {
            throw new InvalidDataException("The OpenPGP message is damaged.", e);
        }
    }

    /// <summary>
    /// Encrypts data for a key's holder. Keys of version 6 get the newer form, all others the one that every program reads, whatever they say
    /// of themselves: the data is a key made for one file alone.
    /// </summary>
    /// <exception cref="InvalidOperationException">No part of the key encrypts, or it is no longer good.</exception>
    public static byte[] Close(byte[] data, OpenPgpKey key)
    {
        var part = key.ForWriting(DateTimeOffset.UtcNow) ?? throw new InvalidOperationException($"Nothing can be encrypted for the OpenPGP key of {key.Name}. {key.WhyNotWritten()}");
        const int Cipher = OpenPgpCrypto.Aes256;
        var session = new OpenPgpSession(Cipher, RandomNumberGenerator.GetBytes(32));
        var plain = new OpenPgpPacket(OpenPgpPacket.Literal, [(byte)'b', 0, 0, 0, 0, 0, .. data]).ToArray();
        var newer = part.Version == 6;
        var sent = new OpenPgpOutput().Byte(newer ? 6 : 3);
        if (newer)
            sent.Byte(part.Fingerprint.Length + 1).Byte(part.Version).Bytes(part.Fingerprint);
        else
            sent.Bytes(part.Id);
        sent.Byte(part.Algorithm).Bytes(part.Material!.Close(session, part.Agreeing, !newer));
        byte[] body;
        if (newer)
        {
            // One piece holds it: they have 4096 bytes.
            byte[] about = [0xC0 | OpenPgpPacket.Protected, 2, Cipher, OpenPgpCrypto.Ocb, 6];
            var salt = RandomNumberGenerator.GetBytes(32);
            var (secret, start) = Made(session.Key, salt, about);
            byte[] Piece(long index, byte[] beside, byte[] piece) => OpenPgpCrypto.Tagged(Cipher, OpenPgpCrypto.Ocb, secret, [.. start, .. Eight(index)], beside, piece, close: true)!;
            var output = new OpenPgpOutput().Bytes(about.AsSpan(1)).Bytes(salt);
            var count = 0;
            for (var at = 0; at < plain.Length; at += 4096)
                output.Bytes(Piece(count++, about, plain[at..Math.Min(at + 4096, plain.Length)]));
            body = output.Bytes(Piece(count, [.. about, .. Eight(plain.Length)], [])).ToArray();
        }
        else
        {
            var random = RandomNumberGenerator.GetBytes(16);
            byte[] all = [.. random, random[14], random[15], .. plain, 0xD3, 20];
            body = [1, .. OpenPgpCrypto.Feedback(Cipher, session.Key, new byte[16], [.. all, .. OpenPgpCrypto.Hash(OpenPgpCrypto.Sha1, all)], close: true)];
        }
        return [.. new OpenPgpPacket(OpenPgpPacket.SentKey, sent.ToArray()).ToArray(), .. new OpenPgpPacket(OpenPgpPacket.Protected, body).ToArray()];
    }
}
