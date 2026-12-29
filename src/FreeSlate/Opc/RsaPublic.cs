using System.Buffers.Binary;
using Org.BouncyCastle.Asn1;
using Org.BouncyCastle.Asn1.X509;
using Big = Org.BouncyCastle.Math.BigInteger;

namespace FreeSlate.Opc;

/// <summary>
/// The public half of a key of RSA (RFC 8017): whether its holder signed a digest. The library's own class for it first looks whether the
/// modulus is a prime number, which takes ten seconds for one of 16384 bits (measured), and a file may name a hundred such keys. Here a
/// number that is none of a key makes signatures that do not hold, no more.
/// </summary>
sealed class RsaPublic
{
    /// <summary>The most bytes a modulus may have: 16384 bits.</summary>
    public const int Largest = 2048;

    /// <summary>The numbers, both without zeros before them.</summary>
    public Big Modulus { get; }
    public Big Exponent { get; }

    /// <exception cref="InvalidDataException">The numbers are none of a key.</exception>
    public RsaPublic(ReadOnlySpan<byte> modulus, ReadOnlySpan<byte> exponent)
    {
        modulus = modulus.TrimStart((byte)0);
        exponent = exponent.TrimStart((byte)0);
        // An exponent of eight bytes is more than any program takes.
        if (modulus.Length is < 64 or > Largest || (modulus[^1] & 1) == 0 || exponent.Length is 0 or > 8)
            throw new InvalidDataException("The key has a number no key of RSA has.");
        (Modulus, Exponent) = (new Big(1, modulus), new Big(1, exponent));
    }

    /// <summary>How many bytes a signature has.</summary>
    public int Size => (Modulus.BitLength + 7) / 8;

    /// <summary>What everybody can work out of a number, in as many bytes as the key has; null for one that has more, or is not below the modulus.</summary>
    byte[]? Powered(byte[] number)
    {
        if (number.Length > Size || new Big(1, number) is var value && value.CompareTo(Modulus) >= 0)
            return null;
        var result = value.ModPow(Exponent, Modulus).ToByteArrayUnsigned();
        return [.. new byte[Size - result.Length], .. result];
    }

    /// <summary>What is signed of a digest: with its name before it, filled up to the size of the key (PKCS #1 version 1.5); null where the key is too short for it.</summary>
    /// <param name="hash">The identifier of the digest.</param>
    /// <param name="bare">Whether the name does without the word that it has no parameters.</param>
    public static byte[]? Filled(string hash, byte[] digest, int size, bool bare = false)
    {
        var said = new DigestInfo(new AlgorithmIdentifier(new DerObjectIdentifier(hash), bare ? null : DerNull.Instance), digest).GetDerEncoded();
        return size < said.Length + 11 ? null : [0, 1, .. Enumerable.Repeat((byte)0xFF, size - said.Length - 3), 0, .. said];
    }

    /// <summary>Whether a value is the signature of a digest in the form of PKCS #1 version 1.5.</summary>
    public bool Holds(string hash, byte[] digest, byte[] value) =>
        // Programs write the digest's name in both ways, and both are to be taken (RFC 8017, A.2.4).
        Powered(value) is { } found && (found.AsSpan().SequenceEqual(Filled(hash, digest, Size)) || found.AsSpan().SequenceEqual(Filled(hash, digest, Size, bare: true)));

    /// <summary>The same for the form with random bytes in it (PSS; RFC 8017, 9.1.2).</summary>
    /// <param name="hash">Makes the digest that is signed.</param>
    /// <param name="mask">Makes that by which it is made to look like random bytes.</param>
    /// <param name="salt">How many random bytes there are.</param>
    public bool HoldsSalted(Func<byte[], byte[]> hash, Func<byte[], byte[]> mask, int salt, byte[] digest, byte[] value)
    {
        if (Powered(value) is not { } all)
            return false;
        // It is a bit shorter than the modulus, and with that at times a byte.
        var bits = Modulus.BitLength - 1;
        if (bits % 8 == 0)
        {
            if (all[0] != 0)
                return false;
            all = all[1..];
        }
        if (all.Length < digest.Length + salt + 2 || all[^1] != 0xBC)
            return false;
        var (data, made, first) = (all[..^(digest.Length + 1)], all[^(digest.Length + 1)..^1], 0xFF >> 8 * all.Length - bits);
        if ((data[0] & ~first) != 0)
            return false;
        byte[] seed = [.. made, 0, 0, 0, 0];
        for (var (at, count) = (0, 0); at < data.Length; count++)
        {
            BinaryPrimitives.WriteInt32BigEndian(seed.AsSpan(made.Length), count);
            foreach (var part in mask(seed).Take(data.Length - at))
                data[at++] ^= part;
        }
        data[0] &= (byte)first;
        var start = data.Length - salt - 1;
        return data.AsSpan(0, start).IndexOfAnyExcept((byte)0) < 0 && data[start] == 1 && hash([.. new byte[8], .. digest, .. data[(start + 1)..]]).AsSpan().SequenceEqual(made);
    }
}
