using System.Security.Cryptography;
using Org.BouncyCastle.Asn1;
using Org.BouncyCastle.Asn1.X509;
using Org.BouncyCastle.Asn1.X9;
using Org.BouncyCastle.Crypto;
using Org.BouncyCastle.Crypto.Engines;
using Org.BouncyCastle.Crypto.Parameters;
using Org.BouncyCastle.Crypto.Signers;
using Big = Org.BouncyCastle.Math.BigInteger;
using Rfc7748 = Org.BouncyCastle.Math.EC.Rfc7748;
using Rfc8032 = Org.BouncyCastle.Math.EC.Rfc8032;

namespace FreeSlate.Opc;

/// <summary>The key a message of OpenPGP is encrypted with.</summary>
/// <param name="Cipher">The number of the cipher; 0 where the message says it itself.</param>
readonly record struct OpenPgpSession(int Cipher, byte[] Key);

/// <summary>
/// The numbers a key of OpenPGP consists of, and what can be done with them (RFC 9580, sections 5.1, 5.2.3, 5.5.5 and 11). What is read
/// has its bounds: a key made to mislead could otherwise keep a reader busy for hours.
/// </summary>
abstract class OpenPgpMaterial
{
    /// <summary>The numbers of the algorithms with curves: the older ones, whose keys name their curve, and those that have one of their own.</summary>
    const int Agreement = 18, Curve = 19, Edwards = 22, X25519 = 25, X448 = 26, Ed25519 = 27, Ed448 = 28;

    /// <summary>Whether the algorithm signs, and whether it encrypts.</summary>
    public virtual bool Signs => false;
    public virtual bool Encrypts => false;

    /// <summary>Reads the public numbers of a key; null where its algorithm is not known.</summary>
    /// <exception cref="InvalidDataException">The numbers are none of such a key.</exception>
    public static OpenPgpMaterial? Read(int algorithm, OpenPgpFields fields)
    {
        try
        {
            return algorithm switch
            {
                1 or 2 or 3 => new RsaMaterial(fields.Integer(), fields.Integer(), algorithm),
                16 => new ElGamalMaterial(Number(fields), Number(fields), Number(fields)),
                17 => new DsaMaterial(Number(fields), Number(fields), Number(fields), Number(fields)),
                Agreement when fields.Bytes(fields.Byte()) is var name => Montgomery(name) is > 0 and var size ? new MontgomeryMaterial(fields.Integer(), size, name, fields.Bytes(fields.Byte()))
                    : new CurveMaterial(name, fields.Integer(), fields.Bytes(fields.Byte())),
                Curve => new CurveMaterial(fields.Bytes(fields.Byte()), fields.Integer(), null),
                Edwards when fields.Bytes(fields.Byte()) is var name => Twisted(name) is > 0 and var size ? new EdwardsMaterial(Native(fields.Integer(), size), true) : throw Unknown(name),
                X25519 => new MontgomeryMaterial(fields.Bytes(32), 32, null, null),
                X448 => new MontgomeryMaterial(fields.Bytes(56), 56, null, null),
                Ed25519 => new EdwardsMaterial(fields.Bytes(32), false),
                Ed448 => new EdwardsMaterial(fields.Bytes(57), false),
                _ => null,
            };
        }
        catch (Exception e) when (IsBroken(e))
        {
            throw new InvalidDataException("The OpenPGP key is damaged.", e);
        }
    }

    /// <summary>Whether an exception says of numbers that they are none of a key, or not those of a signature or a message.</summary>
    static bool IsBroken(Exception e) => e is ArgumentException or FormatException or ArithmeticException or CryptoException or InvalidOperationException or InvalidCastException or IOException;

    /// <summary>Takes in the secret numbers.</summary>
    /// <exception cref="InvalidDataException">They are not those of the public ones.</exception>
    public void Take(OpenPgpFields fields)
    {
        try
        {
            if (Fits(fields) && fields.Left == 0)
                return;
        }
        catch (Exception e) when (IsBroken(e))
        {
            throw new InvalidDataException("The secret part of the OpenPGP key does not fit the public one.", e);
        }
        throw new InvalidDataException("The secret part of the OpenPGP key does not fit the public one.");
    }

    /// <summary>Whether the key signed a digest.</summary>
    public bool Holds(int hash, byte[] digest, byte[] value)
    {
        try
        {
            return Verifies(hash, digest, new OpenPgpFields(value));
        }
        catch (Exception e) when (e is InvalidDataException || IsBroken(e))
        {
            return false;
        }
    }

    /// <summary>The session's key that was encrypted for this one; null where it was not.</summary>
    /// <param name="fingerprint">The fingerprint of this key.</param>
    /// <param name="named">Whether the number of the cipher goes with it, as in the older messages.</param>
    /// <exception cref="InvalidDataException">What was sent is damaged.</exception>
    public OpenPgpSession? Open(byte[] sent, byte[] fingerprint, bool named)
    {
        try
        {
            return Opened(new OpenPgpFields(sent), fingerprint, named);
        }
        catch (Exception e) when (IsBroken(e))
        {
            throw new InvalidDataException("The OpenPGP message is damaged.", e);
        }
    }

    /// <summary>Encrypts a session's key for this one.</summary>
    /// <exception cref="InvalidDataException">The numbers of the key are none that can be written to.</exception>
    public byte[] Close(OpenPgpSession session, byte[] fingerprint, bool named)
    {
        var output = new OpenPgpOutput();
        try
        {
            Enclose(session, fingerprint, named, output);
        }
        catch (Exception e) when (IsBroken(e))
        {
            throw new InvalidDataException("The OpenPGP key is damaged.", e);
        }
        return output.ToArray();
    }

    /// <summary>Signs a digest with the secret numbers.</summary>
    public byte[] Sign(int hash, byte[] digest)
    {
        var output = new OpenPgpOutput();
        Sign(hash, digest, output);
        return output.ToArray();
    }

    /// <summary>Reads the secret numbers and tells whether they belong to the public ones.</summary>
    protected abstract bool Fits(OpenPgpFields fields);

    protected virtual bool Verifies(int hash, byte[] digest, OpenPgpFields value) => false;

    protected virtual void Sign(int hash, byte[] digest, OpenPgpOutput output) => throw new NotSupportedException("The OpenPGP key is none that signs.");

    protected virtual OpenPgpSession? Opened(OpenPgpFields sent, byte[] fingerprint, bool named) => null;

    protected virtual void Enclose(OpenPgpSession session, byte[] fingerprint, bool named, OpenPgpOutput output) => throw new NotSupportedException("The OpenPGP key is none that encrypts.");

    /// <summary>
    /// How many bytes a point has on the curves that need but one number of it (9.2): Curve25519 by the older of its names and the newer
    /// one, and Curve448, which GnuPG's keys of version 5 lie on (LibrePGP, 9.2). 0 for other curves.
    /// </summary>
    static int Montgomery(ReadOnlySpan<byte> name) =>
        name.SequenceEqual<byte>([0x2B, 0x06, 0x01, 0x04, 0x01, 0x97, 0x55, 0x01, 0x05, 0x01]) || name.SequenceEqual<byte>([0x2B, 0x65, 0x6E]) ? 32 : name.SequenceEqual<byte>([0x2B, 0x65, 0x6F]) ? 56 : 0;

    /// <summary>The same for those that signatures are made on: Ed25519 and Ed448.</summary>
    static int Twisted(ReadOnlySpan<byte> name) =>
        name.SequenceEqual<byte>([0x2B, 0x06, 0x01, 0x04, 0x01, 0xDA, 0x47, 0x0F, 0x01]) || name.SequenceEqual<byte>([0x2B, 0x65, 0x70]) ? 32 : name.SequenceEqual<byte>([0x2B, 0x65, 0x71]) ? 57 : 0;

    static NotSupportedException Unknown(byte[] curve) => new($"The OpenPGP key lies on a curve that is not known ({Convert.ToHexString(curve)}).");

    static Big Number(OpenPgpFields fields) => fields.Integer() is { Length: > 0 and <= RsaPublic.Largest } bytes ? new Big(1, bytes) : throw new InvalidDataException("The OpenPGP key has a number no key has.");

    /// <summary>A point as its own curve writes it, behind the byte that says so (11.2.2), which those of Curve448 may do without.</summary>
    static byte[] Native(byte[] point, int size) =>
        (point.Length == size + 1 && point[0] == 0x40 ? point[1..] : size > 32 ? Filled(point, size) : null) ?? throw new InvalidDataException("The OpenPGP data has a point that is none of its curve.");

    /// <summary>A number of so many bytes, with zeros before it; null where it has more.</summary>
    static byte[]? Filled(byte[] number, int size) => number.Length > size ? null : [.. new byte[size - number.Length], .. number];

    /// <summary>What is encrypted of a session: its cipher where that goes with it, its key, and their sum.</summary>
    static byte[] Said(OpenPgpSession session, bool named)
    {
        var sum = session.Key.Sum(b => b);
        return [.. named ? [(byte)session.Cipher] : Array.Empty<byte>(), .. session.Key, (byte)(sum >> 8), (byte)sum];
    }

    static OpenPgpSession? Session(ReadOnlySpan<byte> said, bool named)
    {
        var start = named ? 1 : 0;
        if (said.Length < start + 2 + 8)
            return null;
        var key = said[start..^2].ToArray();
        return (key.Sum(b => b) & 0xFFFF) == (said[^2] << 8 | said[^1]) ? new OpenPgpSession(named ? said[0] : 0, key) : null;
    }

    /// <summary>What is encrypted with numbers of so many bytes, filled up with random ones before it (PKCS #1 version 1.5).</summary>
    static byte[] Padded(byte[] said, int size)
    {
        var random = RandomNumberGenerator.GetBytes(Math.Max(8, size - said.Length - 3));
        for (var i = 0; i < random.Length; i++)
        {
            while (random[i] == 0)
                random[i] = RandomNumberGenerator.GetBytes(1)[0];
        }
        return [0, 2, .. random, 0, .. said];
    }

    static OpenPgpSession? Unpadded(byte[]? said, bool named) =>
        said is [0, 2, ..] && Array.IndexOf(said, (byte)0, 2) is >= 10 and var end ? Session(said.AsSpan(end + 1), named) : null;

    /// <summary>Keys of RSA, to sign and to encrypt.</summary>
    sealed class RsaMaterial : OpenPgpMaterial
    {
        readonly RsaPublic key;
        readonly int algorithm;
        RsaPrivateCrtKeyParameters? secret;

        public RsaMaterial(byte[] modulus, byte[] exponent, int algorithm) => (key, this.algorithm) = (new RsaPublic(modulus, exponent), algorithm);

        Big Modulus => key.Modulus;
        Big Exponent => key.Exponent;
        int Size => key.Size;

        public override bool Signs => algorithm != 2;
        public override bool Encrypts => algorithm != 3;

        protected override bool Fits(OpenPgpFields fields)
        {
            var (d, p, q) = (Number(fields), Number(fields), Number(fields));
            // The fourth number can be worked out of the others.
            fields.Integer();
            var (less, lesser) = (p.Subtract(Big.One), q.Subtract(Big.One));
            if (!p.Multiply(q).Equals(Modulus) || less.SignValue <= 0 || lesser.SignValue <= 0 || !d.Multiply(Exponent).Mod(less).Equals(Big.One) || !d.Multiply(Exponent).Mod(lesser).Equals(Big.One))
                return false;
            secret = new RsaPrivateCrtKeyParameters(Modulus, Exponent, d, p, q, d.Mod(less), d.Mod(lesser), q.ModInverse(p));
            return true;
        }

        /// <summary>The identifiers of the digests, which go into what is signed (5.2.3.1).</summary>
        static string Named(int hash) => hash switch
        {
            1 => "1.2.840.113549.2.5",
            2 => "1.3.14.3.2.26",
            3 => "1.3.36.3.2.1",
            8 => "2.16.840.1.101.3.4.2.1",
            9 => "2.16.840.1.101.3.4.2.2",
            10 => "2.16.840.1.101.3.4.2.3",
            11 => "2.16.840.1.101.3.4.2.4",
            12 => "2.16.840.1.101.3.4.2.8",
            _ => "2.16.840.1.101.3.4.2.10",
        };

        protected override bool Verifies(int hash, byte[] digest, OpenPgpFields value) => key.Holds(Named(hash), digest, value.Integer());

        protected override void Sign(int hash, byte[] digest, OpenPgpOutput output) =>
            output.Integer(Powered(RsaPublic.Filled(Named(hash), digest, Size) ?? throw new NotSupportedException("The OpenPGP key is too short for the digest that is to be signed with it.")));

        /// <summary>What only the holder of the secret can work out. It is mixed with a random number first: how long it takes tells nobody anything.</summary>
        byte[] Powered(byte[] number)
        {
            var engine = new RsaBlindedEngine();
            engine.Init(false, secret);
            return engine.ProcessBlock(number, 0, number.Length);
        }

        protected override OpenPgpSession? Opened(OpenPgpFields sent, byte[] fingerprint, bool named)
        {
            var number = Number(sent);
            return number.CompareTo(Modulus) < 0 ? Unpadded(Filled(Powered(number.ToByteArrayUnsigned()), Size), named) : null;
        }

        protected override void Enclose(OpenPgpSession session, byte[] fingerprint, bool named, OpenPgpOutput output) =>
            output.Integer(new Big(1, Padded(Said(session, named), Size)).ModPow(Exponent, Modulus).ToByteArrayUnsigned());
    }

    /// <summary>Keys of ElGamal, to encrypt.</summary>
    sealed class ElGamalMaterial(Big prime, Big generator, Big point) : OpenPgpMaterial
    {
        // Encrypting for one of 16384 bits would take half a minute; programs make them with 4096 at most.
        readonly Big prime = prime.BitLength <= 8192 ? prime : throw new InvalidDataException("The OpenPGP key has a number no key has.");
        Big? secret;

        int Size => (prime.BitLength + 7) / 8;

        public override bool Encrypts => true;

        protected override bool Fits(OpenPgpFields fields)
        {
            secret = Number(fields);
            return secret.CompareTo(prime) < 0 && generator.ModPow(secret, prime).Equals(point);
        }

        protected override OpenPgpSession? Opened(OpenPgpFields sent, byte[] fingerprint, bool named)
        {
            var (first, second) = (Number(sent), Number(sent));
            if (first.CompareTo(prime) >= 0 || second.CompareTo(prime) >= 0)
                return null;
            return Unpadded(Filled(first.ModPow(prime.Subtract(Big.One).Subtract(secret!), prime).Multiply(second).Mod(prime).ToByteArrayUnsigned(), Size), named);
        }

        protected override void Enclose(OpenPgpSession session, byte[] fingerprint, bool named, OpenPgpOutput output)
        {
            var once = new Big(1, RandomNumberGenerator.GetBytes(Size + 8)).Mod(prime.Subtract(Big.Two)).Add(Big.One);
            output.Integer(generator.ModPow(once, prime).ToByteArrayUnsigned())
                .Integer(point.ModPow(once, prime).Multiply(new Big(1, Padded(Said(session, named), Size))).Mod(prime).ToByteArrayUnsigned());
        }
    }

    /// <summary>Keys of DSA, to sign.</summary>
    sealed class DsaMaterial(Big prime, Big order, Big generator, Big point) : OpenPgpMaterial
    {
        // These take the longest of all to be held against a signature; keys have 3072 bits at most, and an order of 256.
        readonly DsaPublicKeyParameters key = prime.BitLength <= 4096 && order.BitLength <= 512 ? new DsaPublicKeyParameters(point, new DsaParameters(prime, order, generator)) : throw new InvalidDataException("The OpenPGP key has a number no key has.");
        DsaPrivateKeyParameters? secret;

        public override bool Signs => true;

        protected override bool Fits(OpenPgpFields fields)
        {
            secret = new DsaPrivateKeyParameters(Number(fields), key.Parameters);
            return secret.X.CompareTo(order) < 0 && generator.ModPow(secret.X, prime).Equals(point);
        }

        protected override bool Verifies(int hash, byte[] digest, OpenPgpFields value)
        {
            var signer = new DsaSigner();
            signer.Init(false, key);
            return signer.VerifySignature(digest, Number(value), Number(value));
        }

        protected override void Sign(int hash, byte[] digest, OpenPgpOutput output)
        {
            var signer = new DsaSigner(new HMacDsaKCalculator(OpenPgpCrypto.Digest(hash)));
            signer.Init(true, secret);
            foreach (var number in signer.GenerateSignature(digest))
                output.Integer(number.ToByteArrayUnsigned());
        }
    }

    /// <summary>What encrypts the session's key where two keys agree on one: how the newer algorithms do it, and how the older ones that name their curve.</summary>
    /// <param name="name">The curve's identifier.</param>
    /// <param name="ways">What the key says of its ways: a byte that is one, the digest and the cipher.</param>
    static byte[] Agreed(byte[] shared, byte[] name, byte[] ways, byte[] fingerprint)
    {
        // The last field of a key's numbers: what else it could say is not known (5.5.5.6).
        if (ways is not [1, var hash, 7 or 8 or 9])
            throw new NotSupportedException("The OpenPGP key wants to be written to in a way that is not known.");
        var made = OpenPgpCrypto.Hash(hash, [0, 0, 0, 1], shared, [(byte)name.Length], name, [Agreement, (byte)ways.Length], ways, "Anonymous Sender    "u8.ToArray(), fingerprint);
        var size = OpenPgpCrypto.Cipher(ways[2]).Size;
        return made.Length >= size ? made[..size] : throw new InvalidDataException("The OpenPGP key has a digest that is too short for its cipher.");
    }

    /// <summary>The session's key behind the older algorithms' agreement: with its sum, and filled up to a multiple of eight bytes.</summary>
    static OpenPgpSession? Agreed(byte[]? opened, bool named)
    {
        if (opened is not [.., var fill] || fill == 0 || fill >= opened.Length || opened.AsSpan(opened.Length - fill).IndexOfAnyExcept(fill) >= 0)
            return null;
        return Session(opened.AsSpan(0, opened.Length - fill), named);
    }

    static byte[] Agreed(OpenPgpSession session, bool named)
    {
        var said = Said(session, named);
        var fill = 8 - said.Length % 8;
        return [.. said, .. Enumerable.Repeat((byte)fill, fill)];
    }

    /// <summary>Keys on the curves whose points have two numbers (NIST, Brainpool, secp256k1), to sign (ECDSA) or to encrypt (ECDH).</summary>
    sealed class CurveMaterial : OpenPgpMaterial
    {
        readonly byte[] name;
        readonly byte[]? ways;
        readonly X9ECParameters curve;
        readonly Org.BouncyCastle.Math.EC.ECPoint point;
        Big? secret;

        public CurveMaterial(byte[] name, byte[] point, byte[]? ways)
        {
            (this.name, this.ways) = (name, ways);
            // Those of the standard (9.2) and the one of Bitcoin, which GnuPG has, too.
            var known = Convert.ToHexString(name) switch
            {
                "2A8648CE3D030107" => "1.2.840.10045.3.1.7",
                "2B81040022" => "1.3.132.0.34",
                "2B81040023" => "1.3.132.0.35",
                "2B2403030208010107" => "1.3.36.3.3.2.8.1.1.7",
                "2B240303020801010B" => "1.3.36.3.3.2.8.1.1.11",
                "2B240303020801010D" => "1.3.36.3.3.2.8.1.1.13",
                "2B8104000A" => "1.3.132.0.10",
                _ => throw Unknown(name),
            };
            curve = ECNamedCurveTable.GetByOid(new DerObjectIdentifier(known));
            this.point = Point(point);
        }

        int Size => (curve.Curve.FieldSize + 7) / 8;

        /// <summary>A point that lies on the curve, with both of its numbers (11.2.1).</summary>
        Org.BouncyCastle.Math.EC.ECPoint Point(byte[] bytes) => bytes is [4, ..] && curve.Curve.DecodePoint(bytes) is { IsInfinity: false } point && point.IsValid() ? point : throw new InvalidDataException("The OpenPGP data has a point that is none of its curve.");

        public override bool Signs => ways == null;
        public override bool Encrypts => ways != null;

        protected override bool Fits(OpenPgpFields fields)
        {
            secret = Number(fields);
            return secret.CompareTo(curve.N) < 0 && curve.G.Multiply(secret).Equals(point);
        }

        protected override bool Verifies(int hash, byte[] digest, OpenPgpFields value)
        {
            var signer = new ECDsaSigner();
            signer.Init(false, new ECPublicKeyParameters(point, new ECDomainParameters(curve)));
            return signer.VerifySignature(digest, Number(value), Number(value));
        }

        protected override void Sign(int hash, byte[] digest, OpenPgpOutput output)
        {
            var signer = new ECDsaSigner(new HMacDsaKCalculator(OpenPgpCrypto.Digest(hash)));
            signer.Init(true, new ECPrivateKeyParameters(secret, new ECDomainParameters(curve)));
            foreach (var number in signer.GenerateSignature(digest))
                output.Integer(number.ToByteArrayUnsigned());
        }

        /// <summary>What two keys have in common: the first number of the point that both can work out.</summary>
        static byte[] Shared(Org.BouncyCastle.Math.EC.ECPoint point, Big secret) => point.Multiply(secret).Normalize().AffineXCoord.GetEncoded();

        protected override OpenPgpSession? Opened(OpenPgpFields sent, byte[] fingerprint, bool named)
        {
            var once = Point(sent.Integer());
            return Agreed(OpenPgpCrypto.Unwrap(Agreed(Shared(once, secret!), name, ways!, fingerprint), sent.Bytes(sent.Byte())), named);
        }

        protected override void Enclose(OpenPgpSession session, byte[] fingerprint, bool named, OpenPgpOutput output)
        {
            var once = new Big(1, RandomNumberGenerator.GetBytes(Size + 8)).Mod(curve.N.Subtract(Big.One)).Add(Big.One);
            var data = OpenPgpCrypto.Wrap(Agreed(Shared(point, once), name, ways!, fingerprint), Agreed(session, named));
            output.Integer(curve.G.Multiply(once).Normalize().GetEncoded(false)).Byte(data.Length).Bytes(data);
        }
    }

    /// <summary>Keys of Curve25519 and Curve448 to encrypt: those of the older algorithm name their curve and the ways they want to be written to in.</summary>
    /// <param name="given">The point as the key has it.</param>
    /// <param name="size">How many bytes a point of the curve has.</param>
    /// <param name="name">The curve's identifier in the older form.</param>
    sealed class MontgomeryMaterial(byte[] given, int size, byte[]? name, byte[]? ways) : OpenPgpMaterial
    {
        readonly byte[] point = name == null ? given : Native(given, size);
        byte[]? secret;

        public override bool Encrypts => true;

        protected override bool Fits(OpenPgpFields fields)
        {
            secret = name == null ? fields.Bytes(size) : Filled(fields.Integer(), size) ?? throw new InvalidDataException("The OpenPGP key has a number no key has.");
            // The older form has it as a number, its highest byte first. Of Curve448 LibrePGP does not say which one that is.
            if (name != null && (size == 32 || !Public(secret).AsSpan().SequenceEqual(point)))
                Array.Reverse(secret);
            return Public(secret).AsSpan().SequenceEqual(point);
        }

        byte[] Public(byte[] secret)
        {
            var result = new byte[size];
            if (size == 32)
                Rfc7748.X25519.ScalarMultBase(secret, 0, result, 0);
            else
                Rfc7748.X448.ScalarMultBase(secret, 0, result, 0);
            return result;
        }

        /// <summary>What two keys have in common; null for a point that would give the secret away.</summary>
        byte[]? Shared(byte[] secret, byte[] other)
        {
            var result = new byte[size];
            return (size == 32 ? Rfc7748.X25519.CalculateAgreement(secret, 0, other, 0, result, 0) : Rfc7748.X448.CalculateAgreement(secret, 0, other, 0, result, 0)) ? result : null;
        }

        /// <summary>What encrypts the session's key in the newer form (5.1.6, 5.1.7).</summary>
        byte[] Newer(byte[] once, byte[] shared) => size == 32
            ? OpenPgpCrypto.Derived(OpenPgpCrypto.Sha256, [.. once, .. point, .. shared], null, "OpenPGP X25519"u8.ToArray(), 16)
            : OpenPgpCrypto.Derived(OpenPgpCrypto.Sha512, [.. once, .. point, .. shared], null, "OpenPGP X448"u8.ToArray(), 32);

        protected override OpenPgpSession? Opened(OpenPgpFields sent, byte[] fingerprint, bool named)
        {
            var once = name == null ? sent.Bytes(size) : Native(sent.Integer(), size);
            var data = sent.Bytes(sent.Byte());
            if (Shared(secret!, once) is not { } shared)
                return null;
            if (name != null)
                return Agreed(OpenPgpCrypto.Unwrap(Agreed(shared, name, ways!, fingerprint), data), named);
            // The number of the cipher stands before it, not enciphered.
            return named && data.Length == 0 || OpenPgpCrypto.Unwrap(Newer(once, shared), named ? data[1..] : data) is not { } key ? null : new OpenPgpSession(named ? data[0] : 0, key);
        }

        protected override void Enclose(OpenPgpSession session, byte[] fingerprint, bool named, OpenPgpOutput output)
        {
            var mine = RandomNumberGenerator.GetBytes(size);
            var once = Public(mine);
            var shared = Shared(mine, point) ?? throw new InvalidDataException("The OpenPGP data has a point that is none of its curve.");
            if (name != null)
            {
                var data = OpenPgpCrypto.Wrap(Agreed(shared, name, ways!, fingerprint), Agreed(session, named));
                // The point goes in the form the key has its own in.
                output.Integer(given.Length > size ? [0x40, .. once] : once).Byte(data.Length).Bytes(data);
                return;
            }
            byte[] said = [.. named ? [(byte)session.Cipher] : Array.Empty<byte>(), .. OpenPgpCrypto.Wrap(Newer(once, shared), session.Key)];
            output.Bytes(once).Byte(said.Length).Bytes(said);
        }
    }

    /// <summary>Keys of Ed25519 and Ed448 to sign.</summary>
    /// <param name="older">Whether they are in the older form, whose signatures are two numbers.</param>
    sealed class EdwardsMaterial(byte[] point, bool older) : OpenPgpMaterial
    {
        byte[]? secret;

        public override bool Signs => true;

        protected override bool Fits(OpenPgpFields fields)
        {
            secret = older ? Filled(fields.Integer(), point.Length) ?? throw new InvalidDataException("The OpenPGP key has a number no key has.") : fields.Bytes(point.Length);
            var made = new byte[point.Length];
            if (point.Length == 32)
                Rfc8032.Ed25519.GeneratePublicKey(secret, 0, made, 0);
            else
                Rfc8032.Ed448.GeneratePublicKey(secret, 0, made, 0);
            return made.AsSpan().SequenceEqual(point);
        }

        protected override bool Verifies(int hash, byte[] digest, OpenPgpFields value)
        {
            var size = point.Length;
            // As numbers the two halves have lost the zeros before them.
            var signature = !older ? value.Bytes(2 * size) : Filled(value.Integer(), size) is { } first && Filled(value.Integer(), size) is { } second ? [.. first, .. second] : [];
            return signature.Length > 0 && (size == 32 ? Rfc8032.Ed25519.Verify(signature, 0, point, 0, digest, 0, digest.Length) : Rfc8032.Ed448.Verify(signature, 0, point, 0, [], digest, 0, digest.Length));
        }

        protected override void Sign(int hash, byte[] digest, OpenPgpOutput output)
        {
            var size = point.Length;
            var signature = new byte[2 * size];
            if (size == 32)
                Rfc8032.Ed25519.Sign(secret, 0, digest, 0, digest.Length, signature, 0);
            else
                Rfc8032.Ed448.Sign(secret, 0, [], digest, 0, digest.Length, signature, 0);
            if (older)
                output.Integer(signature.AsSpan(0, size)).Integer(signature.AsSpan(size));
            else
                output.Bytes(signature);
        }
    }
}
