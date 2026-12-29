using System.Formats.Asn1;
using System.Globalization;
using System.Numerics;
using System.Security.Cryptography;
using System.Text;
using Org.BouncyCastle.Asn1;
using Org.BouncyCastle.Crypto;
using Org.BouncyCastle.Crypto.Digests;
using Org.BouncyCastle.Crypto.Engines;
using Org.BouncyCastle.Crypto.Parameters;
using Org.BouncyCastle.Crypto.Signers;
using Big = Org.BouncyCastle.Math.BigInteger;

namespace FreeSlate.Opc;

/// <summary>
/// A certificate (X.509, RFC 5280) as the signatures of Office files carry it. It is read and used without the
/// platform's own, which a browser does not have.
/// </summary>
public sealed class SignerCertificate
{
    const string Rsa = "1.2.840.113549.1.1.1", RsaPss = "1.2.840.113549.1.1.10", Curve = "1.2.840.10045.2.1", CommonName = "2.5.4.3";

    /// <summary>The name of the one it was given to, as Excel lists signers: the common name, or where there is none the unit, the organization or the e-mail address.</summary>
    public string Name { get; }

    /// <summary>The name of the authority that gave it, in the same way.</summary>
    public string IssuerName { get; }

    /// <summary>All the certificate says of the one it was given to: "CN=Ann, O=Example, C=DE".</summary>
    public string Subject { get; }

    /// <summary>All it says of the authority.</summary>
    public string Issuer { get; }

    /// <summary>The number the authority gave it, in hexadecimal digits.</summary>
    public string SerialNumber { get; }

    /// <summary>From when on the certificate is good.</summary>
    public DateTimeOffset NotBefore { get; }

    /// <summary>Until when it is good.</summary>
    public DateTimeOffset NotAfter { get; }

    /// <summary>The certificate itself (DER), as files with the extension .cer hold it.</summary>
    public ReadOnlyMemory<byte> Bytes { get; }

    readonly byte[] subject, issuer, signed, signature;
    readonly (string Id, byte[]? Parameters) algorithm, key;
    readonly byte[] point;

    /// <summary>Whether it may sign other certificates, and how many of them may stand between it and the last.</summary>
    readonly bool authority, limited;
    readonly int below = int.MaxValue;

    /// <summary>What the key may be used for: the bits of the extension KeyUsage, null where it does not say.</summary>
    internal int? Usage { get; }

    /// <summary>The purposes it was given for (extended key usage), null where it does not say.</summary>
    internal IReadOnlyList<string>? Purposes { get; }

    /// <summary>Reads a certificate.</summary>
    /// <exception cref="InvalidDataException">The bytes are no certificate.</exception>
    public SignerCertificate(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length is 0 or > 1 << 20)
            throw new InvalidDataException("The certificate is empty or larger than certificates are.");
        Bytes = bytes.ToArray();
        try
        {
            var all = new AsnReader(Bytes, AsnEncodingRules.DER).ReadSequence();
            signed = all.PeekEncodedValue().ToArray();
            var body = all.ReadSequence();
            algorithm = Algorithm(all.ReadSequence());
            signature = all.ReadBitString(out _);

            var version = new Asn1Tag(TagClass.ContextSpecific, 0, true);
            if (body.PeekTag().HasSameClassAndValue(version))
                body.ReadSequence(version);
            SerialNumber = Convert.ToHexString(body.ReadIntegerBytes().Span);
            body.ReadSequence();
            issuer = body.PeekEncodedValue().ToArray();
            (Issuer, IssuerName) = Known(body.ReadSequence());
            var validity = body.ReadSequence();
            (NotBefore, NotAfter) = (Time(validity), Time(validity));
            subject = body.PeekEncodedValue().ToArray();
            (Subject, Name) = Known(body.ReadSequence());
            var info = body.ReadSequence();
            key = Algorithm(info.ReadSequence());
            point = info.ReadBitString(out _);
            var extensions = new Asn1Tag(TagClass.ContextSpecific, 3, true);
            while (body.HasData)
            {
                if (!body.PeekTag().HasSameClassAndValue(extensions))
                {
                    body.ReadEncodedValue();
                    continue;
                }
                var list = body.ReadSequence(extensions).ReadSequence();
                while (list.HasData)
                {
                    var extension = list.ReadSequence();
                    var id = extension.ReadObjectIdentifier();
                    var critical = extension.PeekTag().HasSameClassAndValue(Asn1Tag.Boolean) && extension.ReadBoolean();
                    var value = new AsnReader(extension.ReadOctetString(), AsnEncodingRules.DER);
                    switch (id)
                    {
                        case "2.5.29.19":
                            {
                                var constraints = value.ReadSequence();
                                authority = constraints.HasData && constraints.PeekTag().HasSameClassAndValue(Asn1Tag.Boolean) && constraints.ReadBoolean();
                                if (constraints.HasData && constraints.TryReadInt32(out var length) && length >= 0)
                                    below = length;
                                break;
                            }
                        case "2.5.29.15":
                            {
                                var bits = value.ReadBitString(out _);
                                Usage = (bits.Length > 0 ? bits[0] : 0) | (bits.Length > 1 ? bits[1] << 8 : 0);
                                break;
                            }
                        case "2.5.29.37":
                            {
                                var (purposes, ids) = (new List<string>(), value.ReadSequence());
                                while (ids.HasData)
                                    purposes.Add(ids.ReadObjectIdentifier());
                                Purposes = purposes;
                                break;
                            }
                        // Who gave it and to whom, policies, where lists of revoked ones are: nothing here to be checked.
                        case "2.5.29.35" or "2.5.29.14" or "2.5.29.17" or "2.5.29.18" or "2.5.29.31" or "2.5.29.32" or "2.5.29.46":
                            break;
                        default:
                            limited |= critical;
                            break;
                    }
                }
            }
        }
        catch (Exception e) when (e is AsnContentException or ArgumentException or OverflowException or CryptographicException)
        {
            throw new InvalidDataException("The bytes are no certificate.", e);
        }
    }

    static (string, byte[]?) Algorithm(AsnReader reader) => (reader.ReadObjectIdentifier(), reader.HasData ? reader.ReadEncodedValue().ToArray() : null);

    static DateTimeOffset Time(AsnReader reader) => reader.PeekTag().HasSameClassAndValue(Asn1Tag.UtcTime) ? reader.ReadUtcTime() : reader.ReadGeneralizedTime();

    /// <summary>A name as a line of its parts, the last first, and the part it is known by.</summary>
    static (string All, string Known) Known(AsnReader reader)
    {
        List<(string Id, string Value)> parts = [];
        while (reader.HasData)
        {
            var set = reader.ReadSetOf();
            while (set.HasData)
            {
                var part = set.ReadSequence();
                var id = part.ReadObjectIdentifier();
                var tag = part.PeekTag();
                parts.Add((id, tag.TagClass == TagClass.Universal && (UniversalTagNumber)tag.TagValue is UniversalTagNumber.UTF8String or UniversalTagNumber.PrintableString or UniversalTagNumber.IA5String
                    or UniversalTagNumber.BMPString or UniversalTagNumber.T61String or UniversalTagNumber.NumericString or UniversalTagNumber.VisibleString
                    ? part.ReadCharacterString((UniversalTagNumber)tag.TagValue) : Convert.ToHexString(part.ReadEncodedValue().Span)));
            }
        }
        var all = new StringBuilder();
        for (var i = parts.Count - 1; i >= 0; i--)
        {
            var (id, value) = parts[i];
            if (all.Length > 0)
                all.Append(", ");
            // The short names of RFC 4514 and of Windows.
            all.Append(id switch
            {
                CommonName => "CN", "2.5.4.4" => "SN", "2.5.4.5" => "SERIALNUMBER", "2.5.4.6" => "C", "2.5.4.7" => "L", "2.5.4.8" => "S", "2.5.4.9" => "STREET", "2.5.4.10" => "O", "2.5.4.11" => "OU",
                "2.5.4.12" => "T", "2.5.4.42" => "G", "1.2.840.113549.1.9.1" => "E", "0.9.2342.19200300.100.1.25" => "DC", "0.9.2342.19200300.100.1.1" => "UID", _ => "OID." + id,
            }).Append('=');
            if (value.AsSpan().IndexOfAny(",+\"<>;=\n") >= 0 || value.StartsWith(' ') || value.EndsWith(' '))
                all.Append('"').Append(value.Replace("\"", "\"\"", StringComparison.Ordinal)).Append('"');
            else
                all.Append(value);
        }
        foreach (var known in new[] { CommonName, "2.5.4.11", "2.5.4.10", "1.2.840.113549.1.9.1" })
        {
            if (parts.FindLast(p => p.Id == known) is { Value: { } value })
                return (all.ToString(), value);
        }
        return (all.ToString(), all.ToString());
    }

    /// <summary>Whether a time is one the certificate is good for.</summary>
    internal bool Covers(DateTimeOffset time) => time >= NotBefore && time <= NotAfter;

    internal bool Same(SignerCertificate other) => Bytes.Span.SequenceEqual(other.Bytes.Span);

    /// <summary>Whether the certificate says things of itself this does not know and calls important.</summary>
    internal bool Unknown => limited;

    /// <summary>Whether another certificate names this one's holder as the one who gave it.</summary>
    internal bool Names(SignerCertificate other) => subject.AsSpan().SequenceEqual(other.issuer);

    /// <summary>Whether this certificate gave another one: its name stands there, it may, and its key signed it.</summary>
    /// <param name="between">How many certificates of authorities stand between the two.</param>
    internal bool Gave(SignerCertificate other, int between)
    {
        // KeyUsage: bit 5 says that the key may sign certificates, counted from the highest bit of the first byte.
        if (!authority || between > below || Usage is { } usage && (usage & 0x04) == 0 || !Names(other))
            return false;
        var (id, parameters) = other.algorithm;
        return id switch
        {
            "1.2.840.113549.1.1.5" => Verifies("SHA1", other.signed, other.signature),
            "1.2.840.113549.1.1.11" => Verifies("SHA256", other.signed, other.signature),
            "1.2.840.113549.1.1.12" => Verifies("SHA384", other.signed, other.signature),
            "1.2.840.113549.1.1.13" => Verifies("SHA512", other.signed, other.signature),
            RsaPss => Pss(parameters, other.signed, other.signature),
            "1.2.840.10045.4.1" => Verifies("SHA1", other.signed, other.signature, true),
            "1.2.840.10045.4.3.2" => Verifies("SHA256", other.signed, other.signature, true),
            "1.2.840.10045.4.3.3" => Verifies("SHA384", other.signed, other.signature, true),
            "1.2.840.10045.4.3.4" => Verifies("SHA512", other.signed, other.signature, true),
            _ => false,
        };
    }

    internal bool IsRsa => key.Id is Rsa or RsaPss;

    /// <summary>Whether the key is one on a curve.</summary>
    internal bool IsCurve => key.Id == Curve;

    /// <summary>The digest that fits the size of the key, which signatures are made with: SHA256, SHA384 or SHA512.</summary>
    internal string Strength
    {
        get
        {
            if (!IsCurve || key.Parameters == null || new AsnReader(key.Parameters, AsnEncodingRules.DER) is var named && !named.PeekTag().HasSameClassAndValue(Asn1Tag.ObjectIdentifier))
                return "SHA256";
            return Org.BouncyCastle.Asn1.X9.ECNamedCurveTable.GetByOid(new DerObjectIdentifier(named.ReadObjectIdentifier()))?.Curve.FieldSize switch { > 384 => "SHA512", > 256 => "SHA384", _ => "SHA256" };
        }
    }

    static IDigest Digest(string hash) => hash switch
    {
        "SHA1" => new Sha1Digest(), "SHA384" => new Sha384Digest(), "SHA512" => new Sha512Digest(), _ => new Sha256Digest(),
    };

    /// <summary>The digest of bytes: SHA1, SHA256, SHA384 or SHA512.</summary>
    internal static byte[] Hash(string hash, byte[] bytes) => hash switch
    {
        "SHA1" => SHA1.HashData(bytes), "SHA384" => SHA384.HashData(bytes), "SHA512" => SHA512.HashData(bytes), _ => SHA256.HashData(bytes),
    };

    /// <summary>
    /// Whether the certificate's key signed bytes: RSA with the padding of PKCS #1 1.5, or ECDSA, whose signature is a
    /// sequence of two numbers in certificates and the two one after the other in XML.
    /// </summary>
    internal bool Verifies(string hash, byte[] bytes, byte[] value, bool sequence = false)
    {
        try
        {
            if (IsRsa)
            {
                if (RsaKey() is not { } rsa)
                    return false;
                var signer = new RsaDigestSigner(Digest(hash));
                signer.Init(false, rsa);
                signer.BlockUpdate(bytes, 0, bytes.Length);
                return signer.VerifySignature(value);
            }
            if (!IsCurve || key.Parameters == null || value.Length is < 8 or > 160)
                return false;
            byte[] r, s;
            if (sequence)
            {
                var pair = new AsnReader(value, AsnEncodingRules.DER).ReadSequence();
                (r, s) = (pair.ReadIntegerBytes().ToArray(), pair.ReadIntegerBytes().ToArray());
            }
            else if (value.Length % 2 == 0)
                (r, s) = (value[..(value.Length / 2)], value[(value.Length / 2)..]);
            else
                return false;
            // Only the curves that have a name: one described by numbers could be made to fit any signature.
            if (new AsnReader(key.Parameters, AsnEncodingRules.DER) is var named && !named.PeekTag().HasSameClassAndValue(Asn1Tag.ObjectIdentifier)
                || Org.BouncyCastle.Asn1.X9.ECNamedCurveTable.GetByOid(new DerObjectIdentifier(named.ReadObjectIdentifier())) is not { } curve)
                return false;
            var check = new ECDsaSigner();
            check.Init(false, new ECPublicKeyParameters(curve.Curve.DecodePoint(point), new ECDomainParameters(curve)));
            return check.VerifySignature(Hash(hash, bytes), new Big(1, r), new Big(1, s));
        }
        catch (Exception e) when (e is AsnContentException or CryptoException or ArithmeticException or ArgumentException or InvalidOperationException or IOException)
        {
            return false;
        }
    }

    RsaKeyParameters? RsaKey()
    {
        var pair = new AsnReader(point, AsnEncodingRules.DER).ReadSequence();
        var (modulus, exponent) = (pair.ReadIntegerBytes(), pair.ReadIntegerBytes());
        return modulus.Length is < 64 or > 2049 || exponent.Length is 0 or > 8 || modulus.Span[0] >= 128 ? null
            : new RsaKeyParameters(false, new Big(1, modulus.ToArray()), new Big(1, exponent.ToArray()));
    }

    /// <summary>RSA with the padding PSS, whose digests and salt the certificate names (RFC 4055); SHA-1 and 20 bytes where it does not.</summary>
    bool Pss(byte[]? parameters, byte[] bytes, byte[] value)
    {
        try
        {
            var (hash, mask, salt) = ("SHA1", "SHA1", 20);
            if (parameters != null)
            {
                var list = new AsnReader(parameters, AsnEncodingRules.DER).ReadSequence();
                while (list.HasData)
                {
                    var tag = list.PeekTag();
                    var item = list.ReadSequence(tag);
                    switch (tag.TagValue)
                    {
                        case 0:
                            hash = Named(item.ReadSequence());
                            break;
                        case 1:
                            var generator = item.ReadSequence();
                            generator.ReadObjectIdentifier();
                            mask = Named(generator.ReadSequence());
                            break;
                        case 2 when item.TryReadInt32(out var length) && length is >= 0 and <= 512:
                            salt = length;
                            break;
                    }
                }
            }
            if (!IsRsa || RsaKey() is not { } rsa)
                return false;
            var signer = new PssSigner(new RsaEngine(), Digest(hash), Digest(mask), salt);
            signer.Init(false, rsa);
            signer.BlockUpdate(bytes, 0, bytes.Length);
            return signer.VerifySignature(value);
        }
        catch (Exception e) when (e is AsnContentException or CryptoException or ArithmeticException or ArgumentException or InvalidOperationException or NotSupportedException)
        {
            return false;
        }

        static string Named(AsnReader algorithm) => algorithm.ReadObjectIdentifier() switch
        {
            "1.3.14.3.2.26" => "SHA1", "2.16.840.1.101.3.4.2.1" => "SHA256", "2.16.840.1.101.3.4.2.2" => "SHA384", "2.16.840.1.101.3.4.2.3" => "SHA512",
            _ => throw new NotSupportedException("The digest is not known."),
        };
    }

    public override string ToString() => string.Create(CultureInfo.InvariantCulture, $"{Subject} ({NotBefore:yyyy-MM-dd} to {NotAfter:yyyy-MM-dd})");
}
